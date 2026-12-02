-- 1071 · perf · wh.guias por DELTA (WH 2.13.615) — MOS (rzbzdeipbtqkzjqdchqk)
-- Medido 02-dic: WH baja wh.guias COMPLETA por wh.leer_tabla_rls('guias') (2.497 filas, 1,9 MB de JSON) ~110 veces/h
-- entre 4 equipos: el cache del cliente se invalida por el dominio 'guias' de wh.ops_meta, así que CUALQUIER cambio en
-- una guía hace que todos rebajen todo. La VM (1,9 GB) entra en swap; se reinició 07:29.
-- Cambio:
--   1. wh.guias.actualizado (timestamptz) = marca de última modificación. La pone un trigger BEFORE INSERT/UPDATE con
--      clock_timestamp(); un UPDATE que no cambia nada (upsert repetido) conserva la marca vieja.
--      SIN índice: 2,5k filas (1,3 MB) → el filtro es un seq scan en memoria de ~1 ms; un índice sobre una columna que
--      cambia en cada UPDATE anularía los HOT updates de wh.guias. Revisar si la tabla pasa de ~50k filas.
--   2. wh.guias_borradas (lápidas): wh.mermas_eliminar_batch hace `delete from wh.guias`; un DELETE o un cambio de
--      id_guia deja la lápida para que el cliente quite la fila. Se purgan las de más de 30 días.
--   3. wh.guias_desde_rls(p_desde): p_desde null = set completo (mismo JSON que leer_tabla_rls) + marca 'hasta';
--      p_desde = solo filas con actualizado >= p_desde - 120 s (solape por transacciones en vuelo) + su posición
--      (row_number en el MISMO orden id_guia de leer_tabla_rls: el cliente no ordena, coloca) + lápidas + total.
--   4. leer_tabla_rls('guias') excluye 'actualizado' → su salida queda IDÉNTICA byte a byte a la de hoy
--      (MOS/GAS/otros lectores no ven nada distinto). Resto de tablas: idéntico a la versión viva (1070).
-- Rollback: 1071_rollback.sql.
set local lock_timeout = '3s';

-- ── 1. Columna + backfill (antes del trigger, para que el backfill no use clock_timestamp) ──
alter table wh.guias add column if not exists actualizado timestamptz;
-- [QA 1071] backfill = now(): si alguna vez se hace rollback y se re-aplica, todo equipo con copia IDB recibe
-- TODAS las filas en su siguiente delta (no quedan updates del hueco con marca vieja). En la 1ª aplicación da igual.
update wh.guias set actualizado = now() where actualizado is null;
alter table wh.guias alter column actualizado set default now();
alter table wh.guias alter column actualizado set not null;

create or replace function wh._tg_guias_actualizado()
 returns trigger
 language plpgsql
 set search_path to ''
as $function$
begin
  if tg_op = 'UPDATE' then
    -- [1071] UPDATE sin cambios reales (upsert repetido, espejo GAS): conserva la marca → no viaja en el delta.
    new.actualizado := old.actualizado;
    if new is not distinct from old then
      return new;
    end if;
  end if;
  new.actualizado := clock_timestamp();
  return new;
end;
$function$;

-- Nombre con 'zz' → corre DESPUÉS de tg_guia_foto_ocr (los BEFORE corren por orden alfabético): marca la fila final.
drop trigger if exists tg_zz_guias_actualizado on wh.guias;
create trigger tg_zz_guias_actualizado
  before insert or update on wh.guias
  for each row execute function wh._tg_guias_actualizado();

-- ── 2. Lápidas ──
create table if not exists wh.guias_borradas (
  id_guia text primary key,
  borrado timestamptz not null default clock_timestamp()
);
alter table wh.guias_borradas enable row level security;
revoke all on table wh.guias_borradas from public;
do $$ begin
  if exists (select 1 from pg_roles where rolname = 'anon') then execute 'revoke all on table wh.guias_borradas from anon'; end if;
  if exists (select 1 from pg_roles where rolname = 'authenticated') then execute 'revoke all on table wh.guias_borradas from authenticated'; end if;
end $$;

create or replace function wh._tg_guias_lapida()
 returns trigger
 language plpgsql
 security definer
 set search_path to ''
as $function$
begin
  -- DELETE, o UPDATE que cambia id_guia (el id viejo desaparece para el cliente).
  insert into wh.guias_borradas (id_guia, borrado) values (old.id_guia, clock_timestamp())
  on conflict (id_guia) do update set borrado = excluded.borrado;
  delete from wh.guias_borradas where borrado < now() - interval '30 days';
  return null;
end;
$function$;
revoke all on function wh._tg_guias_lapida() from public;

drop trigger if exists tg_guias_lapida_del on wh.guias;
create trigger tg_guias_lapida_del
  after delete on wh.guias
  for each row execute function wh._tg_guias_lapida();
drop trigger if exists tg_guias_lapida_upd on wh.guias;
create trigger tg_guias_lapida_upd
  after update of id_guia on wh.guias
  for each row when (old.id_guia is distinct from new.id_guia) execute function wh._tg_guias_lapida();

-- ── 3. RPC de lectura incremental ──
create or replace function wh.guias_desde_rls(p_desde timestamptz default null)
 returns jsonb
 language plpgsql
 stable security definer
 set search_path to ''
as $function$
declare
  v_desde timestamptz;
  v_data  jsonb;
  v_pos   jsonb;
  v_borr  jsonb;
  v_total int;
begin
  if not wh._claim_ok() then
    return jsonb_build_object('ok', false, 'error', 'APP_NO_AUTORIZADA');
  end if;
  -- 'hasta' = now() (inicio de la transacción ≈ snapshot). Una fila marcada antes y confirmada después la trae la
  -- siguiente llamada gracias al solape de 120 s (las transacciones de WH duran milisegundos).
  if p_desde is null then
    select coalesce(jsonb_agg(to_jsonb(t) - 'actualizado' order by t.id_guia), '[]'::jsonb), count(*)::int
      into v_data, v_total
      from wh.guias t;
    return jsonb_build_object('ok', true, 'completo', true, 'data', v_data, 'total', v_total,
                              'hasta', now(), 'esquema', 1);
  end if;
  -- Las lápidas viven 30 días; una marca de más de 7 días pide el set completo.
  if p_desde < now() - interval '7 days' then
    return jsonb_build_object('ok', false, 'error', 'DESDE_VIEJO');
  end if;
  v_desde := p_desde - interval '120 seconds';
  with o as (
    select g.id_guia, g.actualizado, row_number() over (order by g.id_guia) as rn
      from wh.guias g
  )
  select (select count(*)::int from o),
         coalesce(jsonb_agg(to_jsonb(t) - 'actualizado' order by t.id_guia), '[]'::jsonb),
         coalesce(jsonb_agg(o.rn order by t.id_guia), '[]'::jsonb)
    into v_total, v_data, v_pos
    from o join wh.guias t on t.id_guia = o.id_guia
   where o.actualizado >= v_desde;
  select coalesce(jsonb_agg(b.id_guia order by b.id_guia), '[]'::jsonb) into v_borr
    from wh.guias_borradas b
   where b.borrado >= v_desde
     and not exists (select 1 from wh.guias g where g.id_guia = b.id_guia);
  return jsonb_build_object('ok', true, 'completo', false, 'data', v_data, 'pos', v_pos, 'borrados', v_borr,
                            'total', v_total, 'hasta', now(), 'esquema', 1);
end;
$function$;
revoke all on function wh.guias_desde_rls(timestamptz) from public;
do $$ begin
  if exists (select 1 from pg_roles where rolname = 'anon') then execute 'revoke all on function wh.guias_desde_rls(timestamptz) from anon'; end if;
end $$;
grant execute on function wh.guias_desde_rls(timestamptz) to authenticated, service_role;

-- ── 4. leer_tabla_rls: 'guias' sin la columna nueva (salida idéntica a la de antes) ──
CREATE OR REPLACE FUNCTION wh.leer_tabla_rls(p_tabla text)
 RETURNS jsonb
 LANGUAGE plpgsql
 STABLE SECURITY DEFINER
 SET search_path TO ''
AS $function$
declare
  v_out jsonb;
  v_pk  text;
begin
  if not wh._claim_ok() then
    return jsonb_build_object('ok', false, 'error', 'APP_NO_AUTORIZADA');
  end if;
  -- whitelist + PK por tabla (= primera col de onConflict en _WH_SPECS → ordena igual que _leerTablaWH/pk.asc)
  v_pk := case p_tabla
    when 'mermas'            then 'id_merma'
    when 'auditorias'        then 'id_auditoria'
    when 'ajustes'           then 'id_ajuste'
    when 'envasados'         then 'id_envasado'
    when 'producto_nuevo'    then 'id_producto_nuevo'
    when 'preingresos'       then 'id_preingreso'
    when 'lotes_vencimiento' then 'id_lote'
    when 'guias'             then 'id_guia'
    when 'guia_detalle'      then 'id_guia'
    when 'stock_movimientos' then 'id_mov'
    when 'pickups'           then 'id_pickup'
    when 'listas_sombra'     then 'id_lista'
    else null
  end;
  if v_pk is null then
    return jsonb_build_object('ok', false, 'error', 'TABLA_NO_PERMITIDA', 'tabla', p_tabla);
  end if;
  if p_tabla = 'pickups' then
    -- [1070] solo vivos + actividad reciente (el historial pesaba 9 MB por lectura y el cliente lo descartaba).
    select coalesce(jsonb_agg(to_jsonb(t) order by t.id_pickup), '[]'::jsonb) into v_out
      from wh.pickups t
     where t.estado in ('PENDIENTE', 'EN_PROCESO')
        or greatest(t.ultima_actividad, t.fecha_atendido, t.fecha_creado) > now() - interval '3 days';
    return jsonb_build_object('ok', true, 'data', v_out);
  end if;
  if p_tabla = 'guias' then
    -- [1071] la marca 'actualizado' es interna del delta (wh.guias_desde_rls): no viaja → mismo JSON que antes.
    select coalesce(jsonb_agg(to_jsonb(t) - 'actualizado' order by t.id_guia), '[]'::jsonb) into v_out
      from wh.guias t;
    return jsonb_build_object('ok', true, 'data', v_out);
  end if;
  -- p_tabla/v_pk ya validadas contra la whitelist; %I es defensa redundante.
  execute format('select coalesce(jsonb_agg(to_jsonb(t) order by t.%I), ''[]''::jsonb) from wh.%I t', v_pk, p_tabla)
    into v_out;
  return jsonb_build_object('ok', true, 'data', v_out);
end;
$function$;
