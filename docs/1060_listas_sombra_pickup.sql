-- 1060 (NO aplicado) · WH tanda C · listas sombra y pickup por id (reemplaza docs/propuesta_1060_listas_sombra.sql)
--
-- 1) Dominio 'listas_sombra' en wh.ops_meta. Mismo patron VIVO que 1061/stock: CONSTRAINT TRIGGER ... DEFERRABLE
--    INITIALLY DEFERRED FOR EACH ROW -> wh._tg_bump_ops('listas_sombra').
--    * DIFERIDO: el lock de la fila de wh.ops_meta se toma al COMMIT, no en medio de la transaccion.
--    * FOR EACH ROW (no statement): un UPDATE que no toca filas (el cron wh-sombras-vencer cada 10 min casi siempre
--      actualiza 0 filas) NO bumpea. wh._bump_ops tiene guard por transaccion: 1 solo bump por tx aunque toque N filas.
--    * La fila del dominio se crea en 0 aqui: asi cada bump es un UPDATE (el canal realtime de WH escucha solo UPDATE).
-- 2) wh.listas_sombra_vigentes_rls(): solo DISPONIBLE/EN_USO + las que tienen fecha_completada desde AYER (Lima).
--    Es un SUPERCONJUNTO del filtro del cliente (api.js getListasSombra: DISPONIBLE/EN_USO, o completadas de HOY si
--    incluirCompletadas): el cliente sigue aplicando su filtro exacto, el server solo recorta lo historico. El dia
--    extra cubre un reloj del equipo atrasado frente al server justo despues de medianoche.
--    Mismo shape que leer_tabla_rls: {ok, data:[filas crudas]} en el mismo orden (id_lista).
-- 3) wh.get_pickup_rls(p jsonb): una fila de wh.pickups por id (p.idPickup | p.id_pickup | p.id), en vez de bajar la
--    tabla completa. {ok:true, data:fila} | {ok:false, error:'Pickup no encontrado'}.
-- Autorizacion: identica a leer_tabla_rls (wh._claim_ok(): JWT de warehouseMos o sin claim de app), security definer,
-- search_path '', stable, grants = los de leer_tabla_rls (authenticated, service_role; nada a anon/public).
-- Sin begin/commit propios: apply.cjs ya envuelve el archivo en una transaccion. Idempotente (do-if-not-exists, sin
-- DROP: un DROP TRIGGER toma ACCESS EXCLUSIVE aunque el trigger no exista).
set local lock_timeout = '3s';
set local statement_timeout = '15s';

insert into wh.ops_meta (dominio, version, updated_at) values ('listas_sombra', 0, now())
on conflict (dominio) do nothing;

do $$
begin
  if not exists (select 1 from pg_trigger where tgname = 'tg_bump_ops_listas_sombra' and tgrelid = 'wh.listas_sombra'::regclass) then
    execute 'create constraint trigger tg_bump_ops_listas_sombra after insert or update or delete on wh.listas_sombra
             deferrable initially deferred for each row execute function wh._tg_bump_ops(''listas_sombra'')';
  end if;
end $$;

CREATE OR REPLACE FUNCTION wh.listas_sombra_vigentes_rls()
 RETURNS jsonb
 LANGUAGE plpgsql
 STABLE SECURITY DEFINER
 SET search_path TO ''
AS $function$
declare
  v_out   jsonb;
  v_desde timestamptz;
begin
  if not wh._claim_ok() then
    return jsonb_build_object('ok', false, 'error', 'APP_NO_AUTORIZADA');
  end if;
  v_desde := (((now() at time zone 'America/Lima')::date - 1)::timestamp at time zone 'America/Lima');
  select coalesce(jsonb_agg(to_jsonb(t) order by t.id_lista), '[]'::jsonb)
    into v_out
    from wh.listas_sombra t
   where upper(coalesce(t.estado, '')) in ('DISPONIBLE', 'EN_USO')
      or t.fecha_completada >= v_desde;
  return jsonb_build_object('ok', true, 'data', v_out);
end;
$function$;

CREATE OR REPLACE FUNCTION wh.get_pickup_rls(p jsonb DEFAULT '{}'::jsonb)
 RETURNS jsonb
 LANGUAGE plpgsql
 STABLE SECURITY DEFINER
 SET search_path TO ''
AS $function$
declare
  v_id  text := coalesce(nullif(btrim(p->>'idPickup'), ''), nullif(btrim(p->>'id_pickup'), ''), nullif(btrim(p->>'id'), ''), '');
  v_row jsonb;
begin
  if not wh._claim_ok() then
    return jsonb_build_object('ok', false, 'error', 'APP_NO_AUTORIZADA');
  end if;
  if v_id = '' then
    return jsonb_build_object('ok', false, 'error', 'FALTA_ID_PICKUP');
  end if;
  select to_jsonb(t) into v_row from wh.pickups t where t.id_pickup = v_id limit 1;
  if v_row is null then
    return jsonb_build_object('ok', false, 'error', 'Pickup no encontrado');
  end if;
  return jsonb_build_object('ok', true, 'data', v_row);
end;
$function$;

revoke all on function wh.listas_sombra_vigentes_rls() from public, anon;
revoke all on function wh.get_pickup_rls(jsonb) from public, anon;
grant execute on function wh.listas_sombra_vigentes_rls() to authenticated, service_role;
grant execute on function wh.get_pickup_rls(jsonb) to authenticated, service_role;

select (select version from wh.ops_meta where dominio = 'listas_sombra') as version_listas_sombra,
       (select count(*) from pg_trigger where tgname = 'tg_bump_ops_listas_sombra') as trigger,
       to_regprocedure('wh.listas_sombra_vigentes_rls()') is not null as fn_listas,
       to_regprocedure('wh.get_pickup_rls(jsonb)') is not null as fn_pickup;
