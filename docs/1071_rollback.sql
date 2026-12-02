-- 1071 ROLLBACK · deja wh.guias / wh.leer_tabla_rls como estaban tras 1070.
-- Orden seguro con WH 2.13.615 ya publicado: sin wh.guias_desde_rls el cliente recibe 404, la marca como ausente por
-- 10 min (_rpcNuevaDisponible) y vuelve a leer_tabla_rls('guias') completo, como hoy.
set local lock_timeout = '3s';

drop function if exists wh.guias_desde_rls(timestamptz);
drop trigger if exists tg_zz_guias_actualizado on wh.guias;
drop trigger if exists tg_guias_lapida_del on wh.guias;
drop trigger if exists tg_guias_lapida_upd on wh.guias;
drop function if exists wh._tg_guias_actualizado();
drop function if exists wh._tg_guias_lapida();
drop table if exists wh.guias_borradas;

-- leer_tabla_rls = versión 1070 (viva al 02-dic).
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
  -- p_tabla/v_pk ya validadas contra la whitelist; %I es defensa redundante.
  execute format('select coalesce(jsonb_agg(to_jsonb(t) order by t.%I), ''[]''::jsonb) from wh.%I t', v_pk, p_tabla)
    into v_out;
  return jsonb_build_object('ok', true, 'data', v_out);
end;
$function$;

-- Al final: ya nada referencia la columna.
alter table wh.guias drop column if exists actualizado;
