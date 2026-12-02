-- 1070 · perf · wh.leer_tabla_rls('pickups') deja de bajar el historial completo — MOS (rzbzdeipbtqkzjqdchqk)
-- Medido 02-dic 10:00 Lima: wh.leer_tabla_rls = 50% del tiempo de DB desde el reinicio de 07:29 (874 llamadas × 386 ms).
-- wh.pickups = 635 filas, 9,2 MB de JSON por lectura; solo 2 PENDIENTE (81 kB). El resto es historial desde junio
-- (ABSORBIDO 523 / REZAGADO 46 / COMPLETADO 36 / CANCELADO 23 ...) que el cliente DESCARTA:
--   único lector de la lista = WH getPickups({estado:'PENDIENTE,EN_PROCESO'}) (app.js:15431), filtro en el cliente.
--   getPickup(id) usa wh.get_pickup_rls (1060); leer_tabla_rls('pickups') solo es su respaldo si esa RPC falla.
--   MOS y ME no leen wh.pickups por leer_tabla_rls (git grep 02-dic).
-- Cambio: para 'pickups' solo filas PENDIENTE/EN_PROCESO + cualquier fila con actividad en los últimos 3 días
-- (superconjunto de lo que muestra la lista; cubre el respaldo de getPickup de un pickup recién cerrado).
-- Las demás tablas: idéntico a la versión viva. Rollback: 1070_rollback.sql.
set local lock_timeout = '3s';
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
