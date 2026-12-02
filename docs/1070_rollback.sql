-- 1070 rollback · wh.leer_tabla_rls tal como estaba vivo el 02-dic 10:00 Lima.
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
  -- p_tabla/v_pk ya validadas contra la whitelist; %I es defensa redundante.
  execute format('select coalesce(jsonb_agg(to_jsonb(t) order by t.%I), ''[]''::jsonb) from wh.%I t', v_pk, p_tabla)
    into v_out;
  return jsonb_build_object('ok', true, 'data', v_out);
end;
$function$;
