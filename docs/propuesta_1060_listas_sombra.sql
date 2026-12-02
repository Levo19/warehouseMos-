-- PROPUESTA 1060 (NO aplicada) · WH tanda C · listas_sombra y pickups por id
-- Objetivo: que el cliente no baje la tabla completa en cada poll.
-- Revisar las definiciones VIVAS antes de aplicar (create or replace sobre la version viva).

-- 1) Dominio de ops_meta para listas_sombra (el cliente podria saltarse el poll si la version no cambio).
--    insert into wh.ops_meta(dominio, version) values ('listas_sombra', 0) on conflict do nothing;
--    + trigger statement-level AFTER INSERT/UPDATE/DELETE en wh.listas_sombra que haga
--      update wh.ops_meta set version = version + 1 where dominio = 'listas_sombra'
--    (mismo patron que el trigger de 'pickups', ver 136_wh_pickups_realtime_bump.sql).

-- 2) Lectura filtrada: solo DISPONIBLE/EN_USO + completadas de HOY (hora Lima), igual que getListasSombra del cliente.
-- create or replace function wh.listas_sombra_vigentes_rls()
-- returns jsonb language sql stable security definer set search_path = wh, public as $$
--   select jsonb_build_object('ok', true, 'data', coalesce(jsonb_agg(to_jsonb(l)), '[]'::jsonb))
--   from wh.listas_sombra l
--   where upper(l.estado) in ('DISPONIBLE','EN_USO')
--      or (l.fecha_completada is not null
--          and (l.fecha_completada at time zone 'America/Lima')::date = (now() at time zone 'America/Lima')::date);
-- $$;
-- (aplicar el mismo chequeo de rol/RLS que usa leer_tabla_rls)

-- 3) Pickup por id (hoy getPickup lee wh.pickups completa para una fila).
-- create or replace function wh.get_pickup_rls(p_id text) returns jsonb ... select to_jsonb(p) from wh.pickups p where p.id_pickup = p_id;
