-- Rollback de 1060. El front (WH 2.13.612+) sigue bien: RPC ausente => cae a leer_tabla_rls (como hoy); dominio
-- 'listas_sombra' ausente => cache de 10 s por tiempo (como hoy).
-- IMPORTANTE: tras un rollback, pedir que recarguen WH (si no, el equipo tarda hasta 10 min en dejar de intentar la
-- RPC nueva; mientras tanto cada intento fallido cae solo a leer_tabla_rls, sin perder datos).
-- Sin begin/commit propios: apply.cjs ya envuelve el archivo en una transaccion.
set local lock_timeout = '3s';
set local statement_timeout = '15s';
drop trigger if exists tg_bump_ops_listas_sombra on wh.listas_sombra;
delete from wh.ops_meta where dominio = 'listas_sombra';
drop function if exists wh.listas_sombra_vigentes_rls();
drop function if exists wh.get_pickup_rls(jsonb);
