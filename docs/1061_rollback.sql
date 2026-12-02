-- IMPORTANTE: tras un rollback, pedir que recarguen WH.
-- Rollback de 1061 (el front sigue bien: dominio ausente => refresco cada ~60 s).
begin;
-- set local va DESPUES de begin (fuera de una transaccion no tiene efecto). Acota la espera por el ACCESS EXCLUSIVE
-- de cada DROP TRIGGER: si una escritura larga tiene la tabla, falla rapido en vez de encolar a todo WH detras.
set local lock_timeout = '3s';
set local statement_timeout = '15s';
drop trigger if exists tg_bump_ops_guia_detalle on wh.guia_detalle;
drop trigger if exists tg_bump_ops_ajustes      on wh.ajustes;
drop trigger if exists tg_bump_ops_auditorias   on wh.auditorias;
delete from wh.ops_meta where dominio in ('detalles','ajustes','auditorias');
commit;
