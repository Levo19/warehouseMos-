-- 1061 (NO aplicado) · WH tanda C · dominios de ops_meta para guia_detalle ('detalles'), ajustes y auditorias
-- Copia el patron vivo de wh.stock: CONSTRAINT TRIGGER ... DEFERRABLE INITIALLY DEFERRED FOR EACH ROW -> wh._tg_bump_ops(dominio).
-- DIFERIDO (corre al COMMIT) para NO tomar el lock de wh.ops_meta en medio de la transaccion: asi el orden de locks de
-- registrar_envasado (guias -> guia_detalle) no choca con otros (sin riesgo de deadlock). wh._bump_ops tiene guard por
-- transaccion (set_config local): 1 solo upsert por dominio por transaccion aunque la guia tenga 50 lineas.
-- guia_detalle bumpea SOLO 'detalles'.
-- Sin begin/commit propios: apply.cjs ya envuelve el archivo en una transaccion. Idempotente (do-if-not-exists, sin DROP:
-- un DROP TRIGGER toma ACCESS EXCLUSIVE aunque el trigger no exista).
set local lock_timeout = '3s';
set local statement_timeout = '15s';

insert into wh.ops_meta (dominio, version, updated_at) values
  ('detalles', 0, now()), ('ajustes', 0, now()), ('auditorias', 0, now())
on conflict (dominio) do nothing;

do $$
begin
  if not exists (select 1 from pg_trigger where tgname = 'tg_bump_ops_guia_detalle' and tgrelid = 'wh.guia_detalle'::regclass) then
    execute 'create constraint trigger tg_bump_ops_guia_detalle after insert or update or delete on wh.guia_detalle
             deferrable initially deferred for each row execute function wh._tg_bump_ops(''detalles'')';
  end if;
  if not exists (select 1 from pg_trigger where tgname = 'tg_bump_ops_ajustes' and tgrelid = 'wh.ajustes'::regclass) then
    execute 'create constraint trigger tg_bump_ops_ajustes after insert or update or delete on wh.ajustes
             deferrable initially deferred for each row execute function wh._tg_bump_ops(''ajustes'')';
  end if;
  if not exists (select 1 from pg_trigger where tgname = 'tg_bump_ops_auditorias' and tgrelid = 'wh.auditorias'::regclass) then
    execute 'create constraint trigger tg_bump_ops_auditorias after insert or update or delete on wh.auditorias
             deferrable initially deferred for each row execute function wh._tg_bump_ops(''auditorias'')';
  end if;
end $$;
