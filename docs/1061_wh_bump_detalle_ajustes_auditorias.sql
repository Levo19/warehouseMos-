-- 1061 (NO aplicado) · WH tanda C · dominios de ops_meta para guia_detalle, ajustes y auditorias
-- Copia el patron vivo: wh._tg_bump_ops(dominio) -> wh._bump_ops (1 bump por dominio por transaccion, upsert en wh.ops_meta).
-- Triggers vivos de referencia: CREATE TRIGGER tg_bump_ops_guias AFTER INSERT OR DELETE OR UPDATE ON wh.guias
--   FOR EACH STATEMENT EXECUTE FUNCTION wh._tg_bump_ops('guias')
-- ops_meta(dominio text pk, version bigint, updated_at): _bump_ops hace upsert, la semilla evita un INSERT (no UPDATE) en realtime.

begin;

insert into wh.ops_meta (dominio, version, updated_at) values
  ('detalles', 0, now()), ('ajustes', 0, now()), ('auditorias', 0, now())
on conflict (dominio) do nothing;

-- guia_detalle -> bumpea 'guias' y 'detalles'
drop trigger if exists tg_bump_ops_guia_detalle_guias   on wh.guia_detalle;
drop trigger if exists tg_bump_ops_guia_detalle_detalles on wh.guia_detalle;
create trigger tg_bump_ops_guia_detalle_guias    after insert or update or delete on wh.guia_detalle
  for each statement execute function wh._tg_bump_ops('guias');
create trigger tg_bump_ops_guia_detalle_detalles after insert or update or delete on wh.guia_detalle
  for each statement execute function wh._tg_bump_ops('detalles');

-- ajustes -> 'ajustes'
drop trigger if exists tg_bump_ops_ajustes on wh.ajustes;
create trigger tg_bump_ops_ajustes after insert or update or delete on wh.ajustes
  for each statement execute function wh._tg_bump_ops('ajustes');

-- auditorias -> 'auditorias'
drop trigger if exists tg_bump_ops_auditorias on wh.auditorias;
create trigger tg_bump_ops_auditorias after insert or update or delete on wh.auditorias
  for each statement execute function wh._tg_bump_ops('auditorias');

commit;
