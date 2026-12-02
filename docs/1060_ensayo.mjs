// 1060 · ENSAYO (QA) · listas sombra + pickup por id. UNA transaccion que SIEMPRE termina en ROLLBACK.
// Uso: node "C:/Users/ISO/ecosistema MOS/<repo o worktree>/docs/1060_ensayo.mjs"
// Verifica:
//   A) instalacion: fila ops_meta 'listas_sombra' en 0, trigger con la MISMA forma que los de 1061 (constraint,
//      deferrable initially deferred, for each row, wh._tg_bump_ops), grants (authenticated/service_role; sin anon).
//   B) bump: UPDATE de 0 filas no bumpea; INSERT de N filas = 1 bump (guard por tx); mas escrituras en la misma tx no
//      bumpean de nuevo. (SET CONSTRAINTS ... IMMEDIATE para verlo dentro de la tx.)
//   C) listas_sombra_vigentes_rls: con listas SINTETICAS (ZZ-ENSAYO-1060-*) en todos los estados/fechas, el filtro del
//      cliente (replica de api.js getListasSombra, con y sin incluirCompletadas) aplicado a la salida nueva da
//      EXACTAMENTE lo mismo que aplicado a leer_tabla_rls('listas_sombra'); la nueva es subconjunto de la completa.
//   D) get_pickup_rls: misma fila que leer_tabla_rls('pickups') para ids reales; no encontrado / sin id / alias de llave.
//   E) autorizacion: como authenticated con app=warehouseMos OK, con app=mosExpress APP_NO_AUTORIZADA (igual que
//      leer_tabla_rls).
//   F) 1060_rollback.sql deja todo como antes.
// lock_timeout 2s · statement_timeout 30s.
import { createRequire } from 'node:module';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const require = createRequire(import.meta.url);
const { Client } = require('C:/Users/ISO/LaJuntaDePaty/node_modules/pg');

const DIR = path.dirname(fileURLToPath(import.meta.url));
const sinSets = s => s.replace(/\r\n/g, '\n').replace(/^set local .*$/gm, '');   // el ensayo mantiene 2s/30s
const FWD = sinSets(fs.readFileSync(path.join(DIR, '1060_listas_sombra_pickup.sql'), 'utf8'));
const RB = sinSets(fs.readFileSync(path.join(DIR, '1060_rollback.sql'), 'utf8'));

const c = new Client({ connectionString: fs.readFileSync('C:/Users/ISO/.sb_db.url', 'utf8').trim(), ssl: { rejectUnauthorized: false }, connectionTimeoutMillis: 25000 });
const q = async (sql, params) => (await c.query(sql, params)).rows;
const lima = new Intl.DateTimeFormat('sv-SE', { timeZone: 'America/Lima', dateStyle: 'short', timeStyle: 'medium' }).format(new Date());
console.log(`1060 ensayo · hora Lima ${lima}`);
let fallas = 0;
const ok = (cond, msg) => { console.log(`${cond ? 'OK  ' : 'FALLA'} ${msg}`); if (!cond) fallas++; };

// Replica del filtro del cliente (api.js getListasSombra): DISPONIBLE/EN_USO, o (incluirCompletadas) fecha_completada
// cuyo dia Lima >= hoy Lima.
const diaLima = v => new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Lima' }).format(new Date(v));
function filtroCliente(rows, incluir) {
  const hoy = diaLima(new Date());
  return rows.filter(r => {
    const e = String(r.estado || '').toUpperCase();
    if (e === 'DISPONIBLE' || e === 'EN_USO') return true;
    if (!incluir) return false;
    return !!r.fecha_completada && diaLima(r.fecha_completada) >= hoy;
  }).map(r => JSON.stringify(r)).sort();
}
const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const comoApp = async (app, sql) => {
  await q('savepoint s_app');
  try {
    await q(`select set_config('request.jwt.claims', $1, true)`, [JSON.stringify({ role: 'authenticated', app })]);
    await q('set local role authenticated');
    return (await q(sql))[0];
  } finally { await q('rollback to savepoint s_app'); }
};

await c.connect();
try {
  await q('begin');
  await q(`set local lock_timeout = '2s'`);
  await q(`set local statement_timeout = '30s'`);
  const antes = {
    meta: (await q(`select count(*)::int n from wh.ops_meta where dominio = 'listas_sombra'`))[0].n,
    trg: (await q(`select count(*)::int n from pg_trigger where tgname = 'tg_bump_ops_listas_sombra'`))[0].n,
    fn: (await q(`select count(*)::int n from pg_proc p join pg_namespace n on n.oid = p.pronamespace
                   where n.nspname = 'wh' and p.proname in ('listas_sombra_vigentes_rls','get_pickup_rls')`))[0].n
  };
  console.log('estado previo:', JSON.stringify(antes));
  ok(antes.meta === 0 && antes.trg === 0 && antes.fn === 0, 'previo: 1060 no esta aplicado');

  // ── A) instalacion ──
  await c.query(FWD.replace(/^select \(select version[\s\S]*$/m, ''));
  const v0 = (await q(`select version::int v from wh.ops_meta where dominio = 'listas_sombra'`))[0];
  ok(v0 && v0.v === 0, `A ops_meta 'listas_sombra' creada en 0`);
  const tdef = (await q(`select pg_get_triggerdef(oid) d from pg_trigger where tgname = 'tg_bump_ops_listas_sombra'`))[0].d;
  const t1061 = (await q(`select pg_get_triggerdef(oid) d from pg_trigger where tgname = 'tg_bump_ops_ajustes'`))[0].d;
  const forma = d => d.replace(/tg_bump_ops_\w+/, 'X').replace(/ON wh\.\w+/, 'ON T').replace(/'\w+'\)$/, "'D')");
  ok(forma(tdef) === forma(t1061), `A trigger con la forma de 1061: ${tdef}`);
  const gr = await q(`select f, has_function_privilege('authenticated', f, 'execute') au, has_function_privilege('service_role', f, 'execute') sr,
                             has_function_privilege('anon', f, 'execute') an
                        from unnest(array['wh.listas_sombra_vigentes_rls()','wh.get_pickup_rls(jsonb)','wh.leer_tabla_rls(text)']) f`);
  for (const g of gr) ok(g.au && g.sr && !g.an, `A grants ${g.f}: authenticated=${g.au} service_role=${g.sr} anon=${g.an}`);

  // ── B) bump ──
  await q(`set constraints wh.tg_bump_ops_listas_sombra immediate`);
  await q(`update wh.listas_sombra set nota = nota where false`);
  ok((await q(`select version::int v from wh.ops_meta where dominio = 'listas_sombra'`))[0].v === 0, 'B UPDATE de 0 filas no bumpea');
  const ayer = `((now() at time zone 'America/Lima')::date - 1)::timestamp at time zone 'America/Lima'`;
  const hoy0 = `((now() at time zone 'America/Lima')::date)::timestamp at time zone 'America/Lima'`;
  await q(`insert into wh.listas_sombra (id_lista, fecha_creacion, usuario_creador, items, estado, fecha_completada, nota, zona) values
    ('ZZ-ENSAYO-1060-01', now(), 'zz', '[]', 'DISPONIBLE', null, 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-02', now(), 'zz', '[{"cantidad":2,"cantidadEscaneada":1}]', 'EN_USO', null, 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-03', now(), 'zz', '[]', 'disponible', null, 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-04', now(), 'zz', '[]', 'COMPLETADA', ${hoy0} + interval '1 minute', 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-05', now(), 'zz', '[]', 'COMPLETADA', ${hoy0} - interval '1 minute', 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-06', now(), 'zz', '[]', 'COMPLETADA', ${ayer} - interval '1 minute', 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-07', now(), 'zz', '[]', 'ANULADA', now(), 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-08', now(), 'zz', '[]', null, null, 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-09', now(), 'zz', '[]', 'COMPLETADA', null, 'zz', 'ZONA-01'),
    ('ZZ-ENSAYO-1060-10', now(), 'zz', '[]', 'COMPLETADA', now() + interval '2 days', 'zz', 'ZONA-01')`);
  ok((await q(`select version::int v from wh.ops_meta where dominio = 'listas_sombra'`))[0].v === 1, 'B INSERT de 10 filas = 1 bump');
  await q(`update wh.listas_sombra set nota = 'zz2' where id_lista like 'ZZ-ENSAYO-1060-%'`);
  await q(`delete from wh.listas_sombra where id_lista = 'ZZ-ENSAYO-1060-08'`);
  ok((await q(`select version::int v from wh.ops_meta where dominio = 'listas_sombra'`))[0].v === 1, 'B mas escrituras en la misma tx: sigue 1 bump (guard por tx)');
  await q(`set constraints wh.tg_bump_ops_listas_sombra deferred`);

  // ── C) listas vigentes vs leer_tabla_rls + filtro del cliente ──
  let t0 = Date.now();
  const full = (await q(`select wh.leer_tabla_rls('listas_sombra')::text t`))[0].t; const msFull = Date.now() - t0;
  t0 = Date.now();
  const nueva = (await q(`select wh.listas_sombra_vigentes_rls()::text t`))[0].t; const msNueva = Date.now() - t0;
  const jf = JSON.parse(full), jn = JSON.parse(nueva);
  ok(jn.ok === true && Array.isArray(jn.data), `C shape {ok,data}: ${jn.data.length}/${jf.data.length} filas, ${nueva.length}/${full.length} bytes, ${msNueva}/${msFull} ms`);
  const setFull = new Set(jf.data.map(r => JSON.stringify(r)));
  ok(jn.data.every(r => setFull.has(JSON.stringify(r))), 'C la nueva es subconjunto exacto de leer_tabla_rls (filas identicas)');
  ok(eq(jn.data.map(r => r.id_lista), [...jn.data.map(r => r.id_lista)].sort()), 'C mismo orden (id_lista asc)');
  for (const inc of [false, true]) {
    const a = filtroCliente(jf.data, inc), b = filtroCliente(jn.data, inc);
    ok(eq(a, b), `C filtro del cliente incluirCompletadas=${inc}: ${b.length} filas, identico a hoy`);
  }
  const ids = jn.data.map(r => r.id_lista).filter(x => x.startsWith('ZZ-ENSAYO-1060-'));
  ok(eq(ids, ['ZZ-ENSAYO-1060-01', 'ZZ-ENSAYO-1060-02', 'ZZ-ENSAYO-1060-03', 'ZZ-ENSAYO-1060-04', 'ZZ-ENSAYO-1060-05', 'ZZ-ENSAYO-1060-07', 'ZZ-ENSAYO-1060-10']),
     `C sinteticas devueltas: ${ids.map(x => x.slice(-2)).join(',')} (esperado 01,02,03,04,05[ayer],07,10; fuera 06[anteayer],09[sin fecha])`);

  // ── D) pickup por id ──
  t0 = Date.now();
  const pk = JSON.parse((await q(`select wh.leer_tabla_rls('pickups')::text t`))[0].t); const msPk = Date.now() - t0;
  const muestra = [pk.data[0], pk.data[Math.floor(pk.data.length / 2)], pk.data[pk.data.length - 1]].filter(Boolean);
  for (const row of muestra) {
    t0 = Date.now();
    const r = JSON.parse((await q(`select wh.get_pickup_rls($1::jsonb)::text t`, [JSON.stringify({ idPickup: row.id_pickup })]))[0].t);
    ok(r.ok === true && eq(r.data, row), `D ${row.id_pickup}: fila identica a leer_tabla_rls (${Date.now() - t0} ms vs ${msPk} ms tabla completa de ${pk.data.length})`);
  }
  if (muestra[0]) {
    const id = muestra[0].id_pickup;
    for (const k of ['id_pickup', 'id']) {
      const r = JSON.parse((await q(`select wh.get_pickup_rls($1::jsonb)::text t`, [JSON.stringify({ [k]: id })]))[0].t);
      ok(r.ok === true && r.data.id_pickup === id, `D alias de llave '${k}'`);
    }
    const r2 = JSON.parse((await q(`select wh.get_pickup_rls($1::jsonb)::text t`, [JSON.stringify({ idPickup: '', id: id })]))[0].t);
    ok(r2.ok === true && r2.data.id_pickup === id, 'D idPickup vacio cae al alias');
  }
  const nf = (await q(`select wh.get_pickup_rls('{"idPickup":"ZZ-NO-EXISTE-1060"}')::text t`))[0].t;
  ok(nf === '{"ok": false, "error": "Pickup no encontrado"}', `D no encontrado: ${nf}`);
  for (const e of [`'{}'::jsonb`, 'null::jsonb', `'{"idPickup":"  "}'::jsonb`]) {
    const r = (await q(`select wh.get_pickup_rls(${e})::text t`))[0].t;
    ok(r.includes('FALTA_ID_PICKUP'), `D sin id (${e}): ${r}`);
  }

  // ── E) autorizacion (mismo patron que leer_tabla_rls) ──
  for (const [app, esperado] of [['warehouseMos', true], ['mosExpress', false]]) {
    const a = await comoApp(app, `select wh.listas_sombra_vigentes_rls()->>'ok' l, wh.get_pickup_rls('{"idPickup":"x"}')->>'error' p,
                                         wh.leer_tabla_rls('listas_sombra')->>'ok' ref`);
    ok((a.l === 'true') === esperado && (a.ref === 'true') === esperado && (esperado ? a.p === 'Pickup no encontrado' : a.p === 'APP_NO_AUTORIZADA'),
       `E authenticated app=${app}: listas ok=${a.l}, pickup=${a.p}, leer_tabla_rls ok=${a.ref}`);
  }

  // ── F) rollback ──
  await c.query(RB);
  const desp = {
    meta: (await q(`select count(*)::int n from wh.ops_meta where dominio = 'listas_sombra'`))[0].n,
    trg: (await q(`select count(*)::int n from pg_trigger where tgname = 'tg_bump_ops_listas_sombra'`))[0].n,
    fn: (await q(`select count(*)::int n from pg_proc p join pg_namespace n on n.oid = p.pronamespace
                   where n.nspname = 'wh' and p.proname in ('listas_sombra_vigentes_rls','get_pickup_rls')`))[0].n
  };
  ok(eq(desp, antes), `F 1060_rollback.sql deja el estado previo ${JSON.stringify(desp)}`);
} catch (e) {
  fallas++;
  console.log('ERROR', e.message);
} finally {
  await c.query('rollback').catch(() => {});
  const fin = (await q(`select (select count(*)::int from wh.ops_meta where dominio = 'listas_sombra') meta,
                               (select count(*)::int from pg_trigger where tgname = 'tg_bump_ops_listas_sombra') trg,
                               (select count(*)::int from wh.listas_sombra where id_lista like 'ZZ-ENSAYO-1060-%') zz`))[0];
  console.log('ROLLBACK hecho · estado vivo tras el ensayo:', JSON.stringify(fin));
  await c.end();
}
console.log(fallas ? `RESULTADO: ${fallas} FALLA(S)` : 'RESULTADO: GO (0 fallas)');
process.exitCode = fallas ? 1 : 0;
