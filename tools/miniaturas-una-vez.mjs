// Paso de una sola vez: crea <nombre>.mini (WebP 200px) junto a las fotos que las listas muestran en miniatura.
// Lee por la URL pública (los depósitos son públicos); escribe SOLO con la CLI `supabase` ya iniciada
// (este script no ve ni guarda claves). Nunca sobrescribe: si la miniatura existe, se salta.
// Se puede repetir: retoma desde el registro CSV.
//
//   node tools/miniaturas-una-vez.mjs --csv <registro.csv> [--limite 5] [--solo bucket/ruta ...]
//   node tools/miniaturas-una-vez.mjs --csv <registro.csv> --deshacer     (borra lo que el registro dice haber creado)
//
// `sharp` se toma de la carpeta indicada en SHARP_DESDE (un proyecto que ya lo tenga instalado) o del módulo local.
import { createRequire } from 'node:module';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const REF = 'rzbzdeipbtqkzjqdchqk';
const PUBLICO = `https://${REF}.supabase.co/storage/v1/object/public`;
const ALCANCE = ['producto-fotos/productos/', 'wh-fotos/cargadores/', 'wh-fotos/producto_nuevo/'];
const CABECERA = 'fecha_utc,bucket,objeto_mini,estado,bytes_original,bytes_mini,detalle';

const args = process.argv.slice(2);
const opt = n => { const i = args.indexOf(n); return i < 0 ? null : args[i + 1]; };
const CSV = opt('--csv');
if (!CSV) throw new Error('falta --csv <archivo>');
const LIMITE = Number(opt('--limite') || Infinity);
const SOLO = args.includes('--solo') ? args.slice(args.indexOf('--solo') + 1).filter(a => !a.startsWith('--')) : null;

const run = promisify(execFile);
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'mini-'));
const dormir = ms => new Promise(r => setTimeout(r, ms));
const limpio = t => String(t || '').replace(/eyJ[\w-]+\.[\w-]+\.[\w-]+|sb[a-z]?_[\w-]{16,}/g, '[oculto]')
  .split(/\r?\n/).filter(l => l && !/new version of Supabase|recommend updating/.test(l)).join(' ').slice(0, 300);

async function cli(a) {
  const { stdout, stderr } = await run('supabase', ['--experimental', ...a, '--project-ref', REF],
    { cwd: TMP, maxBuffer: 32 * 1024 * 1024, timeout: 10 * 60 * 1000 });
  return stdout + stderr;
}

const urlDe = obj => PUBLICO + '/' + obj.split('/').map(encodeURIComponent).join('/');
async function cabecera(obj) {
  const r = await fetch(urlDe(obj), { method: 'HEAD', signal: AbortSignal.timeout(20000) });
  return { status: r.status, tam: r.headers.get('content-length'), fecha: r.headers.get('last-modified'), etag: r.headers.get('etag') };
}

function anotar(bucket, objeto, estado, orig = '', mini = '', detalle = '') {
  const q = v => `"${String(v).replace(/"/g, '""')}"`;
  fs.appendFileSync(CSV, [new Date().toISOString(), bucket, objeto, estado, orig, mini, detalle].map(q).join(',') + '\n');
}
function leerRegistro() {
  if (!fs.existsSync(CSV)) { fs.writeFileSync(CSV, CABECERA + '\n'); return []; }
  return fs.readFileSync(CSV, 'utf8').split(/\r?\n/).slice(1).filter(Boolean)
    .map(l => [...l.matchAll(/"((?:[^"]|"")*)"/g)].map(m => m[1].replace(/""/g, '"')))
    .map(([, bucket, objeto, estado]) => ({ bucket, objeto, estado }));
}

async function listar() {
  const cache = CSV.replace(/\.csv$/, '') + '.lista.json';
  if (fs.existsSync(cache)) return JSON.parse(fs.readFileSync(cache, 'utf8'));
  const todo = [];
  for (const pref of ALCANCE) {
    const salida = await cli(['storage', 'ls', '-r', 'ss:///' + pref]);
    const json = JSON.parse(salida.split(/\r?\n/).find(l => l.startsWith('{"paths"')));
    todo.push(...json.paths.map(p => p.replace(/^\//, '')));
    console.log(pref, json.paths.length);
  }
  fs.writeFileSync(cache, JSON.stringify(todo));
  return todo;
}

async function deshacer() {
  const filas = leerRegistro();
  // 'subiendo' sin cierre = pudo quedar creada (proceso cortado): también se borra.
  const creadas = [...new Set(filas.filter(f => f.estado === 'creada' || f.estado === 'subiendo').map(f => f.objeto))]
    .filter(o => o.endsWith('.mini') && !filas.some(f => f.objeto === o && f.estado === 'borrada'));
  console.log('a borrar:', creadas.length);
  for (const obj of creadas) {
    try { await cli(['storage', 'rm', 'ss:///' + obj, '--yes']); anotar(obj.split('/')[0], obj, 'borrada'); }
    catch (e) { anotar(obj.split('/')[0], obj, 'error_borrar', '', '', limpio(e.stderr || e.message)); }
    await dormir(700);
  }
}

async function crear() {
  const sharp = createRequire(path.join(process.env.SHARP_DESDE || process.cwd(), 'x.js'))('sharp');
  const hechas = new Set(leerRegistro().filter(f => f.estado === 'creada' || f.estado === 'saltada_existe').map(f => f.objeto));
  let lista = SOLO || await listar();
  lista = lista.filter(o => ALCANCE.some(p => o.startsWith(p)) && /\.(jpe?g|png|webp)$/i.test(o) && !o.startsWith('producto-fotos/productos/_config'));
  const pendientes = lista.filter(o => !hechas.has(o + '.mini')).slice(0, LIMITE);
  console.log('en alcance', lista.length, '· pendientes en esta corrida', pendientes.length);

  let n = 0, errores = 0, seguidos = 0;
  for (const obj of pendientes) {
    const bucket = obj.split('/')[0], mini = obj + '.mini';
    let tamOrig = '';
    try {
      if (/[%#?]/.test(obj)) throw new Error('nombre con %, # o ?: revisar a mano');
      const ya = await cabecera(mini);
      if (ya.status === 200) { anotar(bucket, mini, 'saltada_existe'); }
      else {
        if (ya.status !== 400 && ya.status !== 404) throw new Error('no se pudo saber si existe: HTTP ' + ya.status);
        const r = await fetch(urlDe(obj), { signal: AbortSignal.timeout(60000) });
        if (!r.ok) throw new Error('descarga HTTP ' + r.status);
        const original = Buffer.from(await r.arrayBuffer()); tamOrig = original.length;
        const chica = await sharp(original).rotate().resize(200, 200, { fit: 'inside', withoutEnlargement: true })
          .flatten({ background: '#ffffff' }).webp({ quality: 60 }).toBuffer();
        fs.writeFileSync(path.join(TMP, 'm.webp'), chica);   // la CLI toma "C:\..." como URL: se pasa relativo
        anotar(bucket, mini, 'subiendo', tamOrig, chica.length);
        try {
          await cli(['storage', 'cp', 'm.webp', 'ss:///' + mini, '--content-type', 'image/webp', '--cache-control', 'public, max-age=31536000, immutable']);
          anotar(bucket, mini, 'creada', tamOrig, chica.length);
        } catch (e) {
          const msg = limpio((e.stderr || '') + ' ' + (e.stdout || '') + ' ' + e.message);
          if (/duplicate|already exists|409/i.test(msg)) anotar(bucket, mini, 'saltada_existe');
          else throw new Error(msg);
        }
      }
      seguidos = 0;
    } catch (e) {
      errores++; seguidos++;
      anotar(bucket, mini, 'error', tamOrig, '', limpio(e.message));
      if (/429|rate limit|too many/i.test(e.message)) { console.log('límite de peticiones: pausa de 60 s'); await dormir(60000); }
      if (seguidos >= 5) { console.log('5 errores seguidos: me detengo. Último:', limpio(e.message)); break; }
    }
    if (++n % 25 === 0) { console.log(`${n}/${pendientes.length} · errores ${errores}`); await dormir(5000); }
    else await dormir(600);
  }
  console.log('fin', n, 'procesadas · errores', errores);
}

try { await (args.includes('--deshacer') ? deshacer() : crear()); }
finally { fs.rmSync(TMP, { recursive: true, force: true }); }
