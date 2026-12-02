// Ensayo 1071: aplica 1071_guias_delta.sql dentro de una transacción, corre el CÓDIGO REAL del cliente (bloque
// [1071-guias-delta-ini..fin] de js/api.js) contra la base y hace ROLLBACK siempre.
// OJO: ALTER TABLE toma lock exclusivo de wh.guias hasta el ROLLBACK → el ensayo debe durar pocos segundos.
const {Client}=require('C:/Users/ISO/LaJuntaDePaty/node_modules/pg');
const fs=require('fs');
const dir=__dirname;
const API=process.argv[2]||'C:/Users/ISO/ecosistema MOS/_wt/wh-guias-delta/js/api.js';
const src=fs.readFileSync(API,'utf8');
const blk=src.slice(src.indexOf('// [1071-guias-delta-ini]'),src.indexOf('// [1071-guias-delta-fin]'));
if(blk.length<500)throw new Error('no encontré el bloque del cliente');
(async()=>{
  const c=new Client({connectionString:fs.readFileSync('C:/Users/ISO/.sb_db.url','utf8').trim(),ssl:{rejectUnauthorized:false},statement_timeout:20000});
  await c.connect();
  let fallas=0;const ok=(cond,msg)=>{console.log((cond?'OK  ':'FALLA ')+msg);if(!cond)fallas++;};
  const tablas=['guias','pickups','mermas','preingresos','envasados','listas_sombra','producto_nuevo','lotes_vencimiento'];
  const md5=async t=>(await c.query("select md5(j::text) h, octet_length(j::text) b from (select wh.leer_tabla_rls($1) j) x",[t])).rows[0];
  // Lecturas "antes" FUERA de la transacción (no alargan el lock).
  const antes={};for(const t of tablas)antes[t]=await md5(t);
  let t0=Date.now();await c.query("select wh.leer_tabla_rls('guias')");const msFullAntes=Date.now()-t0;
  const T0=Date.now();
  try{
    await c.query('begin');
    await c.query("set local idle_in_transaction_session_timeout='30s'");
    await c.query("select set_config('request.jwt.claims','{\"app\":\"warehouseMos\"}',true)");
    await c.query(fs.readFileSync(dir+'/1071_guias_delta.sql','utf8'));
    const despues={};for(const t of tablas)despues[t]=await md5(t);
    for(const t of tablas)ok(antes[t].h===despues[t].h,'leer_tabla_rls('+t+') idéntica byte a byte ('+antes[t].b+' bytes)');
    const legacy=async()=>(await c.query("select wh.leer_tabla_rls('guias') j")).rows[0].j.data;
    // Mock de red: llama a la RPC real en la transacción y mide bytes del JSON tal como lo serializa la base.
    const log=[];let rpc404=false;
    const _sbRpcWH=async(fn,args)=>{
      if(fn==='guias_desde_rls'&&rpc404){const e=new Error('rpc directo HTTP 404');e.status=404;e.permanente=true;throw e;}
      let r;
      if(fn==='guias_desde_rls')r=(await c.query("select j, octet_length(j::text) b from (select wh.guias_desde_rls($1::timestamptz) j) x",[args.p_desde])).rows[0];
      else if(fn==='leer_tabla_rls')r=(await c.query("select j, octet_length(j::text) b from (select wh.leer_tabla_rls($1) j) x",[args.p_tabla])).rows[0];
      else throw new Error('rpc inesperada '+fn);
      log.push({fn,desde:args.p_desde===undefined?'-':args.p_desde,b:r.b,n:(r.j.data||[]).length});
      return JSON.parse(JSON.stringify(r.j));   // como llega por PostgREST (objeto nuevo)
    };
    const store=new Map();
    const OfflineManager={idbKvGet:async k=>store.has(k)?structuredClone(store.get(k)):undefined,idbKvPut:async(k,v)=>{store.set(k,structuredClone(v));}};
    const nuevaInstancia=()=>{
      const _rpcNuevaAusente={};
      const _rpcNuevaDisponible=fn=>!_rpcNuevaAusente[fn];
      const _rpcNuevaFallo=(fn,e)=>{if(e&&e.status===404)_rpcNuevaAusente[fn]=Date.now();};
      return new Function('_sbRpcWH','_rpcNuevaDisponible','_rpcNuevaFallo','_rpcNuevaAusente','OfflineManager','setTimeout','clearTimeout',
        blk+'\nreturn {_guiasLeerDelta,_guiasFusionar,_gd,_gdPersistir};')(_sbRpcWH,_rpcNuevaDisponible,_rpcNuevaFallo,_rpcNuevaAusente,OfflineManager,
        (fn)=>{fn();return 1;},()=>{});   // persistencia inmediata en el ensayo
    };
    const igual=async(filas,msg)=>{const L=await legacy();ok(JSON.stringify(filas)===JSON.stringify(L),msg+' == leer_tabla_rls (byte a byte, '+L.length+' filas)');};
    const ultimo=()=>log[log.length-1];
    // A. primera lectura → set completo
    let m=nuevaInstancia();
    let f=await m._guiasLeerDelta();
    ok(ultimo().desde===null,'1ª lectura = set completo ('+ultimo().b+' bytes)');
    await igual(f,'A completo');
    // B. sin cambios → delta
    f=await m._guiasLeerDelta();const bSin=ultimo();
    ok(bSin.desde!==null&&bSin.desde!=='-','2ª lectura = delta');
    console.log('     delta sin cambios: '+bSin.n+' filas / '+bSin.b+' bytes (antes '+antes.guias.b+' bytes)');
    await igual(f,'B delta sin cambios');
    // C. cambios simulados
    const ins="insert into wh.guias (id_guia,tipo,fecha,usuario,estado,comentario) values ($1,'ENSAYO',now(),'ensayo','ABIERTA','1071')";
    for(const id of ['G0000ENSAYO1071','G_L1781500000000ensayo','GZZZENSAYO1071','GTMPENSAYO1071','GREN1071A'])await c.query(ins,[id]);
    const ex=(await c.query("select id_guia from wh.guias where estado='CERRADA' and tipo<>'ENSAYO' order by id_guia limit 5")).rows.map(r=>r.id_guia);
    const ua0=(await c.query("select actualizado from wh.guias where id_guia=$1",[ex[2]])).rows[0].actualizado;
    await c.query("update wh.guias set estado='ANULADA' where id_guia=$1",[ex[0]]);              // anulación
    await c.query("update wh.guias set comentario=coalesce(comentario,'')||' ·1071' where id_guia=$1",[ex[1]]);
    await c.query("update wh.guias set estado=estado where id_guia=$1",[ex[2]]);                 // no-op
    const ua1=(await c.query("select actualizado from wh.guias where id_guia=$1",[ex[2]])).rows[0].actualizado;
    ok(+ua0===+ua1,'UPDATE sin cambios conserva actualizado');
    const borr=(await c.query("select g.id_guia from wh.guias g where not exists (select 1 from wh.guia_detalle d where d.id_guia=g.id_guia) and g.estado='CERRADA' order by g.id_guia limit 2")).rows.map(r=>r.id_guia);
    await c.query("delete from wh.guias where id_guia=$1",[borr[0]]);                            // borrado real
    const fila=(await c.query("select * from wh.guias where id_guia=$1",[borr[1]])).rows[0];
    await c.query("delete from wh.guias where id_guia=$1",[borr[1]]);                            // borrar y re-crear
    await c.query("insert into wh.guias select * from jsonb_populate_record(null::wh.guias,$1::jsonb)",[JSON.stringify(fila)]);
    await c.query("delete from wh.guias where id_guia='GTMPENSAYO1071'");                       // nace y muere en la ventana
    await c.query("update wh.guias set id_guia='GREN1071B' where id_guia='GREN1071A'");          // cambio de id
    f=await m._guiasLeerDelta();const bCon=ultimo();
    console.log('     delta con cambios: '+bCon.n+' filas / '+bCon.b+' bytes');
    const dres=(await c.query("select wh.guias_desde_rls(now()) j")).rows[0].j;
    ok(dres.borrados.includes(borr[0])&&dres.borrados.includes('GREN1071A')&&!dres.borrados.includes(borr[1]),'lápidas: borrada y renombrada sí, re-creada no');
    ok(!dres.data.some(r=>'actualizado' in r),'filas del delta sin la columna interna');
    await igual(f,'C tras inserts/updates/anulación/borrados/renombre');
    // D. "recarga de la app": instancia nueva lee IDB y pide delta, no completo
    m=nuevaInstancia();f=await m._guiasLeerDelta();
    ok(ultimo().desde!==null,'recarga: arranca desde IDB con delta ('+ultimo().b+' bytes)');
    await igual(f,'D recarga');
    // E. copia local corrupta (falta una fila) → no cuadra → completo
    const st=store.get('guias_delta');st.rows.splice(100,1);st.total=st.rows.length;
    m=nuevaInstancia();const nAntes=log.length;f=await m._guiasLeerDelta();
    ok(log.length-nAntes===2&&ultimo().desde===null,'delta que no cuadra → set completo');
    await igual(f,'E recuperación');
    // F. marca de más de 7 días → DESDE_VIEJO → completo
    store.get('guias_delta').hasta=new Date(Date.now()-8*864e5).toISOString();
    m=nuevaInstancia();f=await m._guiasLeerDelta();ok(ultimo().desde===null,'marca vieja → set completo');await igual(f,'F');
    // G. completo diario
    store.get('guias_delta').fullTs=Date.now()-25*3600e3;
    m=nuevaInstancia();const n0=log.length;f=await m._guiasLeerDelta();ok(log.length-n0===1&&ultimo().desde===null,'más de 24 h → set completo directo');
    // H. RPC ausente → leer_tabla_rls
    rpc404=true;m=nuevaInstancia();f=await m._guiasLeerDelta();ok(ultimo().fn==='leer_tabla_rls','RPC ausente (404) → leer_tabla_rls');await igual(f,'H respaldo');
    f=await m._guiasLeerDelta();ok(ultimo().fn==='leer_tabla_rls','404 recordado: no reintenta la RPC');
    rpc404=false;
    // I. orden: fusión pura con posiciones del servidor en zonas distintas del orden
    ok(JSON.stringify(f.map(r=>r.id_guia))===JSON.stringify((await legacy()).map(r=>r.id_guia)),'orden id_guia idéntico al del servidor (collation ICU)');
    // J. otra app rechazada
    await c.query("select set_config('request.jwt.claims','{\"app\":\"mosExpress\"}',true)");
    ok((await c.query("select wh.guias_desde_rls(null) j")).rows[0].j.error==='APP_NO_AUTORIZADA','claim de otra app rechazado');
    await c.query("select set_config('request.jwt.claims','{\"app\":\"warehouseMos\"}',true)");
    // K. tiempos en la base
    t0=Date.now();await c.query("select wh.guias_desde_rls(now())");const msDelta=Date.now()-t0;
    t0=Date.now();await c.query("select wh.leer_tabla_rls('guias')");const msFull=Date.now()-t0;
    const ea=(await c.query("explain (analyze, buffers) select wh.guias_desde_rls(now())")).rows.map(r=>r['QUERY PLAN']).join(' | ');
    console.log('     tiempo ida-vuelta: completo '+msFullAntes+' ms (antes) / '+msFull+' ms · delta '+msDelta+' ms');
    console.log('     explain delta: '+ea.slice(0,300));
    console.log('     grants guias_desde_rls: '+JSON.stringify((await c.query("select proacl from pg_proc where proname='guias_desde_rls'")).rows[0].proacl));
    console.log(fallas?('FALLAS: '+fallas):'TODO OK');
  }catch(e){console.log('ERR',e.message);fallas++;}
  finally{await c.query('rollback');console.log('ROLLBACK hecho · lock de wh.guias retenido ~'+(Date.now()-T0)+' ms');
    const r=await c.query("select count(*) n from information_schema.columns where table_schema='wh' and table_name='guias' and column_name='actualizado'");
    console.log('columna actualizado tras rollback: '+r.rows[0].n+' (debe ser 0)');await c.end();}
})().catch(e=>console.log('ERR',e.message));
