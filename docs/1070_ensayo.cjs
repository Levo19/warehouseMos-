// Ensayo 1070: aplica dentro de una transacción, compara salida vieja vs nueva y hace ROLLBACK siempre.
const {Client}=require('C:/Users/ISO/LaJuntaDePaty/node_modules/pg');
const fs=require('fs');
const dir=__dirname;
(async()=>{
  const c=new Client({connectionString:fs.readFileSync('C:/Users/ISO/.sb_db.url','utf8').trim(),ssl:{rejectUnauthorized:false},statement_timeout:30000});
  await c.connect();
  const tablas=['pickups','mermas','producto_nuevo','preingresos','envasados','listas_sombra'];
  const leer=async t=>{const r=await c.query("select wh.leer_tabla_rls($1) j",[t]);return r.rows[0].j;};
  const md5=async t=>{const r=await c.query("select md5(wh.leer_tabla_rls($1)::text) h, octet_length(wh.leer_tabla_rls($1)::text) b",[t]);return r.rows[0];};
  try{
    await c.query('begin');
    await c.query("select set_config('request.jwt.claims','{\"app\":\"warehouseMos\"}',true)");
    const antes={};for(const t of tablas)antes[t]=await md5(t);
    const pkAntes=await leer('pickups');
    let t0=Date.now();await leer('pickups');const msAntes=Date.now()-t0;
    await c.query(fs.readFileSync(dir+'/1070_pickups_activos.sql','utf8'));
    const despues={};for(const t of tablas)despues[t]=await md5(t);
    const pkDesp=await leer('pickups');
    t0=Date.now();await leer('pickups');const msDesp=Date.now()-t0;
    const vivos=a=>JSON.stringify(a.data.filter(r=>['PENDIENTE','EN_PROCESO'].includes(r.estado)));
    let fallas=0;
    const ok=(cond,msg)=>{console.log((cond?'OK  ':'FALLA ')+msg);if(!cond)fallas++;};
    ok(pkAntes.ok===true&&pkDesp.ok===true,'pickups ok=true antes y después');
    ok(vivos(pkAntes)===vivos(pkDesp),'lista PENDIENTE/EN_PROCESO idéntica byte a byte ('+JSON.parse(vivos(pkDesp)).length+' filas)');
    const idsD=new Set(pkDesp.data.map(r=>r.id_pickup));
    ok(pkDesp.data.every(r=>pkAntes.data.some(a=>a.id_pickup===r.id_pickup&&JSON.stringify(a)===JSON.stringify(r))),'toda fila nueva existe idéntica en la salida vieja');
    const orden=pkDesp.data.map(r=>r.id_pickup);ok(JSON.stringify(orden)===JSON.stringify(pkAntes.data.map(r=>r.id_pickup).filter(id=>idsD.has(id))),'mismo orden (id_pickup asc)');
    for(const t of tablas.slice(1))ok(antes[t].h===despues[t].h,t+' idéntica ('+antes[t].b+' bytes)');
    const r=await c.query("select wh.leer_tabla_rls('no_existe') j");ok(r.rows[0].j.error==='TABLA_NO_PERMITIDA','whitelist sigue');
    await c.query("select set_config('request.jwt.claims','{\"app\":\"mosExpress\"}',true)");
    const r2=await c.query("select wh.leer_tabla_rls('pickups') j");ok(r2.rows[0].j.error==='APP_NO_AUTORIZADA','claim de otra app sigue rechazado');
    console.log('pickups: '+pkAntes.data.length+' filas / '+antes.pickups.b+' bytes / '+msAntes+' ms  ->  '+pkDesp.data.length+' filas / '+despues.pickups.b+' bytes / '+msDesp+' ms');
    console.log(fallas?('FALLAS: '+fallas):'TODO OK');
  }finally{await c.query('rollback');await c.end();console.log('ROLLBACK hecho');}
})().catch(e=>console.log('ERR',e.message));
