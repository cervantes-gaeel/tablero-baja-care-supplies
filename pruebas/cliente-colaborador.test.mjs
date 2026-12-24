/* Prueba de cliente (página real + emuladores de Firestore y Auth).
   Uso:  cd pruebas && npm install && npx playwright-core install chromium && npm run test:cliente
   (o CHROME=/ruta/a/chrome npm run test:cliente). Requiere Java (emuladores).
   - Siembra como producción: fuentes nuevas activas y la T-129 cargada.
   - Colaborador: ve la licitación en Inicio y en la lista, abre el
     detalle (94 pasos), marca un paso, sin botón de carga, sin Excel
     original ni precios.
   - Supervisor al que le bajan el rol a Colaborador en plena sesión y
     luego "recarga": sigue viendo y abriendo la licitación.
   - Permiso negado (reglas de prueba que lo niegan): la pantalla lo dice
     y "Reintentar" la recupera; nada de 0 silencioso ni "Cargando…".
   - La copia local con licitaciones ya no se descarta al recargar.
   Nada toca producción: el proyecto es demo-fase1 y la página se
   sirve aquí mismo con useEmulator inyectado. Funciona SIN internet:
   el SDK de Firebase se sirve desde node_modules/firebase (misma versión
   10.12.2 que la página) y el navegador bloquea todo lo que no sea local. */
import {initializeTestEnvironment} from "@firebase/rules-unit-testing";
import {doc,setDoc,getDoc,getDocs,collection,writeBatch} from "firebase/firestore";
import {chromium} from "playwright-core";
import fs from "fs";import path from "path";import http from "http";import crypto from "crypto";
import {createRequire} from "module";
const require=createRequire(import.meta.url);
const REPO=path.resolve(path.dirname(new URL(import.meta.url).pathname),"..");
const LX=require(REPO+"/licitaciones-excel.js"),F0=require(REPO+"/licitaciones-fase0.js");
const ExcelJS=require("exceljs");
const PROYECTO="demo-fase1",LIC="lic-LA-50-GYR-050GYR003-T-129-2026",CLAVE="prueba123";
const REGLAS=fs.readFileSync(REPO+"/firestore.rules","utf8");
const ROLES={"cervantes.gaeel@gmail.com":{role:"admin",name:"Gael"},
  "sup@bajacs.com":{role:"supervisor",name:"Sup"},"col@bajacs.com":{role:"colaborador",name:"Colaboradora"}};

let ok=0,bad=0;
/* SOLO="Fase 4" corre solo las pruebas cuyo nombre lo contiene. */
async function t(n,f){if(process.env.SOLO&&n.indexOf(process.env.SOLO)<0)return;try{await f();ok++;console.log("  ✓ "+n);}
  catch(e){bad++;console.log("  ✗ "+n+"\n    "+(e&&e.message||e)+"\n    "+String(e&&e.stack||"").split("\n").filter(l=>/cliente-colaborador/.test(l)).slice(0,3).join(" <- "));}}
function check(c,m){if(!c)throw new Error(m);}

/* --- servidor de la página con useEmulator inyectado --- */
const FIREBASE_DIR=path.dirname(require.resolve("firebase/package.json"));
const CDN="https://www.gstatic.com/firebasejs/10.12.2/";
const tipos={".html":"text/html; charset=utf-8",".js":"text/javascript",".json":"application/json",
  ".css":"text/css",".png":"image/png",".jpg":"image/jpeg",".svg":"image/svg+xml",".webp":"image/webp"};
const server=http.createServer((req,res)=>{
  let p=decodeURIComponent(req.url.split("?")[0]);if(p==="/")p="/index.html";
  if(p.startsWith("/__firebase/")){
    const fb=path.join(FIREBASE_DIR,path.basename(p));
    if(!/^firebase-[a-z-]+-compat\.js$/.test(path.basename(p))||!fs.existsSync(fb)){res.writeHead(404);res.end();return;}
    res.writeHead(200,{"content-type":"text/javascript","cache-control":"no-store"});res.end(fs.readFileSync(fb));return;
  }
  const f=path.join(REPO,p);
  if(!f.startsWith(REPO)||!fs.existsSync(f)||fs.statSync(f).isDirectory()){res.writeHead(404);res.end();return;}
  let body=fs.readFileSync(f);
  if(p==="/index.html"){
    let s=body.toString("utf8");
    s=s.replace("firebase.initializeApp(FIREBASE_CONFIG);",
      "FIREBASE_CONFIG=Object.assign({},FIREBASE_CONFIG,{projectId:'"+PROYECTO+"'});firebase.initializeApp(FIREBASE_CONFIG);");
    s=s.replace("  var auth=firebase.auth();\n  db=firebase.firestore();",
      "  var auth=firebase.auth();auth.useEmulator('http://127.0.0.1:9099');\n  db=firebase.firestore();db.useEmulator('127.0.0.1',8080);");
    if(s.indexOf("db.useEmulator")<0)throw new Error("No se pudo inyectar useEmulator en index.html");
    if(s.indexOf(CDN)<0)throw new Error("index.html ya no usa "+CDN+": actualiza la versión en esta prueba y en package.json");
    s=s.split(CDN).join("/__firebase/");
    body=Buffer.from(s);
  }
  res.writeHead(200,{"content-type":tipos[path.extname(f)]||"application/octet-stream","cache-control":"no-store"});
  res.end(body);
});
await new Promise(r=>server.listen(8766,"127.0.0.1",r));
const URL_APP="http://127.0.0.1:8766/index.html";

/* --- emulador: sembrar, roles, reglas --- */
const env=await initializeTestEnvironment({projectId:PROYECTO,
  firestore:{rules:REGLAS,host:"127.0.0.1",port:8080}});
async function sinReglas(fn){await env.withSecurityRulesDisabled(async ctx=>fn(ctx.firestore()));}
async function ponerRol(email,rol){
  const r=JSON.parse(JSON.stringify(ROLES));r[email]={role:rol,name:r[email].name};
  await sinReglas(f=>setDoc(doc(f,"configuracion/usuariosRoles"),{usuariosRoles:r}));
}
async function cargarReglas(texto){
  const r=await fetch("http://127.0.0.1:8080/emulator/v1/projects/"+PROYECTO+":securityRules",
    {method:"PUT",headers:{"content-type":"application/json"},body:JSON.stringify({rules:{files:[{name:"firestore.rules",content:texto}]}})});
  if(!r.ok)throw new Error("no se cargaron reglas: "+r.status+" "+await r.text());
}
async function crearUsuario(email){
  await fetch("http://127.0.0.1:9099/identitytoolkit.googleapis.com/v1/accounts:signUp?key=fake",
    {method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify({email,password:CLAVE})});
}
await sinReglas(async f=>{
  await setDoc(doc(f,"configuracion/usuariosRoles"),{usuariosRoles:ROLES});
  await setDoc(doc(f,"configuracion/licitaciones"),{fuenteDatos:"nueva",viejoLicitacionesBloqueado:true,ivaPorDefecto:0.08});
  await setDoc(doc(f,"configuracion/portal"),{fuenteDatos:"nueva",viejoMultiproyectosBloqueado:true});
  await setDoc(doc(f,"proyectos/proy-activo"),{id:"proy-activo",idAnterior:"proy-activo",name:"Proyecto activo",
    desc:"Prueba",orden:0,eliminado:false,resumen:{etapas:0,pasos:0,completados:0}});
  await setDoc(doc(f,"parametros/principales"),{usuariosRoles:ROLES,
    multiproyectos:{projects:[],licitaciones:[],activity:[],programasCatalogo:[]}});
  const html=fs.readFileSync(REPO+"/index.html","utf8");const ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
  const ETAPAS=new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
  const buf=fs.readFileSync(REPO+"/pruebas/datos/T-129_plantilla_1.3.xlsx");
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(buf);
  const l=LX.leerPlantilla(LX.normalizarLibro(wb));
  const c=LX.armarCarga(l.datos,{etapasBase:ETAPAS,actor:"sup@bajacs.com",now:new Date().toISOString(),
    noEncontrados:l.noEncontrados,archivoBase64:buf.toString("base64"),
    archivo:{nombre:"T-129.xlsx",tamano:buf.length,sha256:crypto.createHash("sha256").update(buf).digest("hex")}});
  const docs=LX.documentosFirestore(c,F0.planMigration,F0.licitacionResumen,{actor:"sup@bajacs.com"});
  const b=writeBatch(f);docs.forEach(d=>b.set(doc(f,d.path),d.data));await b.commit();
});
for(const e of ["col@bajacs.com","sup@bajacs.com","cervantes.gaeel@gmail.com"])await crearUsuario(e);

/* --- navegador --- */
/* CHROME=/ruta; si no, Chrome del sistema; si no, el Chromium que bajó
   "npx playwright-core install chromium". */
const CHROME=process.env.CHROME||(fs.existsSync("/usr/bin/google-chrome")?"/usr/bin/google-chrome":undefined);
const browser=await chromium.launch({executablePath:CHROME,
  args:["--no-sandbox","--proxy-bypass-list=127.0.0.1;localhost;<-loopback>",
    "--disable-features=LocalNetworkAccessChecks,BlockInsecurePrivateNetworkRequests,PrivateNetworkAccessSendPreflights,PrivateNetworkAccessRespectPreflightResults"]});
async function abrir(ctx,ruta){
  const pg=await ctx.newPage();pg.__errores=[];
  pg.on("console",m=>{if(m.type()==="error")pg.__errores.push(m.text());});
  pg.on("pageerror",e=>pg.__errores.push("PAGEERROR "+e.message));
  await pg.goto(URL_APP+(ruta||""));
  await pg.waitForFunction(()=>window.firebase&&window.__bcsInitStarted,null,{timeout:20000});
  return pg;
}
async function entrar(pg,email){
  await pg.evaluate(([e,c])=>firebase.auth().signInWithEmailAndPassword(e,c),[email,CLAVE]);
  await pg.waitForFunction(()=>window.currentUser&&window.currentRole&&window.firstSnapshotDone,null,{timeout:20000});
}
async function ir(pg,hash){await pg.evaluate(h=>{location.hash=h;},hash);}
async function esperarLista(pg,n){
  await pg.waitForFunction(n=>view.name==="licitaciones"&&(state.licitaciones||[]).length===n
    &&!!document.querySelector(".view-title"),n,{timeout:15000});
}
async function esperarDetalle(pg){
  await pg.waitForFunction(()=>{const it=findLicitacion(view.licitacionId);
    return view.name==="licitacion"&&it&&it.stages.length===6
      &&document.querySelector(".project-head-text h2")
      &&document.querySelector(".project-head-text h2").textContent.indexOf("Cargando")<0;},null,{timeout:15000});
}
async function ctxNuevo(){
  const ctx=await browser.newContext({viewport:{width:1280,height:900},serviceWorkers:"block",acceptDownloads:true});
  /* Sin internet: solo la página local y los emuladores. */
  await ctx.route(u=>!/^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//.test(String(u)),r=>r.abort());
  return ctx;
}

await t("Colaborador: Inicio y lista muestran la licitación; sin botón de carga",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");
  await entrar(pg,"col@bajacs.com");
  check(await pg.evaluate(()=>currentRole)==="colaborador","rol");
  await pg.waitForFunction(()=>(state.licitaciones||[]).length===1,null,{timeout:15000});
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  const sub=await pg.textContent(".view-sub");check(/^1 licitación/.test(sub),"subtítulo: "+sub);
  check(!(await pg.$("#btnCargaExcel")),"no debe ver Cargar Excel");
  check(!(await pg.$("#btnNewLicitacion")),"no debe ver Crear sin Excel");
  check(!(await pg.$(".lic-fallo")),"sin aviso de fallo");
  await ctx.close();
});
await t("Colaborador: abre el detalle, marca un paso; sin Excel original ni precios",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  const pasos=await pg.evaluate(()=>findLicitacion(view.licitacionId).stages.reduce((n,s)=>n+s.steps.length,0));
  check(pasos===94,"pasos "+pasos);
  check(!(await pg.$('[data-lic-action="excel-original"]')),"no debe ver Descargar el Excel original");
  check(!(await pg.$('[data-lic-action="edit"]')),"no debe ver Editar licitación");
  const pasoId=await pg.evaluate(()=>{
    const b=document.querySelector("[data-lic-step-complete]");
    const li=b&&b.closest("[data-lic-step]");
    const id=li&&li.getAttribute("data-lic-step");
    b.click();return id;});
  check(pasoId,"no se encontró el paso a marcar");
  await pg.waitForTimeout(500);
  const dlg=await pg.$("#appDialogOverlay:not(.hidden) .btn-main, .app-dialog-overlay:not(.hidden) .btn-main");
  if(dlg)await dlg.click();
  let hecho=false;
  for(let i=0;i<20&&!hecho;i++){
    await pg.waitForTimeout(500);
    await sinReglas(async f=>{const s=await getDoc(doc(f,"licitaciones/"+LIC+"/pasos/"+pasoId));
      hecho=s.exists()&&s.data().done===true;});
  }
  check(hecho,"el paso "+pasoId+" no quedó marcado en Firestore");
  check(!pg.__errores.some(e=>/permission-denied|PAGEERROR/.test(e)),"errores: "+pg.__errores.join(" | "));
  await ctx.close();
});
await t("Supervisor al que bajan a Colaborador en la sesión, y luego recarga: sigue viendo y abriendo",async()=>{
  await ponerRol("sup@bajacs.com","supervisor");
  const ctx=await ctxNuevo();let pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"sup@bajacs.com");
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  check(await pg.$("#btnCargaExcel"),"Supervisor sí ve Cargar Excel");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  await ponerRol("sup@bajacs.com","colaborador");
  await pg.waitForFunction(()=>currentRole==="colaborador",null,{timeout:15000});
  await esperarDetalle(pg);
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  check(!(await pg.$("#btnCargaExcel")),"ya no debe ver Cargar Excel");
  await pg.close();
  pg=await abrir(ctx,"#/licitaciones");   /* recargar = página nueva, misma sesión y caché local */
  await pg.waitForFunction(()=>window.currentUser&&window.firstSnapshotDone,null,{timeout:20000});
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  check(!pg.__errores.some(e=>/Estado local ilegible/.test(e)),"la copia local se descartó: "+pg.__errores.join(" | "));
  await ctx.close();await ponerRol("sup@bajacs.com","supervisor");
});
async function raicesActivas(){
  let n=0,borradas=[];
  await sinReglas(async f=>{for(const id of [LIC]){const d=await getDoc(doc(f,"licitaciones/"+id));
    if(d.exists()&&!d.data().eliminado)n++;else borradas.push(id);}
    const pr=await getDoc(doc(f,"proyectos/proy-activo"));
    if(!(pr.exists()&&!pr.data().eliminado))borradas.push("proyectos/proy-activo");});
  return {n,borradas};
}
await t("Cambiar de cuenta en la misma pestaña NO borra licitaciones ni proyectos",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitaciones");
  const etapa=async(n,f)=>{try{await f();}catch(e){throw new Error(n+": "+e.message.split("\n")[0]+" "+JSON.stringify(await pg.evaluate(()=>({u:window.currentUser&&currentUser.email,r:window.currentRole,v:view.name,n:(state.licitaciones||[]).length}))));}};
  await etapa("entrar sup",()=>entrar(pg,"sup@bajacs.com"));
  await etapa("lista sup",async()=>{await ir(pg,"#/licitaciones");await esperarLista(pg,1);});
  await etapa("detalle sup",async()=>{await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);});
  await pg.evaluate(()=>firebase.auth().signOut());
  try{await pg.waitForFunction(()=>!window.currentUser,null,{timeout:15000});}
  catch(e){throw new Error("no salió: "+JSON.stringify(await pg.evaluate(()=>({u:window.currentUser&&currentUser.email,fu:firebase.auth().currentUser&&firebase.auth().currentUser.email})))+" "+pg.__errores.slice(-3).join(" | "));}
  try{await entrar(pg,"cervantes.gaeel@gmail.com");}
  catch(e){throw new Error("no entró el admin: "+JSON.stringify(await pg.evaluate(()=>({u:window.currentUser&&currentUser.email,r:window.currentRole,f:window.firstSnapshotDone})))+" "+JSON.stringify(await raicesActivas()));}
  await pg.waitForTimeout(3000);
  /* Cualquier guardado (como el que hace el portal al primer snapshot). */
  await pg.evaluate(()=>{persist();});
  await pg.waitForTimeout(5000);
  const r=await raicesActivas();
  check(r.n===1&&!r.borradas.length,"se borraron: "+r.borradas.join(", "));
  await etapa("lista admin tras cambiar de cuenta",async()=>{await ir(pg,"#/licitaciones");await esperarLista(pg,1);});
  await ctx.close();
});
const negarLista=REGLAS.replace("match /licitaciones/{licitacionId} {\n      allow get, list: if registered();",
  "match /licitaciones/{licitacionId} {\n      allow get, list: if isSupervisor();");
const iLic=REGLAS.indexOf("match /licitaciones/{licitacionId} {");
const negarPasos=REGLAS.slice(0,iLic)+REGLAS.slice(iLic).replace(
  "match /pasos/{pasoId} {\n        allow get, list: if registered();",
  "match /pasos/{pasoId} {\n        allow get, list: if isSupervisor();");
async function avisoDe(pg,donde){
  try{await pg.waitForSelector(".lic-fallo",{timeout:15000});}
  catch(e){throw new Error("sin aviso en "+donde+": "+JSON.stringify(await pg.evaluate(()=>({fallo:licFallo,
    n:state.licitaciones.length,view:view.name})))+" "+pg.__errores.slice(-3).join(" | "));}
  return pg.textContent(".lic-fallo");
}
await t("Lista negada: lo dice (no un 0 silencioso) y Reintentar la recupera",async()=>{
  check(negarLista!==REGLAS,"no se armaron las reglas de prueba");
  await cargarReglas(negarLista);
  try{
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitaciones");
    await entrar(pg,"col@bajacs.com");
    await ir(pg,"#/licitaciones");
    const txt=await avisoDe(pg,"la lista");
    check(/no tiene permiso/.test(txt)&&/permission-denied · licitaciones/.test(txt),"aviso: "+txt);
    await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fallo-lista.png"});
    await ir(pg,"#/");
    await avisoDe(pg,"Inicio");
    await cargarReglas(REGLAS);
    await pg.click("[data-lic-reintentar]");
    await pg.waitForFunction(()=>(state.licitaciones||[]).length===1&&!licFallo,null,{timeout:15000});
    await ir(pg,"#/licitaciones");await esperarLista(pg,1);
    check(!(await pg.$(".lic-fallo")),"el aviso debe desaparecer tras reintentar");
    await ctx.close();
  }finally{await cargarReglas(REGLAS);}
});
await t("Detalle con una parte negada: lo dice (no Cargando infinito) y Reintentar lo abre",async()=>{
  check(negarPasos!==REGLAS,"no se armaron las reglas de prueba");
  await cargarReglas(negarPasos);
  try{
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
    await entrar(pg,"col@bajacs.com");
    await ir(pg,"#/licitaciones");await esperarLista(pg,1);
    await ir(pg,"#/licitacion/"+LIC);
    const txt=await avisoDe(pg,"el detalle");
    check(/permission-denied · licitaciones\/lic-LA-50-GYR-050GYR003-T-129-2026\/pasos/.test(txt),"aviso: "+txt);
    await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fallo-detalle.png"});
    await cargarReglas(REGLAS);
    await pg.click("[data-lic-reintentar]");
    await esperarDetalle(pg);
    check(!(await pg.$(".lic-fallo")),"el aviso debe desaparecer tras reintentar");
    await ctx.close();
  }finally{await cargarReglas(REGLAS);}
});
await t("Borrar con su botón sí borra; el Administrador la ve en Borradas y la recupera",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"cervantes.gaeel@gmail.com");
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  await pg.evaluate(()=>{window.appConfirm=async()=>true;});
  await pg.evaluate(id=>deleteLicitacion(id),await pg.evaluate(()=>state.licitaciones[0].id));
  let r;for(let i=0;i<20;i++){await pg.waitForTimeout(500);r=await raicesActivas();if(r.n===0)break;}
  check(r.n===0,"el botón Borrar no marcó la licitación como borrada");
  await pg.waitForSelector(".lic-borradas",{timeout:15000});
  const txt=await pg.textContent(".lic-borradas summary");check(/Licitaciones borradas \(1\)/.test(txt),txt);
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/borradas.png"});
  await pg.evaluate(()=>document.querySelector(".lic-borradas").open=true);
  await pg.click("[data-recuperar-licitacion]");
  await esperarLista(pg,1);
  r=await raicesActivas();check(r.n===1,"no se recuperó");
  check(!(await pg.$(".lic-borradas")),"ya no debe haber borradas");
  await ctx.close();
});
await t("Colaborador no ve la sección de borradas",async()=>{
  await sinReglas(f=>setDoc(doc(f,"licitaciones/lic-VIEJA"),{numero:"VIEJA",institucion:"X",eliminado:true,idAnterior:"lic-VIEJA"}));
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  check(!(await pg.$(".lic-borradas")),"el Colaborador no debe ver borradas");
  await ctx.close();
});
await t("Proyecto borrado: el Administrador lo ve en Proyectos borrados y lo recupera",async()=>{
  await sinReglas(f=>setDoc(doc(f,"proyectos/proy-ia"),{id:"proy-ia",idAnterior:"proy-ia",name:"Proyecto de IA",
    desc:"Prueba",orden:0,eliminado:true,actualizadoEn:"2026-12-22T00:58:03.900Z",
    resumen:{etapas:0,pasos:0,completados:0}}));
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/proyectos");
  await entrar(pg,"cervantes.gaeel@gmail.com");
  await ir(pg,"#/proyectos");
  await pg.waitForSelector(".proyectos-borrados",{timeout:15000});
  await pg.evaluate(()=>{window.appConfirm=async()=>true;document.querySelector(".proyectos-borrados").open=true;});
  await pg.evaluate(()=>render());
  check(await pg.evaluate(()=>document.querySelector(".proyectos-borrados").open),"la lista se cerró sola al repintar");
  await pg.click("[data-recuperar-proyecto]");
  let ok2=false;for(let i=0;i<20&&!ok2;i++){await pg.waitForTimeout(500);
    await sinReglas(async f=>{const d=await getDoc(doc(f,"proyectos/proy-ia"));ok2=d.exists()&&d.data().eliminado===false;});}
  check(ok2,"no se recuperó el proyecto");
  await pg.waitForFunction(()=>(state.projects||[]).some(p=>p.name==="Proyecto de IA"),null,{timeout:15000});
  await ctx.close();
});
/* ---------- Fase 2: Hoy, línea de tiempo y calendario ---------- */
async function abrirConFecha(fecha,vp){
  const ctx=await browser.newContext({viewport:vp||{width:1280,height:900},serviceWorkers:"block"});
  await ctx.route(u=>!/^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//.test(String(u)),r=>r.abort());
  if(fecha)await ctx.addInitScript(f=>{try{localStorage.setItem("bcs-fecha-simulada",f);}catch(e){}},fecha);
  return ctx;
}
async function esperarFechas(pg){
  await pg.waitForFunction(()=>document.querySelector(".lic-hoy h3")&&!document.querySelector(".lic-hoy .lic-nota")?.textContent.includes("Cargando"),null,{timeout:15000});
}
await t("Fase 2: con fecha simulada 5/11/2026 la apertura dice 'Vence en 4 días', hoy marcado y etapa 4 en la línea",async()=>{
  const ctx=await abrirConFecha("2026-11-05");const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await esperarFechas(pg);
  const h=await pg.textContent(".lic-hoy h3");check(h==="Hoy es jueves 5 de noviembre de 2026",h);
  check(/Fecha simulada/.test(await pg.textContent(".lic-simulada")),"aviso de fecha simulada");
  const dia=await pg.$$eval(".lic-dia.hoy .lic-dia-num",e=>e.map(x=>x.textContent));
  check(dia.length===1&&/^5/.test(dia[0]),"hoy en el calendario: "+dia);
  const ap=await pg.$$eval(".lic-tag",e=>e.map(x=>x.getAttribute("title")).filter(t=>/^Apertura/.test(t)));
  check(ap.length===1&&/Vence en 4 días/.test(ap[0]),"apertura: "+ap);
  const apClase=await pg.$eval('.lic-tag[data-lic-ir-evento="APERTURA"]',e=>e.className);
  check(/lic-semana/.test(apClase),"ámbar: "+apClase);
  const actual=await pg.$$eval(".lic-tramos .lic-tramo-actual span",e=>e.map(x=>x.textContent));
  check(actual.length===1&&/^4\. /.test(actual[0]),"tramo actual: "+actual);
  const pts=await pg.$$eval(".lic-punto",e=>e.length);check(pts>=9,"puntos: "+pts);
  /* Lo atrasado primero en la tarjeta de Hoy. */
  const prim=await pg.$eval(".lic-hoy-item .lic-chip",e=>e.textContent);check(/Atrasado/.test(prim),"primero: "+prim);
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase2-escritorio.png",fullPage:false});
  /* Tocar un punto muestra su detalle (fecha original tachada y cuántas veces se movió). */
  await pg.click('.lic-punto[data-lic-linea-sel="OSD"]');
  const det=await pg.textContent(".lic-evento-detalle");
  check(/Se movió 5 veces/.test(det)&&/Fecha original/.test(det),"detalle OSD: "+det.slice(0,200));
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase2-detalle-osd.png"});
  /* Tocar un renglón de Hoy abre su etapa. */
  const etapa=await pg.$eval(".lic-hoy-item",e=>e.getAttribute("data-lic-ir"));
  await pg.click(".lic-hoy-item");
  await pg.waitForTimeout(400);
  check(await pg.$eval("#lic-stage-"+etapa,e=>e.open),"no abrió la etapa "+etapa+" "+JSON.stringify(await pg.evaluate(e=>({abiertas:Object.keys(openStageIds).filter(k=>openStageIds[k]),hay:!!document.getElementById("lic-stage-"+e),view:view.name}),etapa)));
  /* El acordeón muestra el vencimiento calculado con su palabra. */
  const fila=await pg.$$eval(".step-state .state-line1",e=>e.map(x=>x.textContent).filter(t=>/vence/.test(t)));
  check(fila.some(t=>/Atrasado|Vence|Faltan/.test(t)),"acordeón: "+fila.slice(0,3));
  await (await pg.$(".lic-cal")).screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase2-calendario.png"});
  /* Calendario en Lista y navegación. */
  await pg.click('[data-lic-cal="lista"]');await pg.waitForSelector(".lic-agenda");
  await pg.click('[data-lic-cal="next"]');
  check(/Diciembre 2026/.test(await pg.textContent("#licCalTitulo")),"mes siguiente");
  await pg.click('[data-lic-cal="hoy"]');
  check(/Noviembre 2026/.test(await pg.textContent("#licCalTitulo")),"volver a hoy");
  check(!pg.__errores.some(e=>/PAGEERROR/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
await t("Fase 2 en celular: línea vertical y calendario en Lista",async()=>{
  const ctx=await abrirConFecha("2026-11-05",{width:390,height:844});const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await esperarFechas(pg);
  check(await pg.$eval(".lic-linea-v",e=>getComputedStyle(e).display!=="none"),"línea vertical visible");
  check(await pg.$eval(".lic-linea-h",e=>getComputedStyle(e).display==="none"),"horizontal oculta");
  check(await pg.$(".lic-agenda"),"calendario en Lista");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase2-celular.png",fullPage:true});
  await ctx.close();
});
await t("Fase 2 sin fecha simulada: 'Hoy' es el día real en Tijuana",async()=>{
  const ctx=await abrirConFecha("");const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await esperarFechas(pg);
  const esperado=await pg.evaluate(()=>LicitacionesFechas.textoHoy(LicitacionesExcel.ahoraEnZona("America/Tijuana")));
  check((await pg.textContent(".lic-hoy h3"))===esperado,"hoy");
  check(!(await pg.$(".lic-simulada")),"sin aviso de simulada");
  check(!(await pg.$(".lic-simular")),"el Colaborador no puede simular fecha");
  await ctx.close();
});
/* ---------- Fase 3: inicio de Licitaciones ---------- */
async function agendaGuardada(){
  let a=null;await sinReglas(async f=>{const d=await getDoc(doc(f,"licitaciones/"+LIC));a=d.data().resumen&&d.data().resumen.agenda;});
  return a;
}
await t("Fase 3: inicio con Esta semana, tarjeta con documentos que faltan, y el Colaborador guarda el resumen al abrir",async()=>{
  await sinReglas(async f=>{const {updateDoc,deleteField}=await import("firebase/firestore");
    await updateDoc(doc(f,"licitaciones/"+LIC),{"resumen.agenda":deleteField()});});
  const ctx=await abrirConFecha("2026-11-05");const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  check((await pg.textContent(".lic-inicio-hoy h3"))==="Hoy es jueves 5 de noviembre de 2026","hoy en inicio");
  check(/Ábrela una vez/.test(await pg.textContent(".lic-tarjeta")),"sin resumen todavía");
  check((await pg.textContent(".lic-tarjeta-num"))==="T-129","número corto");
  /* Abre la licitación: se calcula y se guarda el resumen (como Colaborador). */
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await esperarFechas(pg);
  let ag=null;for(let i=0;i<20&&!ag;i++){await pg.waitForTimeout(500);ag=await agendaGuardada();}
  check(ag&&ag.v===1&&ag.docsTotal===42,"resumen guardado: "+JSON.stringify(ag&&{v:ag.v,docs:ag.docsTotal}));
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  const card=await pg.textContent(".lic-tarjeta");
  check(/Faltan 42 de 42 documentos/.test(card),"documentos: "+card);
  check(/Apertura de proposiciones/.test(card)&&/Vence en 4 días/.test(card),"próxima fecha: "+card);
  const prox=await pg.$$eval(".lic-semana-grupo:not(.lic-grupo-atrasado) .lic-semana-item",e=>e.map(x=>x.textContent));
  const atr=await pg.$$eval(".lic-grupo-atrasado .lic-semana-item",e=>e.map(x=>x.textContent));
  check(prox.length>=1&&prox.length<=5,"próximos (máx. 5): "+prox.length);
  check(atr.length>=1&&atr.length<=3&&atr.every(f=>/Atrasado/.test(f)),"atrasados (máx. 3): "+atr.length);
  check(/\d+ pendientes/.test(await pg.textContent(".lic-resumen-rojo")),"resumen rojo");
  check(await pg.$$eval(".lic-grupo-atrasado .lic-chip-discreto",e=>e.length)===atr.length,"renglones atrasados discretos");
  check(prox.some(f=>/T-129/.test(f)&&/Apertura de proposiciones/.test(f)),"apertura en próximos 7 días");
  check(!prox.concat(atr).some(f=>/Ronda de descuentos/.test(f)),"OSD (7 dic) no es de esta semana");
  check(await pg.$$eval(".lic-semana-item .lic-flecha",e=>e.length)===prox.length+atr.length,"cada renglón con ›");
  check(/Abrir licitación ›/.test(await pg.textContent(".lic-tarjeta")),"tarjeta con Abrir licitación ›");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase3-inicio.png",fullPage:true});
  await pg.setViewportSize({width:390,height:844});await pg.waitForTimeout(300);
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase3-inicio-celular.png",fullPage:true});
  await pg.setViewportSize({width:1280,height:900});
  /* Tocar un renglón de un solo paso abre la licitación en ese paso. */
  const uno=await pg.$('.lic-semana-item[data-lic-inicio-paso]:not([data-lic-inicio-paso=""])');
  check(uno,"hay renglón de un solo paso");
  const pasoId=await uno.getAttribute("data-lic-inicio-paso");
  await uno.click();await esperarDetalle(pg);
  await pg.waitForFunction(id=>openLicStepId===id&&document.querySelector('[data-lic-step="'+id+'"] .step-detail'),pasoId,{timeout:10000});
  /* Pestañas Calendario y Terminadas. */
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  await pg.click('[data-lic-inicio-tab="calendario"]');await pg.waitForSelector(".lic-cal-general");
  const tags=await pg.$$eval(".lic-cal-general .lic-tag",e=>e.map(x=>x.getAttribute("title")));
  check(tags.some(t=>/^T-129 · Apertura de proposiciones · Vence en 4 días/.test(t)),"calendario general: "+tags.slice(0,3));
  await pg.selectOption("#licCalFiltro",{index:1});
  check(await pg.$(".lic-cal-general .lic-dia.hoy"),"hoy marcado");
  await pg.click('[data-lic-inicio-tab="terminadas"]');
  check(/Todavía no hay licitaciones terminadas/.test(await pg.textContent(".licitaciones-empty")),"terminadas vacía");
  await pg.click('[data-lic-inicio-tab="activas"]');
  check(!(await pg.$("#btnLicConfig")),"el Colaborador no ve Configuración");
  check(!pg.__errores.some(e=>/PAGEERROR|permission-denied/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
await t("Fase 3: Configuración del Administrador (día inhábil recorre vencimientos)",async()=>{
  const ctx=await abrirConFecha("2026-11-05");const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"cervantes.gaeel@gmail.com");
  await ir(pg,"#/licitaciones");await esperarLista(pg,1);
  await pg.click("#btnLicConfig");await pg.waitForSelector("#licCfgInhabiles");
  await pg.fill("#licCfgInhabiles","2026-11-05\nmal-fecha");
  await pg.click("#licCfgGuardar");
  check(/no son válidas/.test(await pg.textContent("#licCfgError")),"valida fechas");
  await pg.fill("#licCfgInhabiles","2026-11-05");
  await pg.click("#licCfgGuardar");
  await pg.waitForFunction(()=>document.getElementById("licConfigOverlay").classList.contains("hidden"),null,{timeout:10000});
  let cfg=null;await sinReglas(async f=>{cfg=(await getDoc(doc(f,"configuracion/licitaciones"))).data();});
  check(JSON.stringify(cfg.diasInhabiles)==='["2026-11-05"]'&&cfg.zonaPorDefecto==="America/Tijuana"&&cfg.ivaPorDefecto===0.08&&cfg.fuenteDatos==="nueva","config: "+JSON.stringify(cfg));
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await esperarFechas(pg);
  const f=await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),m=licModeloFechas(it);
    let r="";it.stages.forEach((st,i)=>st.steps.forEach(p=>{if(p.origenRef==="TE-03")r=m.LF.fechaDePaso(p,st,i,m.ctx).fecha;}));return r;});
  check(f==="2026-11-03","con el 5 inhábil, TE-03 vence el 3 de nov: "+f);
  await sinReglas(async fs=>{const {updateDoc}=await import("firebase/firestore");
    await updateDoc(doc(fs,"configuracion/licitaciones"),{diasInhabiles:[]});});
  await ctx.close();
});
/* Corrección encontrada en Fase 4: el segundo guardado de la misma
   sesión en una licitación abierta se caía (intentaba marcar el
   historial, que es inmutable, y las reglas negaban todo el lote). */
await t("Dos cambios seguidos en la misma licitación: se guardan los dos (Colaborador)",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  const ids=[];
  for(let k=0;k<2;k++){
    const id=await pg.evaluate(()=>{const b=document.querySelector("[data-lic-step-complete]");
      const li=b&&b.closest("[data-lic-step]");b.click();return li&&li.getAttribute("data-lic-step");});
    check(id,"no hay paso para marcar");ids.push(id);
    let hecho=false;
    for(let i=0;i<20&&!hecho;i++){await pg.waitForTimeout(500);
      await sinReglas(async f=>{const s=await getDoc(doc(f,"licitaciones/"+LIC+"/pasos/"+id));hecho=s.exists()&&s.data().done===true;});}
    check(hecho,"el cambio "+(k+1)+" ("+id+") no se guardó; errores: "+pg.__errores.slice(-3).join(" | "));
  }
  check(ids[0]!==ids[1],"marcó el mismo paso dos veces");
  check(!pg.__errores.some(e=>/no sincronizó|permission-denied|PAGEERROR/i.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
/* ---------- Fase 4: apartados de Compras MX en la etapa 4 ---------- */
await t("Fase 4: Colaborador ve la etapa 4 como Compras MX, palomea un documento compartido y agrega la liga",async()=>{
  const ctx=await abrirConFecha("2026-11-05");const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  const st4=await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),st=it.stages[3];
    /* render() vuelve a leer qué etapas están abiertas en pantalla. */
    openStageIds[stageKey(it.id,st.id)]=true;const d=document.getElementById("lic-stage-"+st.id);if(d)d.open=true;
    render();return st.id;});
  try{await pg.waitForSelector("details.lic-grupo-cmx",{timeout:10000});}
  catch(e){throw new Error("sin grupos: "+JSON.stringify(await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),st=it.stages[3];
    return {n:st.steps.length,ap:st.steps.filter(p=>p.apartado).length,gr:st.steps.filter(p=>p.grupo).length,
      agr:typeof LicitacionesApartados!=="undefined"&&LicitacionesApartados.etapaAgrupada(st),
      open:!!document.querySelector("#lic-stage-"+st.id+"[open]"),ej:JSON.stringify(st.steps[10]).slice(0,300)};}))+" "+pg.__errores.slice(-5).join(" | "));}
  const grupos=await pg.$$eval("details.lic-grupo-cmx > summary",e=>e.map(x=>x.querySelector(".lic-grupo-nombre").textContent+" | "+x.querySelector(".lic-grupo-cuenta").textContent));
  check(JSON.stringify(grupos)===JSON.stringify(["Legal-administrativo | 0 de 32 listos","Técnico | 0 de 6 listos",
    "Económico | 0 de 1 listo","Extra obligatorio | 0 de 1 listo","Sin apartado en Compras MX: preguntar en la junta | 0 de 2 listos"]),"grupos: "+grupos.join(" / "));
  const res=await pg.textContent(".lic-cmx-resumen");
  check(/0 de 40 apartados listos/.test(res)&&/29 de 29 documentos que nos descalifican si faltan siguen pendientes/.test(res),"resumen: "+res);
  check(await pg.$$eval("details.lic-grupo-cmx[open]",e=>e.length)===0,"los grupos empiezan cerrados");
  await pg.evaluate(()=>document.querySelector(".lic-cmx-head").scrollIntoView({block:"start"}));
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase4-grupos.png"});
  /* Sin apartado: pregunta para la junta. */
  await pg.click('details[data-lic-grupo="sin-apartado-en-compras-mx-preguntar-en-la-junta"] > summary');
  const sin=await pg.$$eval('details[data-lic-grupo^="sin-apartado"] .step-item',e=>e.map(x=>x.textContent));
  check(sin.length===2&&sin.every(x=>/Pregunta para la junta/.test(x)),"sin apartado: "+sin.join(" / "));
  /* Legal-administrativo: LA-13 lleva E-022, que también va en LA-01 y LA-08. */
  await pg.click('details[data-lic-grupo="legal-administrativo"] > summary');
  const la=n=>"lic-LA-50-GYR-050GYR003-T-129-2026-propuesta-x-LA-"+n;
  const fila=await pg.textContent('[data-lic-step="'+la("13")+'"] .step-row');
  check(/LA-13 · 13 /.test(fila)&&/0 de 1 documento/.test(fila)&&/LA13\.pdf/.test(fila)&&/Si falta, nos descalifican/.test(fila),"fila LA-13: "+fila);
  check(/Opcional · se puede dejar vacío/.test(await pg.textContent('[data-lic-step="'+la("09")+'"] .step-row')),"LA-09 opcional");
  await pg.click('[data-lic-step="'+la("13")+'"] [data-lic-step-row]');
  await pg.waitForSelector('[data-lic-step="'+la("13")+'"] .lic-ap-detalle');
  const det=await pg.textContent('[data-lic-step="'+la("13")+'"] .lic-ap-detalle');
  check(/E-022/.test(det)&&/También va en LA-01, LA-08/.test(det)&&/Para quedar listo: falta 1 documento por palomear y falta la liga del PDF/.test(det),"detalle: "+det);
  await pg.click('[data-lic-step="'+la("13")+'"] [data-lic-doc-check="E-022"]');
  async function pasoFS(id){let d=null;await sinReglas(async f=>{d=(await getDoc(doc(f,"licitaciones/"+LIC+"/pasos/"+id))).data();});return d;}
  let ok3=false;
  for(let i=0;i<20&&!ok3;i++){await pg.waitForTimeout(500);
    const ds=await Promise.all(["01","08","13"].map(n=>pasoFS(la(n))));
    ok3=ds.every(d=>d.docsListos&&d.docsListos["E-022"]&&d.docsListos["E-022"].email==="col@bajacs.com"&&!d.done);}
  check(ok3,"E-022 palomeado en LA-01, LA-08 y LA-13 (sin completar: falta la liga)");
  /* Liga: nombre largo → propone LA13.pdf; la liga va también a LA-01 y LA-08 y los tres quedan listos. */
  await pg.click('[data-lic-step="'+la("13")+'"] [data-lic-step-mode="attach"]');
  await pg.waitForSelector('[data-lic-step="'+la("13")+'"] [data-lic-liga-hermano]');
  const herm=await pg.$$eval('[data-lic-step="'+la("13")+'"] .lic-ap-hermanos label',e=>e.map(x=>x.textContent+(x.querySelector("input").checked?" ✓":"")));
  check(herm.length===2&&herm.every(x=>/✓$/.test(x))&&/LA-01/.test(herm.join())&&/LA-08/.test(herm.join()),"hermanos: "+herm.join(" / "));
  await pg.fill('[data-lic-step="'+la("13")+'"] .f-lic-doc-title',"Escrito_de_facultades_final.pdf");
  await pg.fill('[data-lic-step="'+la("13")+'"] .f-lic-doc-url',"https://drive.google.com/file/d/prueba-la13");
  await pg.click('[data-lic-step="'+la("13")+'"] [data-add-lic-doc]');
  check((await pg.inputValue('[data-lic-step="'+la("13")+'"] .f-lic-doc-title'))==="LA13.pdf","propone LA13.pdf");
  await pg.click('[data-lic-step="'+la("13")+'"] [data-add-lic-doc]');
  let listos=false;
  for(let i=0;i<20&&!listos;i++){await pg.waitForTimeout(500);
    const ds=await Promise.all(["01","08","13"].map(n=>pasoFS(la(n))));listos=ds.every(d=>d.done===true);}
  if(!listos)throw new Error("LA-01, LA-08 y LA-13 listos en Firestore: "+JSON.stringify(await pg.evaluate(()=>{
    const it=findLicitacion(view.licitacionId);return it.stages[3].steps.filter(p=>p.apartado&&/LA-(01|08|13)$/.test(p.apartado.clave))
      .map(p=>[p.apartado.clave,p.done,(p.docs||[]).length,JSON.stringify(p.docsListos)]);}))
    +" FS: "+JSON.stringify(await Promise.all(["01","08","13"].map(async n=>{const d=await pasoFS(la(n));return [n,d.done,JSON.stringify(d.docsListos)];})))
    +" "+pg.__errores.slice(-5).join(" | ")); 
  let adj=[];await sinReglas(async f=>{const {collection,getDocs}=await import("firebase/firestore");
    adj=(await getDocs(collection(f,"licitaciones/"+LIC+"/adjuntos"))).docs.map(d=>d.data())
      .filter(d=>d.url==="https://drive.google.com/file/d/prueba-la13"&&!d.eliminado);});
  check(adj.length===3&&adj.every(d=>d.title==="LA13.pdf"&&d.authorEmail==="col@bajacs.com"),"3 ligas: "+JSON.stringify(adj.map(d=>[d.pasoId,d.title])));
  await pg.waitForFunction(()=>/3 de 32 listos/.test(document.querySelector('details[data-lic-grupo="legal-administrativo"] .lic-grupo-cuenta').textContent),null,{timeout:10000});
  check(/3 de 40 apartados listos/.test(await pg.textContent(".lic-cmx-resumen")),"resumen 3 de 40");
  check(/Apartado listo/.test(await pg.textContent('[data-lic-step="'+la("13")+'"] .lic-ap-detalle')),"detalle dice listo");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase4-etapa4.png",fullPage:false});
  /* Quitar la liga de LA-13 la regresa a pendiente (LA-01 y LA-08 siguen listos). */
  await pg.click('[data-lic-step="'+la("13")+'"] [data-delete-lic-doc]');
  await pg.waitForSelector("#appDialogOverlay:not(.hidden) #appDialogConfirm");
  await pg.click("#appDialogOverlay:not(.hidden) #appDialogConfirm");
  let pend=false;
  for(let i=0;i<20&&!pend;i++){await pg.waitForTimeout(500);
    const [a,b,c]=await Promise.all(["01","08","13"].map(n=>pasoFS(la(n))));pend=c.done===false&&a.done&&b.done;}
  check(pend,"LA-13 pendiente, LA-01 y LA-08 siguen listos");
  /* Lista para subir. */
  await pg.click("[data-lic-lista-subir]");await pg.waitForSelector("#licListaOverlay:not(.hidden) .lic-lista-fila");
  const filas=await pg.$$eval("#licListaOverlay .lic-lista-fila",e=>e.map(x=>x.textContent));
  check(filas.length===40,"40 renglones: "+filas.length);
  check(/^✓LA-01LA01\.pdf/.test(filas[0])&&/LA13\.pdf ↗/.test(filas[0]),"LA-01 listo con liga: "+filas[0]);
  check(/Pendiente: falta la liga del PDF/.test(filas.filter(x=>/^LA-13/.test(x))[0]||""),"LA-13 pendiente en la lista");
  check(/2 de 40/.test(await pg.textContent("#licListaOverlay .lic-nota")),"2 de 40 en la lista");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase4-lista.png"});
  await pg.click("#licListaCerrar");
  /* Nada de precios para el Colaborador. */
  const txt=await pg.textContent("main");
  check(!/Precio_unitario|Nuestro_precio|precio unitario ofertado/i.test(txt),"sin precios");
  await pg.setViewportSize({width:390,height:844});await pg.waitForTimeout(300);
  await pg.evaluate(()=>{const d=document.querySelector('details[data-lic-grupo="legal-administrativo"]');if(d)d.scrollIntoView();});
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase4-etapa4-celular.png"});
  check(await pg.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1),"sin scroll horizontal en celular");
  check(!pg.__errores.some(e=>/PAGEERROR|permission-denied/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
/* ---------- Fase 5: partidas, precios con IVA y carga masiva ----------
   Precios INVENTADOS (el repositorio es público). */
const PRECIOS="preciosLicitaciones/"+LIC;
async function abrirEtapa4(pg){
  await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),st=it.stages[3];
    openStageIds[stageKey(it.id,st.id)]=true;const d=document.getElementById("lic-stage-"+st.id);if(d)d.open=true;render();});
}
await t("Fase 5: Supervisor captura precios, guarda y genera el archivo de carga masiva",async()=>{
  const ctx=await ctxNuevo();let pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"sup@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  await abrirEtapa4(pg);
  try{await pg.waitForSelector(".lic-precios-aviso [data-lic-ir-partidas]",{timeout:8000});}
  catch(e){throw new Error("sin aviso: "+JSON.stringify(await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId);
    return {excel:it.excel?Object.keys(it.excel):null,res:it.excel&&it.excel.resumen,st:it.stages[3].id,key:it.stages[3].key,
      tiene:licTienePartidas(it),prop:licEsEtapaPropuesta(it.stages[3])};}))+" "+pg.__errores.slice(-3).join(" | "));}
  check(/Precios y archivo de carga masiva/.test(await pg.textContent(".lic-precios-aviso")),"aviso en etapa 4");
  await pg.click(".lic-precios-aviso [data-lic-ir-partidas]");
  try{await pg.waitForSelector("#licPartidas[open] tr:not([hidden]) [data-lic-precio]",{timeout:15000});}
  catch(e){throw new Error("sin tabla: "+JSON.stringify(await pg.evaluate(()=>{const d=document.getElementById("licPartidas");
    return {hay:!!d,open:d&&d.open,txt:d&&d.textContent.slice(0,300),cache:JSON.stringify(licPartidasCache[view.licitacionId]||null).slice(0,200),
      sub:[licPreciosSub.licId,licPreciosSub.recibido,licPreciosSub.error]};}))+" "+pg.__errores.slice(-3).join(" | "));}
  const vis=await pg.$$eval("#licPartidas [data-lic-fila]:not([hidden])",e=>e.map(x=>x.getAttribute("data-lic-fila")));
  check(vis.join()==="12,13,185,186,189,190","solo participamos: "+vis.join());
  check(/IVA de la oferta/.test(await pg.textContent("#licPartidas"))&&(await pg.inputValue("[data-lic-tasa]"))==="8","tasa 8%");
  check(/sube primero con Guardar, revisa los montos y luego envía/.test(await pg.textContent(".lic-precios-recordatorio")),"recordatorio");
  check(await pg.isDisabled("[data-lic-guardar-precios]"),"Guardar deshabilitado sin cambios");
  await pg.fill('[data-lic-precio="12"]',"1,000.50");
  await pg.fill('[data-lic-precio="13"]',"2500");
  const f12=await pg.textContent('[data-lic-fila="12"] [data-c="total"]');
  check(f12==="$12,966.48","total 12 en vivo: "+f12);
  check((await pg.textContent('[data-lic-tot="subtotal"]'))==="$289,506.00","subtotal en vivo");
  check(/2 cambios sin guardar/.test(await pg.textContent("[data-lic-pendientes]")),"2 cambios");
  await pg.fill('[data-lic-precio="185"]',"abc");
  check(/Escribe solo el número/.test(await pg.textContent('[data-lic-precio-error="185"]')),"error en 185");
  check(await pg.isDisabled("[data-lic-guardar-precios]")===false,"botón activo (el error se avisa al guardar)");
  await pg.click("[data-lic-guardar-precios]");await pg.waitForTimeout(500);
  let d=null;await sinReglas(async f=>{d=(await getDoc(doc(f,PRECIOS))).data();});
  check(!d.partidas["12"],"no guardó con error");
  await pg.fill('[data-lic-precio="185"]',"");
  await pg.click("[data-lic-guardar-precios]");
  let ok=false;
  for(let i=0;i<20&&!ok;i++){await pg.waitForTimeout(400);
    await sinReglas(async f=>{d=(await getDoc(doc(f,PRECIOS))).data();});
    ok=d.partidas["12"]&&d.partidas["12"].precioUnitario===1000.5&&d.partidas["13"].precioUnitario===2500&&!d.partidas["185"];}
  check(ok,"precios en Firestore: "+JSON.stringify(d&&d.partidas));
  check(d.partidas["12"].actualizadoPor==="sup@bajacs.com"&&d.tasaIva===0.08,"autor y tasa");
  await pg.waitForFunction(()=>/Todo guardado/.test(document.querySelector("[data-lic-pendientes]").textContent));
  /* La actividad (que ve todo el equipo) no lleva montos. */
  const acts=await pg.evaluate(()=>(state.activity||[]).map(a=>String(a.text||"")));
  const actP=acts.filter(x=>/Precios guardados/.test(x));
  check(actP.length===1&&/2 partidas/.test(actP[0])&&!/\$|1,000|2500|2,500/.test(actP[0]),"actividad sin montos: "+actP.join(" | "));
  /* Buscar. */
  await pg.fill("[data-lic-partidas-buscar]","radiotransparente");
  check((await pg.$$eval("#licPartidas [data-lic-fila]:not([hidden])",e=>e.map(x=>x.getAttribute("data-lic-fila")))).join()==="13","búsqueda");
  await pg.fill("[data-lic-partidas-buscar]","");
  await pg.click('[data-lic-partidas-filtro="todas"]');
  check((await pg.$$eval("#licPartidas [data-lic-fila]:not([hidden])",e=>e.length))===204,"todas: 204");
  await pg.click('[data-lic-partidas-filtro="participamos"]');
  /* Archivo de carga masiva. */
  const [chooser]=await Promise.all([pg.waitForEvent("filechooser"),pg.click("[data-lic-generar-carga]")]);
  const [descarga]=await Promise.all([pg.waitForEvent("download",{timeout:30000}),
    chooser.setFiles(path.join(REPO,"pruebas","datos","T-129_carga_masiva_descargada.xlsx"))]);
  check(descarga.suggestedFilename()==="Carga_masiva_T-129.xlsx","nombre: "+descarga.suggestedFilename());
  const ruta=path.join(process.env.CAPTURAS||"/tmp","fase5-carga.xlsx");await descarga.saveAs(ruta);
  const {default:ExcelJS}=await import("exceljs");const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(ruta);
  const ws=wb.worksheets[0],fila=n=>{for(let r=8;r<=ws.rowCount;r++)if(ws.getRow(r).getCell(5).value===n)return ws.getRow(r);};
  const vals=n=>[10,11,12,13,14].map(c=>{const x=fila(n).getCell(c).value;return x&&typeof x==="object"&&"result" in x?x.result:x;});
  check(JSON.stringify(vals(12))==="[1000.5,12006,960.48,0,12966.48]","12: "+JSON.stringify(vals(12)));
  check(JSON.stringify(vals(13))==="[2500,277500,22200,0,299700]","13: "+JSON.stringify(vals(13)));
  check(JSON.stringify(vals(185))==="[null,null,null,null,null]","185 vacía");
  await pg.waitForSelector(".lic-carga-reporte");
  const rep=await pg.textContent(".lic-carga-reporte");
  check(/2 partidas llenadas de 204/.test(rep)&&/Total sin IVA \$289,506\.00/.test(rep)&&/Cantidades y claves coinciden/.test(rep),"reporte: "+rep);
  await pg.evaluate(()=>document.getElementById("licPartidas").scrollIntoView({block:"start"}));
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase5-precios.png"});
  /* Recargar: los precios guardados regresan. */
  const errores1=pg.__errores.slice();await pg.close();
  pg=await abrir(ctx,"#/licitacion/"+LIC);   /* recargar = página nueva, misma sesión */
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  await pg.evaluate(()=>{const d=document.getElementById("licPartidas");if(d&&!d.open)d.querySelector("summary").click();});
  await pg.waitForSelector("#licPartidas[open] tr:not([hidden]) [data-lic-precio]",{timeout:15000});
  await pg.waitForFunction(()=>document.querySelector('[data-lic-precio="12"]').value==="1,000.50",null,{timeout:10000});
  check((await pg.inputValue('[data-lic-precio="13"]'))==="2,500.00","13 al recargar");
  await pg.setViewportSize({width:390,height:844});await pg.waitForTimeout(300);
  await pg.evaluate(()=>document.getElementById("licPartidas").scrollIntoView({block:"start"}));
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase5-precios-celular.png"});
  check(await pg.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1),"sin scroll horizontal en celular");
  const errs=errores1.concat(pg.__errores);
  check(!errs.some(e=>/PAGEERROR|permission-denied/.test(e)),errs.join(" | "));
  await ctx.close();
});
await t("Fase 5: Colaborador ve las partidas sin precios y no lee preciosLicitaciones",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"col@bajacs.com");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  await abrirEtapa4(pg);
  await pg.waitForSelector(".lic-precios-aviso [data-lic-ir-partidas]");
  const av=await pg.textContent(".lic-precios-aviso");
  check(/Participamos en 6 partidas/.test(av)&&/solo los ven Supervisor y Administrador/.test(av)&&!/Capturar precios/.test(av),"aviso: "+av);
  await pg.click(".lic-precios-aviso [data-lic-ir-partidas]");
  await pg.waitForSelector("#licPartidas[open] tr:not([hidden])[data-lic-fila]",{timeout:15000});
  const txt=await pg.textContent("#licPartidas");
  check(!/\$|Precio unitario|IVA de la oferta|Generar archivo|Guardar precios/.test(txt),"sin precios ni botones");
  check((await pg.$$("[data-lic-precio]")).length===0,"sin campos de precio");
  check(/CUCoP/.test(txt)&&/Los precios solo los ven Supervisor y Administrador/.test(txt),"columnas y nota");
  check(!pg.__errores.some(e=>/permission-denied|PAGEERROR/.test(e)),"sin lecturas negadas: "+pg.__errores.join(" | "));
  await ctx.close();
});
/* Corrección v61: en producción "Partidas" se quedaba en "Cargando
   partidas…" al abrirla tocando su título (el foco quedaba en el título
   y la sección nunca se volvía a pintar). */
for(const [quien,email] of [["Administrador","cervantes.gaeel@gmail.com"],["Colaborador","col@bajacs.com"]]){
  await t("Fase 5: "+quien+" abre Partidas tocando su título y la tabla carga",async()=>{
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
    await entrar(pg,email);
    await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
    await pg.waitForSelector("#licPartidas > summary");
    await pg.click("#licPartidas > summary");   /* clic real: el foco queda en el título */
    check(await pg.evaluate(()=>document.activeElement&&document.activeElement.closest("#licPartidas")!==null),"foco dentro de la sección");
    try{await pg.waitForSelector("#licPartidas[open] tr:not([hidden])[data-lic-fila]",{timeout:10000});}
    catch(e){throw new Error("se quedó: "+(await pg.textContent("#licPartidas")).slice(0,120));}
    const filas=await pg.$$eval("#licPartidas tr:not([hidden])[data-lic-fila]",e=>e.length);
    check(filas===6,"6 partidas en que participamos: "+filas);
    check(!/Cargando partidas/.test(await pg.textContent("#licPartidas")),"sin 'Cargando'");
    if(quien==="Administrador"){
      check((await pg.inputValue("[data-lic-tasa]"))==="8","IVA 8%");
      await pg.waitForFunction(()=>!/Cargando precios/.test(document.getElementById("licPartidas").textContent),null,{timeout:10000});
    }else check((await pg.$$("[data-lic-precio]")).length===0,"sin precios");
    /* Buscar no pierde el foco aunque llegue una actualización. */
    await pg.fill("[data-lic-partidas-buscar]","185");
    await pg.evaluate(()=>licPreciosRefrescar());
    check(await pg.evaluate(()=>document.activeElement&&document.activeElement.matches("[data-lic-partidas-buscar]")),"foco en buscar");
    check(!pg.__errores.some(e=>/PAGEERROR|permission-denied/.test(e)),pg.__errores.join(" | "));
    await ctx.close();
  });
}
/* ---------- Fase 6a: actualizar con un Excel nuevo ("Qué cambia") ---------- */
await t("Fase 6a: Supervisor actualiza la T-129 con un Excel nuevo; lo del equipo no se toca",async()=>{
  const P=id=>"licitaciones/"+LIC+"/pasos/"+LIC+"-"+id;
  /* Trabajo del equipo antes de actualizar (precio INVENTADO). */
  await sinReglas(async f=>{
    await setDoc(doc(f,P("fallo-x-E-043")),{done:true,doneBy:"Colaboradora",doneByEmail:"col@bajacs.com",doneAt:"2026-12-20",owner:"Gael"},{merge:true});
    await setDoc(doc(f,P("fallo-x-E-042")),{value:"Firmamos en la oficina"},{merge:true});
    await setDoc(doc(f,"preciosLicitaciones/"+LIC),{partidas:{"12":{precioUnitario:1000.5,origen:"portal"}},tasaIva:0.08,tasaIvaOrigen:"portal"},{merge:true});
  });
  let raizAntes=null;await sinReglas(async f=>{raizAntes=(await getDoc(doc(f,"licitaciones/"+LIC))).data();});
  /* Excel "después de la junta": OSD se mueve, E-099 nuevo, E-043 ya no viene, E-042 cambia de nombre, contrato nuevo. */
  const {default:ExcelJS}=await import("exceljs");const V=require("./excel-variantes.js");
  const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(REPO,"pruebas","datos","T-129_plantilla_1.3.xlsx"));
  V.despuesDeJunta(wb);
  const ruta=path.join(process.env.CAPTURAS||"/tmp","T-129_despues_junta.xlsx");await wb.xlsx.writeFile(ruta);
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitaciones");
  await entrar(pg,"sup@bajacs.com");
  await ir(pg,"#/licitaciones");await pg.waitForSelector("#btnCargaExcel");
  await pg.click("#btnCargaExcel");await pg.setInputFiles("#cargaExcelFile",ruta);
  await pg.waitForSelector(".carga-excel-actualiza",{timeout:30000});
  const body=await pg.textContent("#cargaExcelBody");
  check(/Lo que hizo el equipo no se toca/.test(body),"aviso de que no se toca");
  check(/Fechas que se movieron \(1\)/.test(body)&&/14 de diciembre|14 dic/.test(body),"OSD movida: "+body.slice(0,400));
  check(/E-099 · Póliza de responsabilidad civil/.test(body),"documento nuevo");
  check(/ya no aparecen.*E-043 · Fianza de cumplimiento 10%/s.test(body),"E-043 en gris");
  check(/E-042: “Firma del contrato” → “Firma del contrato en la oficina de la dependencia”/.test(body),"renombrado");
  check(/EMPRESA DE PRUEBA SA DE CV · PRUEBA-001/.test(body),"contrato nuevo");
  check(/1 paso nuevo/.test(body)&&/1 paso queda en gris/.test(body),"conteo de pasos: "+(body.match(/En los pasos:[^.]*\./)||[""])[0]);
  check((await pg.textContent("#cargaExcelSave"))==="Guardar cambios","botón Guardar cambios");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6a-que-cambia.png"});
  await pg.click("#cargaExcelSave");
  await pg.waitForFunction(()=>view&&view.name==="licitacion",null,{timeout:30000});
  let raiz=null,p43=null,p42=null,p99=null,pr=null;
  for(let i=0;i<20;i++){await pg.waitForTimeout(400);
    await sinReglas(async f=>{raiz=(await getDoc(doc(f,"licitaciones/"+LIC))).data();
      p43=(await getDoc(doc(f,P("fallo-x-E-043")))).data();p42=(await getDoc(doc(f,P("fallo-x-E-042")))).data();
      const s99=await getDoc(doc(f,P("fallo-x-E-099")));p99=s99.exists()?s99.data():null;
      pr=(await getDoc(doc(f,"preciosLicitaciones/"+LIC))).data();});
    if(p99)break;}
  check(p99&&p99.title==="Póliza de responsabilidad civil"&&p99.done===false,"E-099 creado");
  const esc=await pg.evaluate(()=>window.__bcsUltimaActualizacion);
  check(esc&&esc.tipos.paso===3&&esc.escrituras<40,"solo lo que cambió: "+JSON.stringify(esc));
  check(p43.yaNoAparece===true&&p43.done===true&&p43.owner==="Gael"&&p43.doneByEmail==="col@bajacs.com","E-043 en gris con su palomita: "+JSON.stringify({y:p43.yaNoAparece,d:p43.done,o:p43.owner}));
  check(p42.title==="Firma del contrato en la oficina de la dependencia"&&p42.value==="Firmamos en la oficina","E-042: título del Excel, información del equipo");
  check(raiz.excel.importacionId!==raizAntes.excel.importacionId,"importación nueva");
  check(raiz.excel.historialFechas&&raiz.excel.historialFechas.OSD&&raiz.excel.historialFechas.OSD.length===1
    &&raiz.excel.historialFechas.OSD[0].despues==="2026-12-14T12:00","historial de OSD: "+JSON.stringify(raiz.excel.historialFechas));
  check(pr.partidas["12"].precioUnitario===1000.5&&pr.partidas["12"].origen==="portal"&&pr.tasaIvaOrigen==="portal","precio del portal intacto");
  let imp=null,hist=null,fechas=null;await sinReglas(async f=>{
    imp=(await getDoc(doc(f,"licitaciones/"+LIC+"/importaciones/"+raiz.excel.importacionId))).data();
    hist=(await getDoc(doc(f,"licitaciones/"+LIC+"/historial/"+raiz.excel.importacionId))).data();
    fechas=(await getDoc(doc(f,"licitaciones/"+LIC+"/datosExcel/fechas-01"))).data();});
  check(imp&&imp.tipo==="actualización"&&imp.cambios.contratosNuevos===1&&imp.cargadoPor==="sup@bajacs.com","importación registrada");
  check(hist&&/Se actualizó con el Excel de la IA/.test(hist.texto)&&/1 fecha cambió/.test(hist.texto),"historial: "+(hist&&hist.texto));
  check(fechas.importacionId===raiz.excel.importacionId,"datos del Excel nuevos");
  /* En la página: E-043 en gris. */
  await esperarDetalle(pg);
  await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),st=it.stages[5];
    openStageIds[stageKey(it.id,st.id)]=true;const d=document.getElementById("lic-stage-"+st.id);if(d)d.open=true;render();});
  await pg.waitForSelector('[data-lic-step="'+LIC+'-fallo-x-E-043"].lic-paso-ya-no',{timeout:15000});
  check(/Ya no aparece en el último Excel/.test(await pg.textContent('[data-lic-step="'+LIC+'-fallo-x-E-043"]')),"chip en gris");
  await pg.evaluate(()=>document.querySelector('[data-lic-step$="-fallo-x-E-043"]').scrollIntoView({block:"center"}));
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6a-gris.png"});
  /* El mismo Excel otra vez: no trae cambios. */
  await ir(pg,"#/licitaciones");await pg.waitForSelector("#btnCargaExcel");
  await pg.click("#btnCargaExcel");await pg.setInputFiles("#cargaExcelFile",ruta);
  await pg.waitForSelector(".carga-excel-actualiza",{timeout:30000});
  check(/Este Excel no trae cambios/.test(await pg.textContent("#cargaExcelBody")),"sin cambios la segunda vez");
  await pg.click("#cargaExcelCancel");
  check(!pg.__errores.some(e=>/PAGEERROR|permission-denied/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
await t("Fase 6a: Colaborador no ve 'Actualizar con un Excel nuevo' y ve el paso en gris",async()=>{
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"col@bajacs.com");await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  check(!(await pg.$('[data-lic-action="excel-nuevo"]')),"sin opción de actualizar");
  const gris=await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId);let x=null;
    it.stages.forEach(s=>s.steps.forEach(p=>{if(/-fallo-x-E-043$/.test(p.id))x=p;}));return x&&x.yaNoAparece;});
  check(gris===true,"E-043 marcado para el Colaborador");
  check(!pg.__errores.some(e=>/PAGEERROR|permission-denied/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
await t("Fase 6a: actualizar desde la página abierta; nada se revierte al seguir trabajando",async()=>{
  const P=id=>"licitaciones/"+LIC+"/pasos/"+LIC+"-"+id,B="licitaciones/"+LIC;
  /* Comentario de otra persona con orden 5, y el equipo borró E-042. */
  await sinReglas(async f=>{
    await setDoc(doc(f,B+"/comentarios/cm-6a"),{id:"cm-6a",idAnterior:"cm-6a",licitacionId:LIC,etapaId:LIC+"-fallo",
      pasoId:LIC+"-fallo-x-E-043",text:"Ojo con la fianza",author:"Colaboradora",authorEmail:"col@bajacs.com",at:"2026-12-20",orden:5,eliminado:false});
    await setDoc(doc(f,P("fallo-x-E-042")),{eliminado:true},{merge:true});
  });
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"sup@bajacs.com");await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  const abrirAct=()=>pg.evaluate(()=>document.querySelector('[data-lic-action="excel-nuevo"]').click());
  /* Excel de OTRA licitación: lo dice y no sigue. */
  await abrirAct();await pg.setInputFiles("#cargaExcelFile",path.join(REPO,"pruebas","datos","T-130_plantilla_1.3.xlsx"));
  await pg.waitForSelector(".carga-excel-error",{timeout:30000});
  check(/es de otra licitación/.test(await pg.textContent("#cargaExcelBody")),"avisa que es de otra licitación");
  /* El de la T-129: E-043 regresa, E-099 ya no viene, OSD vuelve al 7 de diciembre. */
  await pg.setInputFiles("#cargaExcelFile",path.join(REPO,"pruebas","datos","T-129_plantilla_1.3.xlsx"));
  await pg.waitForSelector(".carga-excel-actualiza",{timeout:30000});
  await pg.setViewportSize({width:390,height:844});await pg.waitForTimeout(200);
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6a-celular.png"});
  check(await pg.evaluate(()=>{const d=document.querySelector(".carga-excel-dialog");return d.scrollWidth<=d.clientWidth+1;}),"sin scroll horizontal en celular");
  await pg.setViewportSize({width:1280,height:900});
  check(/que el equipo borró sigue borrado/.test(await pg.textContent("#cargaExcelBody")),"dice que lo borrado sigue borrado");
  /* Mientras se revisa, otra persona palomea E-044. */
  await sinReglas(async f=>{await setDoc(doc(f,P("fallo-x-E-044")),{done:true,doneBy:"Colaboradora",doneByEmail:"col@bajacs.com"},{merge:true});});
  await pg.click("#cargaExcelSave");
  await pg.waitForFunction(()=>!cargaExcelState,null,{timeout:30000});
  await pg.waitForFunction(L=>{const it=findLicitacion(L);let a=null,b=null;it.stages.forEach(s=>s.steps.forEach(p=>{
    if(/x-E-043$/.test(p.id))a=p;if(/x-E-099$/.test(p.id))b=p;}));return a&&!a.yaNoAparece&&b&&b.yaNoAparece;},LIC,{timeout:15000});
  /* Sigue trabajando: palomea un paso de la misma página. */
  const id=await pg.evaluate(()=>{const it=findLicitacion(view.licitacionId),st=it.stages.find((x,i)=>i!==3&&x.steps.some(p=>!p.done&&!p.yaNoAparece));
    openStageIds[stageKey(it.id,st.id)]=true;const d=document.getElementById("lic-stage-"+st.id);if(d)d.open=true;render();
    const li=Array.from(document.querySelectorAll('#lic-stage-'+CSS.escape(st.id)+' [data-lic-step]')).find(x=>x.querySelector("[data-lic-step-complete]"));
    li.querySelector("[data-lic-step-complete]").click();return li.getAttribute("data-lic-step");});
  let g=null;
  for(let i=0;i<20;i++){await pg.waitForTimeout(500);
    await sinReglas(async f=>{const leer=async x=>(await getDoc(doc(f,x))).data();
      g={r:await leer(B),n:await leer(B+"/pasos/"+id),e42:await leer(P("fallo-x-E-042")),e43:await leer(P("fallo-x-E-043")),
        e44:await leer(P("fallo-x-E-044")),e99:await leer(P("fallo-x-E-099")),cm:await leer(B+"/comentarios/cm-6a"),fe:await leer(B+"/datosExcel/fechas-01")};});
    if(g.n.done)break;}
  check(g.n.done===true,"la palomita posterior se guardó");
  await pg.waitForTimeout(2500); /* deja pasar guardados diferidos */
  await sinReglas(async f=>{g.r=(await getDoc(doc(f,B))).data();g.e43=(await getDoc(doc(f,P("fallo-x-E-043")))).data();});
  check(g.r.excel.importacionId===g.fe.importacionId&&g.r.excel.historialFechas.OSD.length===2,"la raíz no volvió al Excel anterior");
  check(!g.e43.yaNoAparece&&g.e43.done===true,"E-043 regresa con su palomita");
  check(g.e99.yaNoAparece===true,"E-099 en gris");check(g.e42.eliminado===true,"E-042 sigue borrado");
  check(g.e44.done===true,"lo palomeado mientras se revisaba se respeta");
  check(g.cm.text==="Ojo con la fianza"&&g.cm.authorEmail==="col@bajacs.com","comentario intacto");
  check(!pg.__errores.some(e=>/PAGEERROR|permission-denied|no sincronizó/.test(e)),pg.__errores.join(" | "));
  await ctx.close();
});
/* ---------- v62: borrar un paso no bloquea al Colaborador (hallazgo de Tecno) ---------- */
async function escenarioBorrado(tipo){
  /* Raíz con 1 etapa, 4 pasos y comentarios de otra persona; el paso 2 y un
     comentario están borrados (así los deja el Supervisor). */
  const id=tipo+"-prueba-borrado",B=(tipo==="lic"?"licitaciones/":"proyectos/")+id,k=tipo==="lic"?"licitacionId":"proyectoId";
  await sinReglas(async f=>{
    const raiz=tipo==="lic"?{id,idAnterior:id,institucion:"Prueba",numero:"PB-1",objeto:"x",juntaAt:"",aperturaAt:"",estado:"Participar",
        responsable:"",enlace:"",notas:"",createdAt:"2026-12-01",updatedAt:"2026-12-01",estructuraLicitacionVersion:1}
      :{id,idAnterior:id,name:"Proyecto con borrado",desc:"",createdAt:"2026-12-01",updatedAt:"2026-12-01"};
    await setDoc(doc(f,B),Object.assign(raiz,{currentStageId:id+"-e1",orden:7,eliminado:false,resumen:{etapas:1,pasos:3,completados:0,fechasPendientes:[],etapaActual:"Etapa uno"}}));
    await setDoc(doc(f,B+"/etapas/"+id+"-e1"),{id:id+"-e1",idAnterior:id+"-e1",[k]:id,name:"Etapa uno",orden:3,eliminado:false});
    for(let n=1;n<=4;n++)await setDoc(doc(f,B+"/pasos/"+id+"-p"+n),{id:id+"-p"+n,idAnterior:id+"-p"+n,[k]:id,etapaId:id+"-e1",
      title:"Paso "+n,field:"",type:"text",value:"",owner:"",dueDate:"",done:false,doneBy:"",doneByEmail:"",doneAt:"",table:null,orden:n-1,eliminado:n===2});
    for(let n=1;n<=3;n++)await setDoc(doc(f,B+"/comentarios/"+id+"-c"+n),{id:id+"-c"+n,idAnterior:id+"-c"+n,[k]:id,etapaId:id+"-e1",pasoId:id+"-p1",
      text:"Comentario "+n,author:"Sup",authorEmail:"sup@bajacs.com",at:"2026-12-02",orden:n-1,eliminado:n===1});
  });
  return {id,B};
}
for(const tipo of ["lic","proy"]){
  await t("Paso borrado por el Supervisor: el Colaborador sigue palomeando ("+(tipo==="lic"?"Licitaciones":"Proyectos")+")",async()=>{
    const {id,B}=await escenarioBorrado(tipo);
    const ruta=tipo==="lic"?"#/licitacion/"+id:"#/proyecto/"+id;
    const ctx=await ctxNuevo();const pg=await abrir(ctx,ruta);
    await entrar(pg,"col@bajacs.com");
    await pg.waitForFunction(()=>firstSnapshotDone,null,{timeout:20000});
    await pg.waitForFunction(([tipo,id])=>((tipo==="lic"?state.licitaciones:state.projects)||[]).some(y=>y.id===id),[tipo,id],{timeout:20000});
    await pg.waitForTimeout(800);   /* al entrar siempre abre Inicio; luego se navega */
    await ir(pg,"#/");await ir(pg,ruta);
    await pg.waitForFunction(tipo=>view.name===(tipo==="lic"?"licitacion":"project"),tipo,{timeout:10000});
    const pasos=()=>pg.evaluate(([tipo,id])=>{const l=tipo==="lic"?state.licitaciones:state.projects,x=(l||[]).find(y=>y.id===id);
      return x&&x.stages&&x.stages[0]?x.stages[0].steps.map(p=>p.id.slice(-2)+(p.done?"✓":"")+":"+(p.comments||[]).length).join():"";},[tipo,id]);
    for(let i=0;i<30&&!(await pasos());i++)await pg.waitForTimeout(400);
    check((await pasos())==="p1:2,p3:0,p4:0","pasos a la vista: "+await pasos());
    for(const n of ["3","4"]){   /* dos seguidas */
      await pg.evaluate(([tipo,id,n])=>{const l=tipo==="lic"?state.licitaciones:state.projects,x=l.find(y=>y.id===id);
        const p=x.stages[0].steps.find(z=>z.id===id+"-p"+n);p.done=true;p.doneBy="Col";p.doneByEmail="col@bajacs.com";p.doneAt="2026-12-23";
        if(n==="4")p.comments.push({id:id+"-mio",text:"Listo",author:"Col",authorEmail:"col@bajacs.com",at:"2026-12-23"});
        persist();render();},[tipo,id,n]);
      let ok=false;for(let i=0;i<16&&!ok;i++){await pg.waitForTimeout(500);
        await sinReglas(async f=>{ok=(await getDoc(doc(f,B+"/pasos/"+id+"-p"+n))).data().done===true;});}
      check(ok,"palomita "+n+" no se guardó: "+pg.__errores.slice(-2).join(" | ").slice(0,300));
    }
    let r={};await sinReglas(async f=>{const g=async x=>{const s=await getDoc(doc(f,B+x));return s.exists()?s.data():null;};
      r={p2:await g("/pasos/"+id+"-p2"),p3:await g("/pasos/"+id+"-p3"),c2:await g("/comentarios/"+id+"-c2"),mio:await g("/comentarios/"+id+"-mio"),raiz:await g("")};});
    check(r.p2.eliminado===true,"el borrado sigue borrado");check(r.p3.orden===2&&r.c2.orden===1,"no renumera lo ajeno");
    check(r.mio&&r.mio.text==="Listo","su comentario se guardó");check(r.raiz.orden===7&&r.raiz.resumen.completados===2,"raíz: solo resumen "+JSON.stringify([r.raiz.orden,r.raiz.resumen]));
    check(!pg.__errores.some(e=>/PAGEERROR|permission|no sincronizó/i.test(e)),pg.__errores.slice(-2).join(" | ").slice(0,300));
    await ctx.close();
  });
}
await t("Apartado con varios documentos: quitar una palomita se guarda (Colaborador)",async()=>{
  const pid=LIC+"-propuesta-x-TE-03",ref="licitaciones/"+LIC+"/pasos/"+pid;let ids=[];
  await sinReglas(async f=>{const d=(await getDoc(doc(f,ref))).data();ids=d.apartado.documentos.map(x=>x.id);});
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/licitacion/"+LIC);
  await entrar(pg,"col@bajacs.com");await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  const marca=(id,v)=>pg.evaluate(([L,id,v])=>licMarcarDocumento(findLicitacion(L),id,v),[LIC,id,v]);
  const espera=async(fn)=>{let d=null;for(let i=0;i<16;i++){await pg.waitForTimeout(500);
    await sinReglas(async f=>{d=(await getDoc(doc(f,ref))).data().docsListos||{};});if(fn(d))return true;}return false;};
  await marca(ids[0],true);await marca(ids[1],true);
  check(await espera(d=>d[ids[0]]&&d[ids[1]]),"dos palomeados: "+pg.__errores.slice(-1));
  await marca(ids[0],false);
  check(await espera(d=>!d[ids[0]]&&d[ids[1]]),"quitar una de dos no se guardó");
  await ctx.close();
});
for(const tipo of ["lic","proy"]){
  await t("Dos personas en el mismo segundo: no se pierde lo de nadie ("+(tipo==="lic"?"Licitaciones":"Proyectos")+")",async()=>{
    const {id,B}=await escenarioBorrado(tipo);
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");
    await entrar(pg,"col@bajacs.com");
    await pg.waitForFunction(([tipo,id])=>((tipo==="lic"?state.licitaciones:state.projects)||[]).some(y=>y.id===id),[tipo,id],{timeout:20000});
    await pg.waitForTimeout(800);await ir(pg,(tipo==="lic"?"#/licitacion/":"#/proyecto/")+id);
    await pg.waitForFunction(([tipo,id])=>{const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id);
      return x&&x.stages&&x.stages[0]&&x.stages[0].steps.length===3;},[tipo,id],{timeout:15000});
    const mio=(n,campos)=>pg.evaluate(([tipo,id,n,campos])=>{const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id);
      Object.assign(x.stages[0].steps.find(z=>z.id===id+"-p"+n),campos);persist();render();},[tipo,id,n,campos]);
    const otra=(n,campos)=>sinReglas(f=>setDoc(doc(f,B+"/pasos/"+id+"-p"+n),campos,{merge:true}));
    const lee=async n=>{let d;await sinReglas(async f=>{d=(await getDoc(doc(f,B+"/pasos/"+id+"-p"+n))).data();});return d;};
    const hasta=async fn=>{for(let i=0;i<30;i++){if(await fn())return;await pg.waitForTimeout(400);}};
    /* 1) pasos distintos  2) el mismo paso, campos distintos */
    await mio(3,{done:true,doneBy:"Col"});await pg.waitForTimeout(200);await otra(4,{value:"De otra persona"});
    await hasta(async()=>(await lee(3)).done===true&&(await lee(4)).value==="De otra persona");
    check((await lee(3)).done===true,"mi palomita se perdió");check((await lee(4)).value==="De otra persona","se pisó lo de la otra persona");
    await mio(4,{owner:"Gael"});await pg.waitForTimeout(200);await otra(4,{value:"Segundo cambio",done:true});
    await hasta(async()=>(await lee(4)).owner==="Gael");await pg.waitForTimeout(2500);const p4=await lee(4);
    check(p4.owner==="Gael"&&p4.value==="Segundo cambio"&&p4.done===true,"mismo paso: "+JSON.stringify([p4.owner,p4.value,p4.done]));
    /* 3) desmarcar lo ajeno cuando ya no hay nada mío pendiente: manda lo que llega */
    await otra(3,{done:false});await pg.waitForTimeout(4000);
    check((await lee(3)).done===false,"no se revierte un cambio ajeno posterior");
    /* 4) llega un cambio mientras escribo en un formulario */
    await pg.evaluate(()=>{window.__ed=isEditingDraft;isEditingDraft=()=>true;});
    await otra(4,{value:"Mientras escribías"});await pg.waitForTimeout(800);
    await pg.evaluate(()=>{isEditingDraft=window.__ed;});
    await mio(1,{value:"Mi texto"});await hasta(async()=>(await lee(1)).value==="Mi texto");await pg.waitForTimeout(2500);
    check((await lee(1)).value==="Mi texto"&&(await lee(4)).value==="Mientras escribías","cambio durante la edición: "+JSON.stringify([(await lee(1)).value,(await lee(4)).value]));
    check(!pg.__errores.some(e=>/PAGEERROR|permission|no sincronizó/i.test(e)),pg.__errores.slice(-2).join(" | ").slice(0,300));
    await ctx.close();
  });
}
/* Hallazgo de Tecno: DOS navegadores reales guardando en el mismo instante. */
for(const tipo of ["lic","proy"]){
  await t("Dos cuentas reales en el mismo instante y el mismo paso ("+(tipo==="lic"?"Licitaciones":"Proyectos")+")",async()=>{
    const {id,B}=await escenarioBorrado(tipo);
    const abre=async email=>{const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,email);
      await pg.waitForFunction(([tipo,id])=>((tipo==="lic"?state.licitaciones:state.projects)||[]).some(y=>y.id===id),[tipo,id],{timeout:20000});
      await pg.waitForTimeout(800);await ir(pg,(tipo==="lic"?"#/licitacion/":"#/proyecto/")+id);
      await pg.waitForFunction(([tipo,id])=>{const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id);
        return x&&x.stages&&x.stages[0]&&x.stages[0].steps.length===3;},[tipo,id],{timeout:15000});return pg;};
    const [sup,col]=await Promise.all([abre("sup@bajacs.com"),abre("col@bajacs.com")]);
    const lee=async x=>{let d=null;await sinReglas(async f=>{const s=await getDoc(doc(f,B+x));d=s.exists()?s.data():null;});return d;};
    const fallas=[];
    for(let v=1;v<=6;v++){
      const n=[1,3,4][v%3],ini=Date.now()+700;
      /* Los dos cambian la pantalla y guardan exactamente a la misma hora. */
      const hace=(pg,quien)=>pg.evaluate(async([tipo,id,n,v,quien,ini])=>{
        await new Promise(r=>setTimeout(r,ini-Date.now()));
        const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id),p=x.stages[0].steps.find(z=>z.id===id+"-p"+n);
        if(quien==="col"){p.done=v%2===1||!p.done;p.doneBy="Col "+v;p.value="Valor "+v;window.__done=p.done;}
        else{p.title="Título "+v;p.owner="Dueño "+v;if(tipo==="lic")x.notas="Nota "+v;else x.desc="Nota "+v;}
        p.comments.push({id:id+"-"+quien+v,text:quien+" "+v,author:quien,authorEmail:quien+"@bajacs.com",at:"2026-12-23"});
        persist();render();
        /* En vueltas pares, también el envío sale en el mismo instante. */
        if(v%2===0)await (tipo==="lic"?syncLicitacionesNueva():syncPortalNueva());
        return p.done;},[tipo,id,n,v,quien,ini]);
      const [,hecho]=await Promise.all([hace(sup,"sup"),hace(col,"col")]);
      let r=null,mal=[];
      for(let i=0;i<14;i++){await sup.waitForTimeout(500);
        const [p,cs,cc,raiz]=await Promise.all([lee("/pasos/"+id+"-p"+n),lee("/comentarios/"+id+"-sup"+v),lee("/comentarios/"+id+"-col"+v),lee("")]);
        mal=[];if(p.done!==hecho||p.value!=="Valor "+v)mal.push("palomita/valor del Colaborador");
        if(p.title!=="Título "+v||p.owner!=="Dueño "+v)mal.push("título/responsable del Supervisor");
        if(!cs||cs.eliminado)mal.push("comentario Supervisor");if(!cc||cc.eliminado)mal.push("comentario Colaborador");
        if((tipo==="lic"?raiz.notas:raiz.desc)!=="Nota "+v)mal.push("raíz");
        const ps=await Promise.all([1,3,4].map(k=>lee("/pasos/"+id+"-p"+k)));
        if(raiz.resumen.completados!==ps.filter(q=>q.done).length)mal.push("avance "+raiz.resumen.completados);
        if(!mal.length)break;}
      if(mal.length)fallas.push("vuelta "+v+": "+mal.join(", "));
      /* Las dos pantallas terminan iguales. */
      const ver=pg=>pg.evaluate(([tipo,id,n])=>{const p=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id).stages[0].steps.find(z=>z.id===id+"-p"+n);
        return JSON.stringify([p.done,p.value,p.title,p.owner,p.comments.map(c=>c.id).sort()]);},[tipo,id,n]);
      const [a,b]=[await ver(sup),await ver(col)];if(a!==b)fallas.push("vuelta "+v+": pantallas distintas "+a+" / "+b);
    }
    const err=[...sup.__errores,...col.__errores].filter(e=>/PAGEERROR|permission|no sincronizó/i.test(e));
    if(err.length)fallas.push(err.length+" errores: "+err[0].slice(0,160));
    check(!fallas.length,"\n      "+fallas.join("\n      "));
    await sup.context().close();await col.context().close();
  });
}
await t("Actualizar con Excel y palomear en el mismo instante: se guardan los dos",async()=>{
  const P="licitaciones/"+LIC+"/pasos/"+LIC+"-",{default:ExcelJS}=await import("exceljs");const V=require("./excel-variantes.js");
  const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(REPO,"pruebas","datos","T-129_plantilla_1.3.xlsx"));
  const e=wb.getWorksheet("Entregables");
  for(const [id,d] of [["E-044","Uno renombrado"],["E-045","Dos renombrado"]])V.poner(e,V.buscarFila(e,"ID",id),{Documento:d});
  const ruta=path.join(process.env.CAPTURAS||"/tmp","T-129_simultaneo.xlsx");await wb.xlsx.writeFile(ruta);
  await sinReglas(async f=>{for(const id of ["E-044","E-045"])await setDoc(doc(f,P+"fallo-x-"+id),{done:false,doneBy:"",owner:""},{merge:true});});
  const abre=async email=>{const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,email);await pg.waitForTimeout(800);
    await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);return pg;};
  const [sup,col]=await Promise.all([abre("sup@bajacs.com"),abre("col@bajacs.com")]);
  await sup.evaluate(()=>document.querySelector('[data-lic-action="excel-nuevo"]').click());
  await sup.setInputFiles("#cargaExcelFile",ruta);await sup.waitForSelector(".carga-excel-actualiza",{timeout:30000});
  /* La palomita entra después de la relectura y antes del guardado: el peor momento. */
  await sup.evaluate(()=>{const o=LicitacionesFase0.cargarExcelEnLotes;LicitacionesFase0.cargarExcelEnLotes=async function(){
    window.__espera=true;await new Promise(r=>{window.__sigue=r;});return o.apply(this,arguments);};});
  await sup.click("#cargaExcelSave");await sup.waitForFunction(()=>window.__espera,null,{timeout:20000});
  await col.evaluate(async L=>{const l=findLicStepInState(L+"-fallo-x-E-044");l.step.done=true;l.step.doneBy="Col";l.step.owner="Gael";persist();render();await syncLicitacionesNueva();},LIC);
  await sup.evaluate(()=>window.__sigue());await sup.waitForFunction(()=>!cargaExcelState,null,{timeout:20000});
  let a,b;for(let i=0;i<20;i++){await sup.waitForTimeout(400);await sinReglas(async f=>{a=(await getDoc(doc(f,P+"fallo-x-E-044"))).data();b=(await getDoc(doc(f,P+"fallo-x-E-045"))).data();});
    if(a.title==="Uno renombrado"&&a.done)break;}
  check(a.title==="Uno renombrado"&&b.title==="Dos renombrado","títulos del Excel: "+a.title+" / "+b.title);
  check(a.done===true&&a.owner==="Gael","la palomita del Colaborador se perdió");
  check(a.documento.documento==="Uno renombrado","dato interno del documento");
  const err=[...sup.__errores,...col.__errores].filter(e=>/PAGEERROR|permission|no sincronizó/i.test(e));check(!err.length,err.join(" | ").slice(0,300));
  await sup.context().close();await col.context().close();
});
for(const tipo of ["lic","proy"]){
  await t("Cambio hecho justo al volver a abrir: no se pierde ("+(tipo==="lic"?"Licitaciones":"Proyectos")+")",async()=>{
    const {id,B}=await escenarioBorrado(tipo);const ruta=(tipo==="lic"?"#/licitacion/":"#/proyecto/")+id;
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,"col@bajacs.com");await pg.waitForTimeout(800);
    const listo=()=>pg.waitForFunction(([tipo,id])=>{const x=((tipo==="lic"?state.licitaciones:state.projects)||[]).find(y=>y.id===id);
      return x&&x.stages&&x.stages[0]&&x.stages[0].steps.length===3;},[tipo,id],{timeout:15000});
    await ir(pg,ruta);await listo();await pg.waitForTimeout(1500);
    await ir(pg,"#/");await pg.waitForTimeout(500);
    /* Mientras estaba en Inicio, otra persona cambió algo. */
    await sinReglas(f=>setDoc(doc(f,B+"/pasos/"+id+"-p4"),{value:"Cambio ajeno"},{merge:true}));
    await pg.evaluate(async([tipo,id])=>{view=tipo==="lic"?{name:"licitacion",projectId:null,stepId:null,licitacionId:id}:{name:"project",projectId:id,stepId:null,licitacionId:null};
      render();const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id);
      const p=x.stages[0]&&x.stages[0].steps.find(z=>z.id===id+"-p3");window.__habia=!!p;if(p){p.done=true;persist();render();}},[tipo,id]);
    if(await pg.evaluate(()=>window.__habia)){
      let a,b;for(let i=0;i<16;i++){await pg.waitForTimeout(500);await sinReglas(async f=>{a=(await getDoc(doc(f,B+"/pasos/"+id+"-p3"))).data();b=(await getDoc(doc(f,B+"/pasos/"+id+"-p4"))).data();});if(a.done)break;}
      check(a.done===true,"se perdió el cambio hecho al abrir");check(b.value==="Cambio ajeno","se pisó lo ajeno");
    }else console.log("    (al volver no había pasos en pantalla: no aplica)");
    await ctx.close();
  });
}
for(const tipo of ["lic","proy"]){
  await t("Ficha cambiada al abrir, antes de que bajen las etapas: no se pierde ("+(tipo==="lic"?"Licitaciones":"Proyectos")+")",async()=>{
    const {id,B}=await escenarioBorrado(tipo),campo=tipo==="lic"?"institucion":"name",ajeno=tipo==="lic"?"objeto":"desc";
    const foto=[{id:"f1",name:"Foto guardada",url:"https://example.com/f.jpg"}];
    if(tipo==="proy")await sinReglas(f=>setDoc(doc(f,B),{photos:foto},{merge:true}));
    const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,"sup@bajacs.com");await pg.waitForTimeout(800);
    await ir(pg,tipo==="lic"?"#/licitaciones":"#/proyectos");
    await pg.waitForFunction(([tipo,id])=>((tipo==="lic"?state.licitaciones:state.projects)||[]).some(y=>y.id===id),[tipo,id],{timeout:15000});
    await pg.waitForTimeout(600);
    const sinEtapas=await pg.evaluate(async([tipo,id,campo])=>{
      view=tipo==="lic"?{name:"licitacion",projectId:null,stepId:null,licitacionId:id}:{name:"project",projectId:id,stepId:null,licitacionId:null};render();
      for(let i=0;i<40&&!(tipo==="lic"?licitacionesDetailRecords:portalDetailRecords);i++)await new Promise(r=>setTimeout(r,2));
      const x=(tipo==="lic"?state.licitaciones:state.projects).find(y=>y.id===id);const s=!(x.stages||[]).length;
      x[campo]="Cambiado al abrir";persist();render();return s;},[tipo,id,campo]);
    check(sinEtapas,"el ensayo necesita que aún no hayan bajado las etapas");
    await sinReglas(f=>setDoc(doc(f,B),{[ajeno]:"Cambio ajeno"},{merge:true}));
    let r;for(let i=0;i<20;i++){await pg.waitForTimeout(500);await sinReglas(async f=>{r=(await getDoc(doc(f,B))).data();});if(r[campo]==="Cambiado al abrir")break;}
    await pg.waitForTimeout(1500);await sinReglas(async f=>{r=(await getDoc(doc(f,B))).data();});
    check(r[campo]==="Cambiado al abrir","se perdió: "+r[campo]);check(r[ajeno]==="Cambio ajeno","se pisó lo ajeno: "+r[ajeno]);
    check(r.currentStageId===id+"-e1"&&r.eliminado===false,"etapa actual intacta: "+r.currentStageId);
    if(tipo==="proy")check((r.photos||[]).length===1,"fotos intactas: "+JSON.stringify(r.photos));
    let n;await sinReglas(async f=>{n=(await getDocs(collection(f,B+"/pasos"))).docs.filter(d=>!d.data().eliminado).length;});check(n===3,"pasos intactos: "+n);
    await ctx.close();
  });
}
/* ---------- Fase 6b: resultado y consulta ---------- */
async function abrirConsulta(email){
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,email);await pg.waitForTimeout(800);
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);
  await pg.click("#licConsulta > summary");await pg.waitForSelector("#licConsulta [role=tabpanel]",{timeout:15000});return pg;
}
const tab=async(pg,k)=>{await pg.click('[data-lic-consulta-tab="'+k+'"]');return pg.textContent("#licConsulta [role=tabpanel]");};
const raizLic=async()=>{let d;await sinReglas(async f=>{d=(await getDoc(doc(f,"licitaciones/"+LIC))).data();});return d;};
const hastaRaiz=async fn=>{let r;for(let i=0;i<25;i++){r=await raizLic();if(fn(r))return r;await new Promise(z=>setTimeout(z,400));}return r;};
const confirma=async pg=>{await pg.waitForSelector("#appDialogOverlay:not(.hidden) #appDialogConfirm");await pg.click("#appDialogOverlay:not(.hidden) #appDialogConfirm");};
await t("Fase 6b: Supervisor consulta resultado, contratos, cuidado, documentos e historial; Perdida pasa a Terminadas y regresa",async()=>{
  const pg=await abrirConsulta("sup@bajacs.com");
  let x=await pg.textContent("#licConsulta");
  check(/No ganamos ninguna de las 6 partidas/.test(x)&&/83 adjudicadas · 121 desiertas/.test(x),"resultado: "+x.slice(0,300));
  check((await pg.$$("#licConsulta .lic-res-lista > li")).length===6,"6 partidas nuestras");
  check(/MEDICAL ADVANCED SUPPLIES SA DE CV · \$230,000\.00 c\/u/.test(x)&&/Nos descalificaron en lo técnico/.test(x)&&/Anexo 4\.1/.test(x),"ganador, monto y motivo");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-resultado-arriba.png"});
  await pg.evaluate(()=>document.getElementById("licConsulta").scrollIntoView());await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-resultado.png"});
  await pg.type("[data-lic-consulta-buscar]","fehlmex");
  check(await pg.evaluate(()=>document.activeElement.matches("[data-lic-consulta-buscar]")&&document.activeElement.value==="fehlmex"),"el buscador conserva el cursor");
  check((await pg.$$eval("#licConsulta .lic-res-lista > li",e=>e.map(y=>y.textContent))).every(y=>/FEHLMEX/.test(y)),"búsqueda");
  await pg.click('[data-lic-consulta-filtro="todas"]');check((await pg.$$("#licConsulta .lic-res-lista > li")).length===204,"todas");
  x=await tab(pg,"contratos");check(/contratos? por \$\d/.test(x)&&/ACE MEDICAL SA DE CV/.test(x),"contratos: "+x.slice(0,120));
  x=await tab(pg,"cuidado");check(/Nos puede descalificar \(10\)/.test(x)&&/R-001/.test(x),"cuidado");
  await pg.evaluate(()=>document.getElementById("licConsulta").scrollIntoView());await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-cuidado.png"});
  x=await tab(pg,"documentos");check(/Todos \(32\)/.test(x)&&/132_CONVOCATORIA/.test(x),"documentos");
  x=await tab(pg,"historial");check(/Se cargó el Excel/.test(x),"historial: "+x.slice(0,200));
  check(!/undefined|NaN|null|Invalid/.test(await pg.textContent("#licConsulta")),"textos limpios");
  await pg.setViewportSize({width:390,height:844});await tab(pg,"resultado");await pg.click('[data-lic-consulta-filtro="mias"]');
  check(await pg.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1),"celular sin scroll horizontal");
  for(const ancho of [320,360,390,768]){await pg.setViewportSize({width:ancho,height:844});
    const fuera=await pg.$$eval("[data-lic-consulta-tab]",l=>l.filter(b=>{const r=b.getBoundingClientRect(),c=b.parentElement.getBoundingClientRect();
      return r.left<c.left-1||r.right>Math.min(c.right,innerWidth)+1||r.width<30;}).map(b=>b.textContent));
    check(!fuera.length,"pestañas escondidas a "+ancho+"px: "+fuera);}
  await pg.setViewportSize({width:390,height:844});
  /* Ninguna pestaña muestra claves del Excel (CAMBIO_FECHA, Osd...). */
  for(const k of ["documentos","cuidado","historial","contratos","resultado"]){await tab(pg,k);
    const crudo=await pg.$eval("#licConsulta",s=>(s.innerText.match(/\S*[A-Za-zÁ-ú]_[A-Za-zÁ-ú]\S*|\bOsd\b/g)||[]).filter(t=>!/\.(docx?|pdf|xlsx?|zip|rar)\W*$/i.test(t)));
    check(!crudo.length,"claves crudas en "+k+": "+crudo.slice(0,5));
    if(k==="documentos"){await pg.evaluate(()=>document.getElementById("licConsulta").scrollIntoView());
      await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-celular-documentos.png"});}}
  await pg.click('[data-lic-consulta-filtro="mias"]');
  await pg.evaluate(()=>document.getElementById("licConsulta").scrollIntoView());await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-celular.png"});
  await pg.setViewportSize({width:1280,height:900});
  /* Ir al paso desde un punto de cuidado. */
  await tab(pg,"cuidado");const ir1=pg.locator("[data-lic-consulta-paso]").first();
  if(await ir1.count()){const id=await ir1.getAttribute("data-lic-consulta-paso");await ir1.click();await pg.waitForFunction(i=>openLicStepId===i,id,{timeout:8000});}
  /* Perdida -> Terminadas -> regresar. */
  await tab(pg,"resultado");await pg.click('[data-lic-cierre="Perdida"]');await confirma(pg);
  let r=await hastaRaiz(z=>z.estado==="Perdida");check(r.estado==="Perdida"&&!r.terminada,"Perdida guardada");
  await ir(pg,"#/licitaciones");await pg.waitForFunction(()=>view.name==="licitaciones");await pg.waitForTimeout(600);
  check(await pg.evaluate(L=>licTerminada(findLicitacion(L)),LIC),"en Terminadas");
  await ir(pg,"#/licitacion/"+LIC);await esperarDetalle(pg);await pg.waitForSelector('[data-lic-cierre="regresar"]',{timeout:10000});
  await pg.click('[data-lic-cierre="regresar"]');await confirma(pg);
  r=await hastaRaiz(z=>z.estado==="Presentada");check(r.estado==="Presentada","de regreso en Activas");
  const e=pg.__errores.filter(z=>/PAGEERROR|permission|no sincronizó/i.test(z));check(!e.length,e.join(" | ").slice(0,300));
  await pg.context().close();
});
await t("Fase 6b: si ganamos, el Colaborador no puede leer nuestros montos ni en pantalla ni en la base",async()=>{
  /* Montos INVENTADOS. */
  const {default:ExcelJS}=await import("exceljs");const V=require("./excel-variantes.js");
  const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(REPO,"pruebas","datos","T-129_plantilla_1.3.xlsx"));
  const w=wb.getWorksheet("Resultado_partidas");V.poner(w,V.buscarFila(w,"Partida",12),{Nuestro_resultado:"ADJUDICADA",Licitante_ganador:"BAJA CARE SUPPLIES",
    Precio_unitario:9191,Importe_sin_IVA:110292,Nuestro_precio_unitario:9191,Motivo:"Ganamos con $9,191.00 por pieza"});
  V.copiarFila(wb.getWorksheet("Contratos_adjudicados"),2,{Licitante:"BAJA CARE SUPPLIES",Numero_contrato:"NUESTRO-1",Importe_sin_IVA:110292,Es_nuestro:"SI"});
  const ruta=path.join(process.env.CAPTURAS||"/tmp","T-129_ganamos.xlsx");await wb.xlsx.writeFile(ruta);
  const pg=await abrirConsulta("sup@bajacs.com");
  const subir=async()=>{await pg.evaluate(()=>document.querySelector('[data-lic-action="excel-nuevo"]').click());
    await pg.setInputFiles("#cargaExcelFile",ruta);await pg.waitForSelector(".carga-excel-actualiza",{timeout:30000});return pg.textContent("#cargaExcelBody");};
  const b=await subir();check(!/no trae cambios/.test(b)&&/Montos nuestros del fallo/.test(b),"avisa montos nuestros: "+b.slice(-500));
  await pg.click("#cargaExcelSave");await pg.waitForFunction(()=>!cargaExcelState,null,{timeout:30000});
  await pg.waitForFunction(()=>/Ganamos 1 de 6/.test((document.getElementById("licConsulta")||{}).textContent||""),null,{timeout:15000});
  await pg.waitForFunction(()=>/\$9,191\.00 c\/u/.test(document.getElementById("licConsulta").textContent),null,{timeout:10000});
  check(/Este Excel no trae cambios/.test(await subir()),"el mismo Excel no inventa cambios");await pg.click("#cargaExcelCancel");
  /* Ganada: sigue activa; se cierra aparte. */
  await pg.click('[data-lic-cierre="Ganada"]');await confirma(pg);let r=await hastaRaiz(z=>z.estado==="Ganada");
  check(r.estado==="Ganada"&&!r.terminada&&!await pg.evaluate(L=>licTerminada(findLicitacion(L)),LIC),"Ganada sigue en Activas");
  await pg.screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-ganada.png"});
  /* Colaborador: ni en pantalla ni leyendo la base con su cuenta. */
  const c=await abrirConsulta("col@bajacs.com");let todo="";
  for(const k of ["resultado","contratos","cuidado","documentos","historial"])todo+=await tab(c,k);
  check(!/\$|9,191|110,292/.test(todo),"montos en pantalla del Colaborador: "+(todo.match(/.{40}\$.{30}/)||[""])[0]);
  check(/Ganamos 1 de 6/.test(await tab(c,"resultado"))&&!(await c.$('[data-lic-cierre]')),"ve el resultado, sin botones de cierre");
  const base=await c.evaluate(async L=>{const B="licitaciones/"+L;let s=JSON.stringify((await db.doc(B).get()).data());
    for(const k of ["etapas","pasos","datosExcel","importaciones","historial","comentarios"])s+=(await db.collection(B+"/"+k).get()).docs.map(d=>JSON.stringify(d.data())).join();
    let neg=0;for(const q of [()=>db.doc("preciosLicitaciones/"+L).get(),()=>db.collection(B+"/excelOriginal").get()])try{await q();}catch(e){neg++;}
    return {hay:/9191|9,191|110292|110,292/.test(s),neg,n:s.length};},LIC);
  check(!base.hay&&base.neg===2&&base.n>50000,"lectura directa de la base: "+JSON.stringify(base));
  await c.context().close();
  await pg.click('[data-lic-cierre="cerrar"]');await confirma(pg);r=await hastaRaiz(z=>z.terminada===true);
  check(r.terminada===true&&r.estado==="Ganada","cerrada en Terminadas");
  await pg.waitForSelector('[data-lic-cierre="regresar"]');await pg.click('[data-lic-cierre="regresar"]');await confirma(pg);
  r=await hastaRaiz(z=>z.terminada===false);check(r.terminada===false&&r.estado==="Ganada","de regreso como Ganada");
  const e=pg.__errores.filter(z=>/PAGEERROR|permission|no sincronizó/i.test(z));check(!e.length,e.join(" | ").slice(0,300));
  await pg.context().close();
});
await t("Fase 6b: un precio nuestro que ya estaba guardado en una nota se oculta con un botón (solo Supervisor)",async()=>{
  /* Precio INVENTADO; así quedaron guardadas las cargas anteriores a v63. */
  const B="licitaciones/"+LIC,frase="Nuestro precio ($8,642) era menor que $75,000";let paso,bloque;
  const {updateDoc,deleteField}=await import("firebase/firestore");
  /* Primero como en la T-129 real (la nota no genera paso); luego con paso. */
  for(const conPaso of [false,true]){
  await sinReglas(async f=>{
    const ps=(await getDocs(collection(f,B+"/pasos"))).docs.filter(d=>d.data().origenHoja==="Riesgos_Dudas"&&!d.data().eliminado);
    paso=ps[0].id;if(conPaso)await setDoc(doc(f,B+"/pasos/"+paso),{title:"Revisar: "+frase},{merge:true});
    const bs=(await getDocs(collection(f,B+"/datosExcel"))).docs.filter(d=>d.data().hoja==="riesgos"&&d.data().filas.length);
    bloque=bs[0].id;const filas=bs[0].data().filas;filas[0]={...filas[0],Descripcion:frase};
    await setDoc(doc(f,B+"/datosExcel/"+bloque),{filas},{merge:true});
    await updateDoc(doc(f,"preciosLicitaciones/"+LIC),{partidas:{"12":{precioUnitario:8642,origen:"excel",actualizadoEn:"2026-12-23T00:00:00Z"}},...(conPaso?{}:{reservados:deleteField()})});});
  const leer=async()=>{const o={};await sinReglas(async f=>{
    for(const k of ["pasos","datosExcel"])o[k]=Object.fromEntries((await getDocs(collection(f,B+"/"+k))).docs.map(d=>[d.id,d.data()]));
    o.precio=(await getDoc(doc(f,"preciosLicitaciones/"+LIC))).data();});return o;};
  const antes=await leer();
  const c=await abrirConsulta("col@bajacs.com");await c.waitForTimeout(1500);
  check(!(await c.$("[data-lic-ocultar-montos]")),"el Colaborador no ve el aviso");
  const pg=await abrirConsulta("sup@bajacs.com");
  await pg.waitForSelector("[data-lic-ocultar-montos]",{timeout:15000});
  await pg.locator("#licMontosAviso").screenshot({path:(process.env.CAPTURAS||"/tmp")+"/fase6b-aviso-precio.png"});
  await pg.click("[data-lic-ocultar-montos]");await confirma(pg);
  let d;for(let i=0;i<30;i++){await pg.waitForTimeout(400);d=await leer();if(!/8,642/.test(JSON.stringify([d.pasos,d.datosExcel])))break;}
  check(!/8,642/.test(JSON.stringify([d.pasos,d.datosExcel])),"ya no está en la base");
  if(conPaso)check(d.pasos[paso].title==="Revisar: Nuestro precio (monto reservado) era menor que $75,000",d.pasos[paso].title+" | "+JSON.stringify(d.precio));
  check(!!d.precio.reservados,"queda marcada como revisada");
  check(JSON.stringify(d.datosExcel[bloque].filas[0]).includes("(monto reservado) era menor que $75,000"),"nota de la hoja");
  check(d.precio.partidas["12"].precioUnitario===8642,"el precio sigue en su lugar");
  /* Nada más cambió: ni pasos (palomitas, notas) ni otros bloques. */
  const otros=Object.keys(antes.pasos).filter(k=>k!==paso&&JSON.stringify(antes.pasos[k])!==JSON.stringify(d.pasos[k]));
  check(!otros.length&&Object.keys(d.pasos).length===Object.keys(antes.pasos).length,"otros pasos intactos: "+otros);
  const sinT=x=>{const y={...x};delete y.title;delete y.updatedAt;return JSON.stringify(y,Object.keys(y).sort());};
  check(sinT(antes.pasos[paso])===sinT(d.pasos[paso]),"del paso solo cambió el título");
  const blo=Object.keys(antes.datosExcel).filter(k=>JSON.stringify(antes.datosExcel[k].filas)!==JSON.stringify(d.datosExcel[k].filas));
  check(blo.length===1&&blo[0]===bloque,"solo cambió ese bloque: "+blo);
  await pg.waitForFunction(()=>!document.querySelector("[data-lic-ocultar-montos]"),null,{timeout:8000});
  await c.waitForFunction(()=>!/8,642/.test(document.body.textContent),null,{timeout:10000});
  const e=[...pg.__errores,...c.__errores].filter(z=>/PAGEERROR|permission|no sincronizó/i.test(z));check(!e.length,e.join(" | ").slice(0,300));
  await pg.context().close();await c.context().close();}
});
await t("Fase 6b: una licitación SIN Excel marcada Ganada se puede cerrar y regresar desde ⚙",async()=>{
  const {id,B}=await escenarioBorrado("lic");await sinReglas(f=>setDoc(doc(f,B),{estado:"Ganada"},{merge:true}));
  const lee=async()=>{let d;await sinReglas(async f=>{d=(await getDoc(doc(f,B))).data();});return d;};
  const ctx=await ctxNuevo();const pg=await abrir(ctx,"#/");await entrar(pg,"sup@bajacs.com");await pg.waitForTimeout(800);await ir(pg,"#/licitacion/"+id);
  for(const [a,fin] of [["cerrar",true],["regresar",false]]){
    await pg.waitForFunction(a=>!!document.querySelector('[data-lic-action="'+a+'"]'),a,{timeout:15000});
    await pg.evaluate(a=>document.querySelector('[data-lic-action="'+a+'"]').click(),a);await confirma(pg);
    let d;for(let i=0;i<20;i++){await pg.waitForTimeout(400);d=await lee();if(d.terminada===fin)break;}
    check(d.terminada===fin&&d.estado==="Ganada",a+": "+JSON.stringify([d.estado,d.terminada]));}
  check(!(await pg.$("#licConsulta")),"sin Excel no hay sección de consulta");
  const e=pg.__errores.filter(z=>/PAGEERROR|permission|no sincronizó/i.test(z));check(!e.length,e.join(" | ").slice(0,300));await ctx.close();
});
await browser.close();await env.cleanup();server.close();
console.log("\n"+ok+" pasaron, "+bad+" fallaron");process.exit(bad?1:0);
