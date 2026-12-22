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
import {doc,setDoc,getDoc,writeBatch} from "firebase/firestore";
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
async function t(n,f){try{await f();ok++;console.log("  ✓ "+n);}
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
  const ctx=await browser.newContext({viewport:{width:1280,height:900},serviceWorkers:"block"});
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
await browser.close();await env.cleanup();server.close();
console.log("\n"+ok+" pasaron, "+bad+" fallaron");process.exit(bad?1:0);
