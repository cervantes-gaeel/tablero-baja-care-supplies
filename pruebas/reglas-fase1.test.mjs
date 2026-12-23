/* Matriz de reglas Fase 1 en el emulador de Firestore.
   Uso: cd pruebas && npm install && npm run test:reglas  (requiere Java). */
import {initializeTestEnvironment,assertSucceeds,assertFails} from "@firebase/rules-unit-testing";
import {deleteDoc,doc,setDoc,updateDoc,getDoc,writeBatch,collection,getDocs} from "firebase/firestore";
import fs from "fs";import path from "path";import {createRequire} from "module";
const require=createRequire(import.meta.url);
const REPO=path.resolve(path.dirname(new URL(import.meta.url).pathname),"..");
const LX=require(REPO+"/licitaciones-excel.js");const F0=require(REPO+"/licitaciones-fase0.js");
const ExcelJS=require("exceljs");
const html=fs.readFileSync(REPO+"/index.html","utf8");
const ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
const ETAPAS=new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
import crypto from "crypto";
const ARCHIVO=fs.readFileSync(REPO+"/pruebas/datos/T-129_plantilla_1.3.xlsx");
const SHA=crypto.createHash("sha256").update(ARCHIVO).digest("hex");
async function docsT129(actor,extra){
  const wb=new ExcelJS.Workbook();await wb.xlsx.load(ARCHIVO);
  const l=LX.leerPlantilla(LX.normalizarLibro(wb));
  const c=LX.armarCarga(l.datos,Object.assign({etapasBase:ETAPAS,actor,now:new Date().toISOString(),
    noEncontrados:l.noEncontrados,importacionId:"carga-prueba",
    archivo:{nombre:"T-129.xlsx",tamano:ARCHIVO.length,sha256:SHA},
    archivoBase64:LX.base64DesdeBytes(new Uint8Array(ARCHIVO))},extra||{}));
  const docs=LX.documentosFirestore(c,F0.planMigration,F0.licitacionResumen,{actor});
  /* Igual que el portal: la Actividad va en el mismo lote. */
  docs.push({path:"actividad/act-prueba-"+Math.random().toString(36).slice(2,8),data:{
    id:"act",at:new Date().toISOString(),type:"crear",text:"Licitación cargada desde el Excel de la IA",
    actor,actorEmail:actor,authorEmail:actor,email:actor,orden:0,eliminado:false}});
  return docs;
}
let ok=0,bad=0;
async function t(n,f){try{await f();ok++;console.log("  ✓ "+n);}catch(e){bad++;console.log("  ✗ "+n+"\n    "+e.message);}}
const env=await initializeTestEnvironment({projectId:"demo-fase1",
  firestore:{rules:fs.readFileSync(REPO+"/firestore.rules","utf8"),host:"127.0.0.1",port:8080}});
await env.withSecurityRulesDisabled(async(ctx)=>{
  const f=ctx.firestore();
  await setDoc(doc(f,"configuracion/usuariosRoles"),{usuariosRoles:{
    "cervantes.gaeel@gmail.com":{role:"admin",name:"Gael"},
    "sup@bajacs.com":{role:"supervisor",name:"Sup"},
    "col@bajacs.com":{role:"colaborador",name:"Col"}}});
  await setDoc(doc(f,"configuracion/licitaciones"),{fuenteDatos:"nueva",viejoLicitacionesBloqueado:true});
});
const cache={};const db=(email)=>cache[email]||(cache[email]=env.authenticatedContext(email.replace(/\W/g,""),{email}).firestore());
let anon=null;const db_anon=()=>anon||(anon=env.unauthenticatedContext().firestore());
async function lote(fs_,docs){const b=writeBatch(fs_);docs.forEach(d=>b.set(doc(fs_,d.path),d.data));return b.commit();}

await t("Colaborador NO puede cargar el Excel (lote completo rechazado)",async()=>{
  await assertFails(lote(db("col@bajacs.com"),await docsT129("col@bajacs.com")));
});
await t("Nada quedó a medias tras el rechazo",async()=>{
  const s=await getDoc(doc(db("sup@bajacs.com"),"licitaciones/lic-LA-50-GYR-050GYR003-T-129-2026"));
  if(s.exists())throw new Error("existe la raíz");
});
await t("Supervisor que firma la importación con otro correo: rechazado",async()=>{
  const docs=await docsT129("otro@bajacs.com");
  await assertFails(lote(db("sup@bajacs.com"),docs));
});
await t("Supervisor carga la T-129 completa en un lote",async()=>{
  const docs=await docsT129("sup@bajacs.com");
  await assertSucceeds(lote(db("sup@bajacs.com"),docs));
  console.log("      "+docs.length+" registros en un lote");
});
await t("Administrador también puede cargar",async()=>{
  const docs=(await docsT129("cervantes.gaeel@gmail.com")).map(d=>({path:d.path.replace("T-129-2026","T-129-2026-COPIA"),data:Object.assign({},d.data,
    d.data.licitacionId?{licitacionId:d.data.licitacionId.replace("T-129-2026","T-129-2026-COPIA")}:{})}));
  await assertSucceeds(lote(db("cervantes.gaeel@gmail.com"),docs));
});
const L="licitaciones/lic-LA-50-GYR-050GYR003-T-129-2026";
await t("Colaborador lee datosExcel, importaciones y pasos",async()=>{
  const c=db("col@bajacs.com");
  await assertSucceeds(getDocs(collection(c,L+"/datosExcel")));
  await assertSucceeds(getDocs(collection(c,L+"/importaciones")));
  await assertSucceeds(getDocs(collection(c,L+"/pasos")));
});
await t("Colaborador NO lee precios",async()=>{
  await assertFails(getDoc(doc(db("col@bajacs.com"),"preciosLicitaciones/lic-LA-50-GYR-050GYR003-T-129-2026")));
});
await t("Colaborador NO escribe datosExcel ni importaciones",async()=>{
  const c=db("col@bajacs.com");
  await assertFails(setDoc(doc(c,L+"/datosExcel/fechas-01"),{licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",filas:[]}));
  await assertFails(setDoc(doc(c,L+"/importaciones/x"),{licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",cargadoPor:"col@bajacs.com"}));
});
await t("Colaborador sí marca la palomita de un apartado",async()=>{
  const c=db("col@bajacs.com");
  const ref=doc(c,L+"/pasos/lic-LA-50-GYR-050GYR003-T-129-2026-propuesta-x-TE-03");
  const s=await getDoc(ref);if(!s.exists())throw new Error("no existe el paso TE-03");
  await assertSucceeds(setDoc(ref,{done:true,doneBy:"Col",doneByEmail:"col@bajacs.com",doneAt:"2026-12-21"},{merge:true}));
  await assertFails(setDoc(ref,{title:"otro"},{merge:true}));
});
await t("Fase 4: Colaborador palomea documentos del apartado (docsListos) y nada más",async()=>{
  const c=db("col@bajacs.com");
  const ref=doc(c,L+"/pasos/lic-LA-50-GYR-050GYR003-T-129-2026-propuesta-x-LA-14");
  const s=await getDoc(ref);if(!s.exists())throw new Error("no existe el paso LA-14");
  if(!s.data().apartado||s.data().apartado.documentos[0].id!=="E-002")throw new Error("LA-14 sin apartado/documentos");
  await assertSucceeds(setDoc(ref,{docsListos:{"E-002":{por:"Col",email:"col@bajacs.com",en:"2026-12-22T10:00:00Z"}},
    done:true,doneBy:"Col",doneByEmail:"col@bajacs.com",doneAt:"2026-12-22"},{merge:true}));
  await assertSucceeds(updateDoc(ref,{docsListos:{},done:false,doneBy:"",doneByEmail:"",doneAt:""}));
  await assertFails(setDoc(ref,{docsListos:"E-002"},{merge:true}));
  const muchos={};for(let i=0;i<201;i++)muchos["E-"+i]={por:"x"};
  await assertFails(setDoc(ref,{docsListos:muchos},{merge:true}));
  await assertFails(setDoc(ref,{apartado:{clave:"LA-99"}},{merge:true}));
  await assertFails(setDoc(ref,{descalificaSiFalta:false},{merge:true}));
  await assertFails(setDoc(ref,{grupo:"Técnico"},{merge:true}));
});
await t("Fase 5: Supervisor guarda precios con forma válida; Colaborador ni lee ni escribe",async()=>{
  const P="preciosLicitaciones/lic-LA-50-GYR-050GYR003-T-129-2026";
  const s=db("sup@bajacs.com"),c=db("col@bajacs.com");
  await assertSucceeds(updateDoc(doc(s,P),{partidas:{"12":{precioUnitario:1000,origen:"portal"}},tasaIva:0.16,
    tasaIvaOrigen:"portal",actualizadoEn:"2026-12-23T10:00:00Z",actualizadoPor:"sup@bajacs.com"}));
  await assertSucceeds(updateDoc(doc(s,P),{partidas:{},tasaIva:0.08}));
  await assertFails(updateDoc(doc(s,P),{tasaIva:8}));
  await assertFails(updateDoc(doc(s,P),{tasaIva:"8%"}));
  await assertFails(updateDoc(doc(s,P),{partidas:"12=1000"}));
  await assertFails(updateDoc(doc(s,P),{licitacionId:"otra"}));
  await assertFails(setDoc(doc(s,"preciosLicitaciones/lic-otra"),{licitacionId:"lic-x",partidas:{},tasaIva:0.08}));
  await assertSucceeds(setDoc(doc(s,"preciosLicitaciones/lic-sin-excel"),{licitacionId:"lic-sin-excel",partidas:{},tasaIva:0.08}));
  await assertFails(getDoc(doc(c,P)));
  await assertFails(updateDoc(doc(c,P),{partidas:{"12":{precioUnitario:1}}}));
  await assertFails(setDoc(doc(c,"preciosLicitaciones/lic-col"),{licitacionId:"lic-col",partidas:{},tasaIva:0.08}));
});
await t("Importaciones son inmutables (ni Admin las cambia)",async()=>{
  const a=db("cervantes.gaeel@gmail.com");
  const list=await getDocs(collection(a,L+"/importaciones"));
  await assertFails(setDoc(list.docs[0].ref,{tipo:"x"},{merge:true}));
});
await t("datosExcel con licitacionId de otra licitación: rechazado",async()=>{
  await assertFails(setDoc(doc(db("sup@bajacs.com"),L+"/datosExcel/fechas-09"),{licitacionId:"lic-OTRA",filas:[]}));
});
await t("Supervisor no borra datosExcel; Admin sí",async()=>{
  await assertFails((await import("firebase/firestore")).deleteDoc(doc(db("sup@bajacs.com"),L+"/datosExcel/fechas-01")));
  await assertSucceeds((await import("firebase/firestore")).deleteDoc(doc(db("cervantes.gaeel@gmail.com"),L+"/datosExcel/fechas-01")));
});
const EO=L+"/excelOriginal/carga-prueba-01";
await t("Colaborador NO lee el Excel original (ni get ni list)",async()=>{
  const c=db("col@bajacs.com");
  await assertFails(getDoc(doc(c,EO)));
  await assertFails(getDocs(collection(c,L+"/excelOriginal")));
});
await t("Supervisor lee el Excel original y es idéntico byte por byte",async()=>{
  const s=await getDocs(collection(db("sup@bajacs.com"),L+"/excelOriginal"));
  const bytes=LX.unirExcelOriginal(s.docs.map(d=>d.data()));
  if(Buffer.compare(Buffer.from(bytes),ARCHIVO)!==0)throw new Error("distinto");
  if(crypto.createHash("sha256").update(Buffer.from(bytes)).digest("hex")!==s.docs[0].data().sha256)throw new Error("sha distinto");
});
await t("Excel original inmutable; Supervisor no lo borra, Admin sí",async()=>{
  await assertFails(setDoc(doc(db("sup@bajacs.com"),EO),{nombre:"x"},{merge:true}));
  await assertFails(deleteDoc(doc(db("sup@bajacs.com"),EO)));
  const copia="licitaciones/lic-LA-50-GYR-050GYR003-T-129-2026-COPIA/excelOriginal/carga-prueba-01";
  await assertSucceeds(deleteDoc(doc(db("cervantes.gaeel@gmail.com"),copia)));
});
const parteOk=()=>({id:"carga-x-01",licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",importacionId:"carga-x",
  parte:1,partes:1,nombre:"a.xlsx",tamano:10,sha256:"abc",mime:"x",contenidoBase64:"QUJD",
  cargadoPor:"sup@bajacs.com",cargadoEn:"2026-12-21"});
await t("Parte de Excel original mal formada: rechazada",async()=>{
  const s=db("sup@bajacs.com"),ref=doc(s,L+"/excelOriginal/carga-x-01");
  await assertSucceeds(setDoc(doc(s,L+"/excelOriginal/carga-y-01"),Object.assign(parteOk(),{id:"carga-y-01",importacionId:"carga-y"})));
  await assertFails(setDoc(ref,Object.assign(parteOk(),{contenidoBase64:"A".repeat(600001)})));
  await assertFails(setDoc(ref,Object.assign(parteOk(),{extra:1})));
  await assertFails(setDoc(ref,Object.assign(parteOk(),{cargadoPor:"otro@bajacs.com"})));
  await assertFails(setDoc(ref,Object.assign(parteOk(),{partes:13,parte:13})));
  await assertFails(setDoc(ref,Object.assign(parteOk(),{tamano:6000000})));
  await assertFails(setDoc(doc(s,L+"/excelOriginal/otro-01"),parteOk()));
  await assertFails(setDoc(doc(db("col@bajacs.com"),L+"/excelOriginal/carga-z-01"),
    Object.assign(parteOk(),{id:"carga-z-01",importacionId:"carga-z",cargadoPor:"col@bajacs.com"})));
});
const bloqueOk=()=>({id:"fechas-09",licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",hoja:"fechas",
  parte:1,partes:1,filas:[],importacionId:"carga-x",versionPlantilla:"1.3",actualizadoEn:"x",actualizadoPor:"sup@bajacs.com"});
await t("Bloque de datosExcel: forma y tamaño limitados",async()=>{
  const s=db("sup@bajacs.com");
  await assertSucceeds(setDoc(doc(s,L+"/datosExcel/fechas-09"),bloqueOk()));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-09"),Object.assign(bloqueOk(),{contenidoBase64:"x"})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-09"),Object.assign(bloqueOk(),{filas:new Array(1001).fill(0)})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-09"),Object.assign(bloqueOk(),{hoja:"precios"})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/partidas-09"),Object.assign(bloqueOk(),{id:"partidas-09"},{hoja:"fechas"})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-9"),Object.assign(bloqueOk(),{id:"fechas-9"})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-09"),Object.assign(bloqueOk(),{parte:2,partes:1})));
  await assertFails(setDoc(doc(s,L+"/datosExcel/fechas-09"),Object.assign(bloqueOk(),{partes:21,parte:1})));
});
/* v56: lo que un Colaborador sí debe poder hacer con la licitación. */
await t("Colaborador lista licitaciones y abre la raíz, etapas, pasos, comentarios y adjuntos",async()=>{
  const c=db("col@bajacs.com");
  const lista=await assertSucceeds(getDocs(collection(c,"licitaciones")));
  if(!lista.docs.some(d=>d.id==="lic-LA-50-GYR-050GYR003-T-129-2026"))throw new Error("no aparece T-129 en la lista");
  await assertSucceeds(getDoc(doc(c,L)));
  for(const k of ["etapas","pasos","comentarios","adjuntos","historial"])
    await assertSucceeds(getDocs(collection(c,L+"/"+k)));
  await assertSucceeds(getDoc(doc(c,"configuracion/licitaciones")));
});
await t("Colaborador comenta (como él mismo) y no puede firmar como otro",async()=>{
  const c=db("col@bajacs.com");
  await assertSucceeds(setDoc(doc(c,L+"/comentarios/com-col-1"),{id:"com-col-1",licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",
    pasoId:"lic-LA-50-GYR-050GYR003-T-129-2026-propuesta-x-TE-03",text:"Ya está el anexo",author:"Col",authorEmail:"col@bajacs.com",at:"2026-12-21"}));
  await assertFails(setDoc(doc(c,L+"/comentarios/com-col-2"),{id:"com-col-2",text:"x",authorEmail:"sup@bajacs.com"}));
});
await t("Colaborador adjunta por liga; no puede subir contenido embebido",async()=>{
  const c=db("col@bajacs.com");
  await assertSucceeds(setDoc(doc(c,L+"/adjuntos/adj-col-1"),{id:"adj-col-1",licitacionId:"lic-LA-50-GYR-050GYR003-T-129-2026",
    pasoId:"lic-LA-50-GYR-050GYR003-T-129-2026-propuesta-x-TE-03",name:"Anexo 8",proveedor:"liga",
    url:"https://drive.google.com/file/d/ejemplo",authorEmail:"col@bajacs.com",at:"2026-12-21"}));
  await assertFails(setDoc(doc(c,L+"/adjuntos/adj-col-2"),{id:"adj-col-2",name:"x",proveedor:"liga",data:"data:application/pdf;base64,AAAA",authorEmail:"col@bajacs.com"}));
  await assertFails(setDoc(doc(c,L+"/adjuntos/adj-col-3"),{id:"adj-col-3",name:"x",proveedor:"liga",url:"https://x",authorEmail:"sup@bajacs.com"}));
});
await t("Colaborador actualiza en la raíz solo resumen, etapa actual y fecha",async()=>{
  const c=db("col@bajacs.com");
  await assertSucceeds(setDoc(doc(c,L),{resumen:{etapas:6,pasos:94,completados:2},
    currentStageId:"lic-LA-50-GYR-050GYR003-T-129-2026-bases",updatedAt:"2026-12-21T20:00:00Z"},{merge:true}));
  await assertFails(setDoc(doc(c,L),{estado:"Ganada"},{merge:true}));
  await assertFails(setDoc(doc(c,L),{numero:"otro"},{merge:true}));
  await assertFails(setDoc(doc(c,L),{resumen:"texto"},{merge:true}));
});
await t("Colaborador no crea licitaciones ni etapas ni pasos",async()=>{
  const c=db("col@bajacs.com");
  await assertFails(setDoc(doc(c,"licitaciones/lic-NUEVA"),{institucion:"X",numero:"N"}));
  await assertFails(setDoc(doc(c,L+"/etapas/nueva"),{name:"X"}));
  await assertFails(setDoc(doc(c,L+"/pasos/nuevo"),{title:"X"}));
});
await t("Sin sesión no se lee nada",async()=>{
  await assertFails(getDocs(collection(db_anon(),L+"/datosExcel")));
});
await env.cleanup();
console.log("\n"+ok+" pasaron, "+bad+" fallaron");process.exit(bad?1:0);
