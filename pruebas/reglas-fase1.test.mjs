/* Matriz de reglas Fase 1 en el emulador de Firestore.
   Uso: cd pruebas && npm install && npm run test:reglas  (requiere Java). */
import {initializeTestEnvironment,assertSucceeds,assertFails} from "@firebase/rules-unit-testing";
import {deleteDoc,doc,setDoc,getDoc,writeBatch,collection,getDocs} from "firebase/firestore";
import fs from "fs";import path from "path";import {createRequire} from "module";
const require=createRequire(import.meta.url);
const REPO=path.resolve(path.dirname(new URL(import.meta.url).pathname),"..");
const LX=require(REPO+"/licitaciones-excel.js");const F0=require(REPO+"/licitaciones-fase0.js");
const ExcelJS=require("exceljs");
const html=fs.readFileSync(REPO+"/index.html","utf8");
const ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
const ETAPAS=new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
async function docsT129(actor){
  const wb=new ExcelJS.Workbook();await wb.xlsx.readFile(REPO+"/pruebas/datos/T-129_plantilla_1.3.xlsx");
  const l=LX.leerPlantilla(LX.normalizarLibro(wb));
  const c=LX.armarCarga(l.datos,{etapasBase:ETAPAS,actor,now:new Date().toISOString(),noEncontrados:l.noEncontrados});
  return LX.documentosFirestore(c,F0.planMigration,F0.licitacionResumen,{actor});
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
await t("Sin sesión no se lee nada",async()=>{
  await assertFails(getDocs(collection(db_anon(),L+"/datosExcel")));
});
await env.cleanup();
console.log("\n"+ok+" pasaron, "+bad+" fallaron");process.exit(bad?1:0);
