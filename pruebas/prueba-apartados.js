/* Pruebas Fase 4: apartados de Compras MX en la etapa 4 (T-129 y T-130). */
"use strict";
var path=require("path"),fs=require("fs"),assert=require("assert");
var ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js"),LA=require("../licitaciones-apartados.js");
function etapasBase(){
  var html=fs.readFileSync(path.join(__dirname,"..","index.html"),"utf8");
  var ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
  return new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
}
var ETAPAS=etapasBase(),pasadas=0,fallas=0,cola=[];
function prueba(n,f){cola.push([n,f]);}
async function leer(nombre){
  var wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(__dirname,"datos",nombre));
  var l=LX.leerPlantilla(LX.normalizarLibro(wb));
  var c=LX.armarCarga(l.datos,{etapasBase:ETAPAS,actor:"p@bajacs.com",now:"2026-12-22T18:00:00.000Z",
    ahoraLocal:"2026-12-22T10:00",archivoBase64:"QQ==",archivo:{nombre:nombre}});
  return {datos:l.datos,item:c.item};
}
function etapa4(item){return item.stages[3];}
function paso(item,clave){var x=null;item.stages.forEach(function(s){s.steps.forEach(function(p){
  if(p.apartado&&p.apartado.clave===clave)x=p;});});return x;}
var ACTOR={nombre:"Col",email:"col@bajacs.com"};
function liga(p,url){(p.docs=p.docs||[]).push({id:"d"+Math.random(),kind:"link",url:url||"https://drive.google.com/x",title:"x"});}

prueba("T-129: etapa 4 con 40 apartados en 4 grupos (orden Compras MX) y 2 sin apartado",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),st=etapa4(r.item);
  assert.ok(LA.etapaAgrupada(st));
  assert.ok(!LA.etapaAgrupada(r.item.stages[0]));
  var g=LA.grupos(st);
  assert.deepStrictEqual(g.grupos.map(function(x){return x.nombre+":"+x.total;}),
    ["Legal-administrativo:32","Técnico:6","Económico:1","Extra obligatorio:1",LA.SIN_APARTADO+":2"]);
  /* 7 pasos de siempre + E-040 (firma y envío: no va en la propuesta). */
  assert.strictEqual(g.generales.length,8);
  assert.strictEqual(g.generales[7].paso.documento.id,"E-040");
  assert.ok(g.generales.every(function(x){return !x.paso.apartado;}));
  /* indices apuntan al arreglo real de la etapa (para Subir/Bajar). */
  g.grupos[0].pasos.forEach(function(x){assert.strictEqual(st.steps[x.indice],x.paso);});
  assert.strictEqual(g.grupos[4].pasos.map(function(x){return x.paso.documento.id;}).join(),"E-024,E-026");
  var res=LA.resumenEtapa(st);
  assert.strictEqual(res.apartados,40);assert.strictEqual(res.apartadosListos,0);
  /* 30 documentos descalifican; E-040 no va en la propuesta (es el envío, etapa 5). */
  assert.strictEqual(res.descalifican,29);
  var sinEtapa4=r.datos.entregables.filter(function(e){return e.Desecha_si_falta===true;}).length;
  assert.strictEqual(sinEtapa4,30);
});

prueba("Estado de un apartado: documentos, liga, opcional y lo que falta",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx");
  var te03=paso(r.item,"TE-03"),e=LA.estado(te03);
  assert.strictEqual(e.total,4);assert.strictEqual(e.listos,0);assert.strictEqual(e.faltaLiga,true);
  assert.strictEqual(e.descalificaPendientes,4);assert.strictEqual(e.listoCalculado,false);
  assert.deepStrictEqual(LA.queFalta(e),["faltan 4 documentos por palomear","falta la liga del PDF"]);
  var la09=paso(r.item,"LA-09");
  assert.strictEqual(LA.estado(la09).opcional,true);assert.strictEqual(LA.estado(la09).total,0);
  assert.deepStrictEqual(LA.queFalta(LA.estado(la09)),["falta la liga del PDF"]);
  var sin=etapa4(r.item).steps.filter(LA.esSinApartado)[0];
  assert.strictEqual(LA.estado(sin).tipo,"sin-apartado");
});

prueba("Un documento en tres apartados se palomea una vez (E-022: LA-01, LA-08, LA-13)",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx");
  var la13=paso(r.item,"LA-13");
  var otros=LA.otrosApartados(r.item,la13);
  assert.deepStrictEqual(otros["E-022"].map(function(x){return x.clave;}).sort(),["LA-01","LA-08"]);
  assert.deepStrictEqual(LA.apartadosHermanos(r.item,la13).map(function(x){return x.clave;}).sort(),["LA-01","LA-08"]);
  var c=LA.marcarDocumento(r.item,"E-022",true,ACTOR,"2026-12-22T10:00:00Z");
  assert.deepStrictEqual(c.map(function(x){return x.paso.apartado.clave;}).sort(),["LA-01","LA-08","LA-13"]);
  ["LA-01","LA-08","LA-13"].forEach(function(k){
    assert.strictEqual(paso(r.item,k).docsListos["E-022"].email,"col@bajacs.com");});
  /* Repetir no cambia nada. */
  assert.strictEqual(LA.marcarDocumento(r.item,"E-022",true,ACTOR,"x").length,0);
  assert.strictEqual(LA.marcarDocumento(r.item,"E-022",false,ACTOR,"x").length,3);
  assert.deepStrictEqual(paso(r.item,"LA-01").docsListos,{});
});

prueba("Apartado listo = documentos palomeados + liga; subir no quita una palomita puesta a mano",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx");
  var te01=paso(r.item,"TE-01");
  ["E-027","E-028"].forEach(function(d){LA.marcarDocumento(r.item,d,true,ACTOR,"t");});
  assert.strictEqual(LA.sincronizarListo(te01,ACTOR,"2026-12-22","subir"),"");
  LA.marcarDocumento(r.item,"E-029",true,ACTOR,"t");
  assert.strictEqual(LA.sincronizarListo(te01,ACTOR,"2026-12-22","subir"),"");
  assert.strictEqual(LA.estado(te01).faltaLiga,true);
  liga(te01);
  assert.strictEqual(LA.sincronizarListo(te01,ACTOR,"2026-12-22","subir"),"completado");
  assert.strictEqual(te01.done,true);assert.strictEqual(te01.doneByEmail,"col@bajacs.com");
  /* Quitar un documento la regresa a pendiente. */
  LA.marcarDocumento(r.item,"E-028",false,ACTOR,"t");
  assert.strictEqual(LA.sincronizarListo(te01,ACTOR,"2026-12-22","bajar"),"pendiente");
  assert.strictEqual(te01.done,false);assert.strictEqual(te01.doneBy,"");
  /* Palomita a mano con documentos pendientes: palomear otro no la quita. */
  var te03=paso(r.item,"TE-03");te03.done=true;
  LA.marcarDocumento(r.item,"E-031",true,ACTOR,"t");
  assert.strictEqual(LA.sincronizarListo(te03,ACTOR,"2026-12-22","subir"),"");
  assert.strictEqual(te03.done,true);
  /* Pasos que no son apartados nunca cambian. */
  var gen=etapa4(r.item).steps[0];
  assert.strictEqual(LA.sincronizarListo(gen,ACTOR,"x"),"");
  var res=LA.resumenEtapa(etapa4(r.item));
  assert.strictEqual(res.apartadosListos,1);
  assert.strictEqual(LA.grupos(etapa4(r.item)).grupos[1].listos,1);
});

prueba("Nombre de archivo: máximo 15 caracteres; propone uno con la clave",async function(){
  assert.strictEqual(LA.nombreValido("TE03.pdf"),true);
  assert.strictEqual(LA.nombreValido("Propuesta_tecnica_final.pdf"),false);
  assert.strictEqual(LA.nombreValido("A/B.pdf"),false);
  assert.strictEqual(LA.proponerNombre("Propuesta_tecnica_final.pdf","TE-03"),"TE03.pdf");
  assert.ok(LA.proponerNombre("Anexo muy largo de prueba.PDF","").length<=15);
  assert.ok(/\.pdf$/.test(LA.proponerNombre("Anexo muy largo de prueba.PDF","")));
  var r=await leer("T-129_plantilla_1.3.xlsx");
  assert.deepStrictEqual(LA.nombreDelApartado(paso(r.item,"LA-14")).nombre,"LA14.pdf");
  var ec=LA.nombreDelApartado(paso(r.item,"EC-00"));
  assert.strictEqual(ec.nombre,"");assert.strictEqual(ec.nota,"(lo genera el portal)");
  var p=paso(r.item,"TE-03");p.apartado.nombreArchivo="Propuesta_tecnica_final.pdf";
  var n=LA.nombreDelApartado(p);
  assert.strictEqual(n.nombre,"TE03.pdf");assert.strictEqual(n.valido,false);assert.ok(/27 caracteres/.test(n.nota));
});

prueba("Lista para subir: 40 renglones en orden, con nombre, ligas y pendientes",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx");
  var la14=paso(r.item,"LA-14");liga(la14,"https://drive.google.com/la14");
  LA.marcarDocumento(r.item,"E-002",true,ACTOR,"t");LA.sincronizarListo(la14,ACTOR,"2026-12-22","subir");
  var f=LA.listaParaSubir(r.item);
  assert.strictEqual(f.length,40);
  assert.strictEqual(f[0].clave,"LA-01");assert.strictEqual(f[32].grupo,"Técnico");
  var x=f.filter(function(y){return y.clave==="LA-14";})[0];
  assert.strictEqual(x.listo,true);assert.strictEqual(x.archivo,"LA14.pdf");
  assert.strictEqual(x.ligas[0].url,"https://drive.google.com/la14");
  var la03=f.filter(function(y){return y.clave==="LA-03";})[0];
  assert.deepStrictEqual(la03.faltan,["falta la liga del PDF"]);
  var t=LA.textoListaParaSubir(r.item,f);
  assert.ok(t.indexOf("[✓] LA-14")>=0);assert.ok(t.indexOf("== Técnico ==")>=0);
  assert.ok(t.indexOf("Pendiente: falta la liga del PDF")>=0);
  /* Nada de montos en la lista (solo nombres de documentos). */
  assert.ok(!/\$\s?\d/.test(t));
});

prueba("T-130 (otra plantilla) también se agrupa sin errores",async function(){
  var r=await leer("T-130_plantilla_1.3.xlsx"),st=etapa4(r.item);
  var g=LA.grupos(st);
  assert.ok(g.grupos.length>=1);
  var tot=g.grupos.reduce(function(s,x){return s+(x.sinApartado?0:x.total);},0);
  assert.strictEqual(tot,r.datos.apartados.length);
  assert.strictEqual(LA.listaParaSubir(r.item).length,r.datos.apartados.length);
});

(async function(){
  for(var i=0;i<cola.length;i++){
    try{await cola[i][1]();pasadas++;console.log("  ✓ "+cola[i][0]);}
    catch(e){fallas++;console.log("  ✗ "+cola[i][0]+"\n    "+(e&&e.stack||e));}
  }
  console.log("\n"+pasadas+" pasaron, "+fallas+" fallaron");
  process.exit(fallas?1:0);
})();
