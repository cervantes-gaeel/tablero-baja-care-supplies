/* Pruebas Fase 6a: actualizar una licitación con un Excel nuevo (T-129). */
"use strict";
var path=require("path"),fs=require("fs"),assert=require("assert");
var ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js"),LA=require("../licitaciones-actualizar.js"),V=require("./excel-variantes.js");
function etapasBase(){
  var html=fs.readFileSync(path.join(__dirname,"..","index.html"),"utf8");
  var ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
  return new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
}
var ETAPAS=etapasBase(),pasadas=0,fallas=0,cola=[];
function prueba(n,f){cola.push([n,f]);}
async function leer(fn){
  var wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(__dirname,"datos","T-129_plantilla_1.3.xlsx"));
  if(fn)fn(wb);
  var buf=await wb.xlsx.writeBuffer(),w2=new ExcelJS.Workbook();await w2.xlsx.load(buf);
  var l=LX.leerPlantilla(LX.normalizarLibro(w2));assert.ok(l.ok,(l.errores||[]).join(" | "));return l.datos;
}
function carga(datos,imp,now){
  return LX.armarCarga(datos,{etapasBase:ETAPAS,actor:"sup@bajacs.com",now:now,ahoraLocal:now.slice(0,16),
    archivoBase64:"QQ==",archivo:{nombre:"T-129.xlsx"},importacionId:imp});
}
function paso(item,id){var x=null;item.stages.forEach(function(s){s.steps.forEach(function(p){if(p.id===id)x=p;});});return x;}
function etapaDe(item,id){var x=null;item.stages.forEach(function(s){s.steps.forEach(function(p){if(p.id===id)x=s;});});return x;}
var L="lic-LA-50-GYR-050GYR003-T-129-2026";

prueba("Qué cambia de antes del fallo a después: fechas, documentos, partidas, resultados y contratos",async function(){
  var a=await leer(V.antesDelFallo),b=await leer(),c=LA.queCambia(a,b);
  assert.deepStrictEqual(c.fechasMovidas.map(function(m){return m.evento;}),["APERTURA","FALLO"]);
  assert.deepStrictEqual(c.fechasMovidas[0],{evento:"APERTURA",antes:"2026-08-24T10:00",despues:"2026-11-09T09:30",estado:"CELEBRADA"});
  assert.deepStrictEqual(c.docsNuevos.map(function(d){return d.id;}),["E-043"]);
  assert.deepStrictEqual(c.docsQuitados.map(function(d){return d.id;}),["E-098"]);
  assert.deepStrictEqual(c.docsRenombrados,[{id:"E-042",antes:"Firma de contrato",despues:"Firma del contrato"}]);
  assert.deepStrictEqual(c.partidasQuitadas,[205]);
  assert.deepStrictEqual(c.cantidadesCambiadas,[{partida:13,antes:110,despues:111}]);
  assert.strictEqual(c.resultadosNuevos.length,204);assert.strictEqual(c.contratosNuevos.length,24);
  var r12=c.resultadosNuevos.filter(function(x){return x.partida===12;})[0];
  assert.deepStrictEqual(r12,{partida:12,resultado:"ADJUDICADA",ganador:"MEDICAL ADVANCED SUPPLIES SA DE CV",participamos:true,nuestro:"DESECHADA TECNICA"});
  assert.strictEqual(LA.resumenCorto(c),"2 fechas cambiaron, 1 documento nuevo, 1 documento ya no aparece, 1 partida ya no aparece, 204 resultados nuevos, 24 contratos nuevos");
  var g=LA.grupos(c,function(f){return f?f.slice(8,10)+"/"+f.slice(5,7):"Por definir";});
  assert.strictEqual(g[0].renglones[0],"APERTURA: 24/08 → 09/11");
  assert.ok(g.some(function(x){return /quedan en gris/.test(x.titulo)&&x.renglones[0]==="E-098 · Carta de crédito (ya no se pide)";}));
  /* Sin cambios. */
  var s=LA.queCambia(b,b);assert.strictEqual(s.hayCambios,false);assert.strictEqual(LA.resumenCorto(s),"sin cambios");
  /* Nada de nuestros precios en lo que se compara. */
  assert.ok(!/Nuestro_precio|Precio_unitario_ofertado/.test(JSON.stringify(c)));
});

prueba("Fusión: lo del Excel se actualiza y lo de las personas no se toca",async function(){
  var a=await leer(V.antesDelFallo),b=await leer();
  var viejo=carga(a,"carga-20261001000000-aaaa","2026-10-01T10:00:00.000Z").item;
  var nuevo=carga(b,"carga-20261210000000-bbbb","2026-12-10T10:00:00.000Z").item;
  /* Trabajo de las personas. */
  var e42=paso(viejo,L+"-fallo-x-E-042");
  Object.assign(e42,{done:true,doneBy:"Col",doneByEmail:"col@bajacs.com",doneAt:"2026-10-02",owner:"Gael",
    value:"Firmada en la oficina",comments:[{id:"c1",text:"Ya firmamos",author:"Col"}],
    docs:[{id:"d1",kind:"link",url:"https://drive.google.com/x",title:"Contrato"}],dueDate:"2026-12-20"});
  var la14=paso(viejo,L+"-propuesta-x-LA-14");la14.docsListos={"E-002":{por:"Col"}};la14.done=true;
  var e98=paso(viejo,L+"-fallo-x-E-098");assert.ok(e98,"E-098 en el Excel anterior");e98.comments=[{id:"c2",text:"ojo"}];
  var manual={id:L+"-fallo-manual-1",title:"Llamar al área usuaria",value:"",done:false,origen:"manual"};
  etapaDe(viejo,L+"-fallo-x-E-042").steps.splice(1,0,manual);
  var envia=viejo.stages[2].steps.filter(function(s){return /-enviar-preguntas$/.test(s.id);})[0];
  if(envia){envia.value="Preguntas revisadas por Gael";}
  var c=LA.queCambia(a,b);
  var r=LA.fusionar(viejo,nuevo,c,{ahora:"2026-12-10T10:00:00.000Z"}),it=r.item;
  var n42=paso(it,L+"-fallo-x-E-042");
  assert.strictEqual(n42.title,"Firma del contrato");
  assert.strictEqual(n42.documento.documento,"Firma del contrato");
  ["done","doneBy","doneByEmail","doneAt","owner","value","dueDate"].forEach(function(k){assert.deepStrictEqual(n42[k],e42[k],k);});
  assert.deepStrictEqual(n42.comments,e42.comments);assert.deepStrictEqual(n42.docs,e42.docs);
  assert.ok(paso(it,L+"-fallo-x-E-043"),"E-043 nuevo");
  assert.strictEqual(paso(it,L+"-fallo-x-E-043").done,false);
  var n98=paso(it,L+"-fallo-x-E-098");
  assert.strictEqual(n98.yaNoAparece,true);assert.strictEqual(n98.yaNoApareceDesde,"carga-20261210000000-bbbb");
  assert.deepStrictEqual(n98.comments,[{id:"c2",text:"ojo"}]);
  var st6=etapaDe(it,manual.id);
  assert.strictEqual(st6.steps[1].id,manual.id,"paso a mano en su lugar");
  assert.deepStrictEqual(paso(it,L+"-propuesta-x-LA-14").docsListos,{"E-002":{por:"Col"}});
  assert.strictEqual(paso(it,L+"-propuesta-x-LA-14").done,true);
  if(envia)assert.strictEqual(paso(it,envia.id).value,"Preguntas revisadas por Gael");
  /* Raíz. */
  assert.strictEqual(it.excel.importacionId,"carga-20261210000000-bbbb");
  assert.strictEqual(it.excel.primeraCarga,"2026-10-01T10:00:00.000Z");
  assert.deepStrictEqual(it.excel.historialFechas.APERTURA,[{antes:"2026-08-24T10:00",despues:"2026-11-09T09:30",
    importacionId:"carga-20261210000000-bbbb",en:"2026-12-10T10:00:00.000Z"}]);
  assert.strictEqual(it.aperturaAt,"2026-11-09T09:30");
  assert.strictEqual(it.currentStageId,nuevo.currentStageId);
  assert.strictEqual(r.conteo.nuevos,1);assert.strictEqual(r.conteo.yaNoAparecen,1);
  assert.ok(r.conteo.actualizados>=1);
  /* Mismo número de pasos + 1 nuevo + el manual. */
  var total=function(x){return x.stages.reduce(function(n,s){return n+s.steps.length;},0);};
  assert.strictEqual(total(it),total(viejo)+1);
  /* Volver a aplicar el mismo Excel no cambia nada más. */
  var r2=LA.fusionar(it,nuevo,LA.queCambia(b,b),{ahora:"2026-12-11T10:00:00.000Z"});
  assert.strictEqual(r2.conteo.nuevos,0);assert.strictEqual(r2.conteo.actualizados,0);assert.strictEqual(r2.conteo.yaNoAparecen,0);
  assert.strictEqual(paso(r2.item,L+"-fallo-x-E-098").yaNoAparece,true);
  assert.strictEqual(r2.item.excel.historialFechas.APERTURA.length,1);
});

prueba("Un documento que regresa en un Excel posterior pierde el gris",async function(){
  var a=await leer(V.antesDelFallo),b=await leer();
  var viejo=carga(a,"carga-1","2026-10-01T10:00:00.000Z").item,nuevo=carga(b,"carga-2","2026-12-10T10:00:00.000Z").item;
  var it=LA.fusionar(viejo,nuevo,LA.queCambia(a,b),{}).item;
  var otra=carga(a,"carga-3","2026-12-15T10:00:00.000Z").item;
  var r=LA.fusionar(it,otra,LA.queCambia(b,a),{});
  assert.strictEqual(paso(r.item,L+"-fallo-x-E-098").yaNoAparece,undefined);
  assert.strictEqual(r.conteo.regresan,1);
  assert.strictEqual(paso(r.item,L+"-fallo-x-E-043").yaNoAparece,true);
  assert.strictEqual(r.item.excel.historialFechas.APERTURA.length,2);
});

prueba("Una fecha de vencimiento copiada de la fecha vieja se libera; una puesta a mano se queda",async function(){
  var a=await leer(V.antesDelFallo),b=await leer();
  var viejo=carga(a,"carga-1","2026-10-01T10:00:00.000Z").item,nuevo=carga(b,"carga-2","2026-12-10T10:00:00.000Z").item;
  var x=viejo.stages[4].steps[0],y=viejo.stages[4].steps[1];
  x.dueDate="2026-08-24";y.dueDate="2026-11-20";
  var it=LA.fusionar(viejo,nuevo,LA.queCambia(a,b),{}).item;
  assert.strictEqual(paso(it,x.id).dueDate,"");assert.strictEqual(paso(it,y.id).dueDate,"2026-11-20");
});

prueba("Precios: lo capturado en el portal manda; el Excel llena huecos; IVA del portal se queda",function(){
  var viejo={licitacionId:L,partidas:{"12":{precioUnitario:1000,origen:"portal"},"13":{precioUnitario:2000,origen:"excel"}},
    tasaIva:0.16,tasaIvaOrigen:"portal",nuestroPrecioFallo:{"12":900},creadoEn:"a"};
  var nuevo={licitacionId:L,partidas:{"12":{precioUnitario:1,origen:"excel"},"13":{precioUnitario:2500,origen:"excel"},
    "185":{precioUnitario:3000,origen:"excel"}},tasaIva:0.08,tasaIvaOrigen:"excel",nuestroPrecioFallo:{"13":2400},actualizadoEn:"b"};
  var r=LA.fusionarPrecios(viejo,nuevo,0.08);
  assert.strictEqual(r.partidas["12"].precioUnitario,1000);assert.strictEqual(r.partidas["13"].precioUnitario,2500);
  assert.strictEqual(r.partidas["185"].precioUnitario,3000);
  assert.strictEqual(r.tasaIva,0.16);assert.strictEqual(r.tasaIvaOrigen,"portal");
  assert.deepStrictEqual(r.nuestroPrecioFallo,{"12":900,"13":2400});
  /* Doc viejo de la migración (tasaIva null) toma la del Excel o la de la empresa. */
  var m=LA.fusionarPrecios({licitacionId:L,partidas:{},tasaIva:null,migracionFase0:true},{licitacionId:L,partidas:{},tasaIva:0.08,tasaIvaOrigen:"configuracion"},0.08);
  assert.strictEqual(m.tasaIva,0.08);assert.ok(!("migracionFase0" in m));
  assert.deepStrictEqual(LA.bloquesSobrantes(["partidas-01","partidas-02","partidas-03"],["partidas-01","partidas-02"]),["partidas-03"]);
});

prueba("Hojas guardadas en datosExcel se leen igual que el Excel (solo la última importación)",function(){
  var bloques=[{hoja:"fechas",parte:1,partes:1,importacionId:"i2",filas:[{Evento:"A"}]},
    {hoja:"fechas",parte:1,partes:1,importacionId:"i1",filas:[{Evento:"viejo"}]},
    {hoja:"licitacion",parte:1,partes:1,importacionId:"i2",filas:[{campos:{Numero_procedimiento:"X"}}]},
    {hoja:"partidas",parte:2,partes:2,importacionId:"i2",filas:[{Partida:2}]},
    {hoja:"partidas",parte:1,partes:2,importacionId:"i2",filas:[{Partida:1}]}];
  var d=LA.datosDeBloques(bloques,"i2");
  assert.deepStrictEqual(d.fechas,[{Evento:"A"}]);assert.deepStrictEqual(d.partidas.map(function(p){return p.Partida;}),[1,2]);
  assert.strictEqual(d.licitacion.Numero_procedimiento,"X");
  assert.deepStrictEqual(LA.datosDeBloques(bloques,"no-existe").fechas,[{Evento:"A"}]);
});

(async function(){
  for(var i=0;i<cola.length;i++){
    try{await cola[i][1]();pasadas++;console.log("  ✓ "+cola[i][0]);}
    catch(e){fallas++;console.log("  ✗ "+cola[i][0]+"\n    "+(e&&e.stack||e));}
  }
  console.log("\n"+pasadas+" pasaron, "+fallas+" fallaron");
  process.exit(fallas?1:0);
})();
