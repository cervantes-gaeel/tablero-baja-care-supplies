/* Pruebas Fase 6b: resultado, contratos, cuidado, documentos, historial. */
"use strict";
var path=require("path"),fs=require("fs"),assert=require("assert"),ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js"),LC=require("../licitaciones-consulta.js"),LA=require("../licitaciones-actualizar.js"),V=require("./excel-variantes.js");
var html=fs.readFileSync(path.join(__dirname,"..","index.html"),"utf8"),ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
var ETAPAS=new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
var ok=0,mal=0,cola=[];function prueba(n,f){cola.push([n,f]);}
async function leer(n,fn){var wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(__dirname,"datos",n+"_plantilla_1.3.xlsx"));
  if(fn)fn(wb);var b=await wb.xlsx.writeBuffer(),w=new ExcelJS.Workbook();await w.xlsx.load(b);
  var l=LX.leerPlantilla(LX.normalizarLibro(w));assert.ok(l.ok,(l.errores||[]).join());return l.datos;}
/* Montos INVENTADOS: ganamos la partida 12 y firmamos un contrato. */
function ganando(wb){
  V.poner(wb.getWorksheet("Resultado_partidas"),V.buscarFila(wb.getWorksheet("Resultado_partidas"),"Partida",12),
    {Nuestro_resultado:"ADJUDICADA",Licitante_ganador:"BAJA CARE",Precio_unitario:9191,Importe_sin_IVA:110292,Nuestro_precio_unitario:9191,Motivo:"Ganamos con $9,191.00 por pieza"});
  V.copiarFila(wb.getWorksheet("Contratos_adjudicados"),2,{Licitante:"BAJA CARE",Numero_contrato:"NUESTRO-1",Importe_sin_IVA:110292,Es_nuestro:"SI"});
}
prueba("T-129 y T-130: conteos del fallo y estado que se propone",async function(){
  var a=LC.resumenResultado((await leer("T-129")).resultados);
  assert.deepStrictEqual([a.total,a.adjudicadas,a.desiertas,a.canceladas,a.participamos,a.ganadas,a.noGanadas],[204,83,121,0,6,0,6]);
  assert.strictEqual(LC.estadoSugerido(a),"Perdida");
  var b=LC.resumenResultado((await leer("T-130")).resultados);
  assert.deepStrictEqual([b.adjudicadas,b.desiertas,b.canceladas,b.participamos],[23,14,2,0]);
  assert.strictEqual(LC.estadoSugerido(b),"Descartada");assert.strictEqual(LC.estadoSugerido(LC.resumenResultado([])),"");
  var g=LC.resumenResultado((await leer("T-129",ganando)).resultados);
  assert.deepStrictEqual([g.ganadas,g.partidasGanadas,LC.estadoSugerido(g)],[1,[12],"Ganada"]);
});
prueba("Si ganamos, NINGÚN monto nuestro queda en lo que lee el Colaborador",async function(){
  var d=await leer("T-129",ganando);
  var c=LX.armarCarga(d,{etapasBase:ETAPAS,actor:"s@x.com",now:"2026-12-23T00:00:00Z",archivoBase64:"QQ==",archivo:{}});
  c.docs.extra.concat([{path:"raiz",data:c.item}]).forEach(function(x){
    if(x.kind==="precios")return;
    assert.ok(!/9191|9,191|110292|110,292/.test(JSON.stringify(x.data)),"monto nuestro en "+x.path);
    if(x.kind==="importacion")assert.ok(!("sumaContratos" in x.data.resumen),"suma de contratos");
  });
  var pr=c.docs.extra.filter(function(x){return x.kind==="precios";})[0].data;
  assert.deepStrictEqual(pr.reservados.resultados["12"],{precioUnitario:9191,importe:110292});
  assert.strictEqual(pr.reservados.contratos["NUESTRO-1"],110292);
  /* Supervisor lo ve completo. */
  var pub=LC.protegerMontos(d),v=LC.conReservados(pub,pr.reservados);
  var r=v.resultados.filter(function(x){return x.Partida===12;})[0];
  assert.strictEqual(r.Precio_unitario,9191);assert.strictEqual(r.Motivo,"Ganamos con $9,191.00 por pieza");
  assert.strictEqual(LC.resumenContratos(v.contratos).sumaNuestros,110292);
  assert.strictEqual(d.resultados.filter(function(x){return x.Partida===12;})[0].Precio_unitario,9191,"no cambia lo original");
  /* Montos de otros (públicos en el fallo) se quedan. */
  assert.strictEqual(pub.resultados.filter(function(x){return x.Partida===13;})[0].Precio_unitario,52300);
});
prueba("Un precio nuestro escrito por la IA dentro de una nota no se guarda donde lo lee el equipo",async function(){
  var d=await leer("T-129",function(wb){ganando(wb);
    var w=wb.getWorksheet("Riesgos_Dudas");V.poner(w,2,{Descripcion:"Nuestro precio fue 9,191.00 (o 9191) y el importe $110,292; otro ofertó $75,000. Folio 19191 y 9,191,000"});});
  var c=LX.armarCarga(d,{etapasBase:ETAPAS,actor:"s@x.com",now:"2026-12-23T00:00:00Z",archivoBase64:"QQ==",archivo:{}});
  var R=LC.RESERVADO,esperado="Nuestro precio fue "+R+" (o "+R+") y el importe "+R+"; otro ofertó $75,000. Folio 19191 y 9,191,000";
  var paso=c.item.stages[1].steps.filter(function(s){return s.origenRef==="R-001";})[0];
  assert.strictEqual(paso.title.replace(/\s+/g," "),("Revisar: "+esperado).replace(/\s+/g," "));
  var b=c.docs.extra.filter(function(x){return x.data.hoja==="riesgos";})[0].data.filas[0];
  assert.strictEqual(b.Descripcion.replace(/\s+/g," "),esperado);
  /* Aunque el precio no esté en Partidas, "Nuestro precio ($X)" se oculta. */
  var n=await leer("T-129"),on=LC.ocultarEnTextos(n);
  assert(JSON.stringify(n.riesgos).includes("$61,234")&&!JSON.stringify(on).includes("61,234"));
  assert(JSON.stringify(on.riesgos).includes("($75,000)"),"el precio público de otro se conserva");
  /* Sin montos nuestros no toca nada (mismo objeto). */
  var t=await leer("T-130");assert.strictEqual(LC.ocultarEnTextos(t),t);
  /* No confunde años, claves ni cantidades. */
  var q=LC.ocultador({},{partidas:{1:{precioUnitario:2026},2:{precioUnitario:250},3:{precioUnitario:1234.5}}});
  assert.strictEqual(q("Año 2026, 250 piezas, motivo 250, RS 1234C2026, $250 y 1,234.50"),"Año 2026, 250 piezas, motivo 250, RS 1234C2026, "+R+" y "+R);
});
prueba("Categorías y claves del Excel con nombre legible",async function(){
  var g=LC.gruposDocumentos([{Categoria:"CAMBIO_FECHA"},{Categoria:"Modifica_bases"},{Categoria:"OSD"},{Categoria:""},{Categoria:"OTRO"},{Categoria:"ACTA_DE_VISITA"}]).map(function(x){return x.nombre;});
  assert.deepStrictEqual(g,["Cambios de fecha","Cambios a las bases","Ronda de descuentos (OSD)","Otros","Acta de visita"]);
  assert.strictEqual(LC.frase("NOTA_OSD"),"Nota OSD");
});
prueba("Actualizar: comparar protegido contra protegido no inventa cambios; precios lleva lo reservado",async function(){
  var d=await leer("T-129",ganando),p=LC.protegerMontos(d),pub=Object.assign({},d,{resultados:p.resultados,contratos:p.contratos});
  assert.strictEqual(LA.queCambia(pub,pub).hayCambios,false);
  var f=LA.fusionarPrecios({licitacionId:"x",partidas:{},reservados:{resultados:{"1":{importe:5}}}},{licitacionId:"x",partidas:{},reservados:p.reservados});
  assert.deepStrictEqual(f.reservados,p.reservados);
});
prueba("Palabras: resultado, nuestro resultado y montos dentro de textos",function(){
  assert.strictEqual(LC.nombreNuestro({Participamos:true,Nuestro_resultado:"DESECHADA TECNICA"}),"Nos descalificaron en lo técnico");
  assert.strictEqual(LC.nombreNuestro({Participamos:true,Nuestro_resultado:"DESECHADA TÉCNICA"}),"Nos descalificaron en lo técnico");
  assert.strictEqual(LC.nombreNuestro({Participamos:false,Nuestro_resultado:"ADJUDICADA"}),"No participamos");
  assert.strictEqual(LC.nombreResultado("DESIERTA"),"Desierta");assert.strictEqual(LC.nombreResultado(null),"Sin resultado");
  assert.strictEqual(LC.sinMontos("Ofertó $75,000.00 y luego 80,000 pesos; numeral 1.12.2"),"Ofertó "+LC.RESERVADO+" y luego "+LC.RESERVADO+"; numeral 1.12.2");
});
prueba("Ganada sigue activa hasta cerrarla; Perdida y Descartada pasan a Terminadas",function(){
  assert.strictEqual(LC.terminada({estado:"Ganada"}),false);assert.strictEqual(LC.terminada({estado:"Ganada",terminada:true}),true);
  assert.strictEqual(LC.terminada({estado:"Perdida"}),true);assert.strictEqual(LC.terminada({estado:"Descartada"}),true);
  assert.strictEqual(LC.terminada({estado:"Presentada",terminada:true}),false);
});
prueba("Cuidado, documentos, contratos e historial en orden",async function(){
  var d=await leer("T-129"),g=LC.gruposCuidado(d.riesgos);
  assert.deepStrictEqual(g.map(function(x){return x.tipo+":"+x.puntos.length;}),["DESECHAMIENTO:10","RIESGO:4","DUDA:1","OBSERVACION:5"]);
  assert.strictEqual(g[0].puntos[9].Prioridad,"MEDIA");
  assert.strictEqual(LC.gruposDocumentos(d.documentosFuente).reduce(function(n,x){return n+x.docs.length;},0),32);
  var c=LC.resumenContratos(d.contratos);assert.deepStrictEqual([c.total,c.suma,c.nuestros],[24,190934580.53,0]);
  assert.strictEqual(LC.ordenContratos([{Licitante:"A",Importe_sin_IVA:9},{Licitante:"B",Es_nuestro:true}])[0].Licitante,"B");
  var h=LC.historial([{tipo:"primera carga",cargadoEn:"2026-12-01",cargadoPor:"a"},{tipo:"actualización",cargadoEn:"2026-12-20",cambios:{resumen:"1 fecha cambió"}}],
    {OSD:[{antes:"a",despues:"b",en:"2026-12-21"}]});
  assert.deepStrictEqual(h.map(function(x){return x.tipo;}),["fecha","excel","excel"]);assert.strictEqual(h[1].detalle,"1 fecha cambió");
});
(async function(){for(var i=0;i<cola.length;i++){try{await cola[i][1]();ok++;console.log("  ✓ "+cola[i][0]);}
  catch(e){mal++;console.log("  ✗ "+cola[i][0]+"\n    "+(e&&e.stack||e));}}
  console.log("\n"+ok+" pasaron, "+mal+" fallaron");process.exit(mal?1:0);})();
