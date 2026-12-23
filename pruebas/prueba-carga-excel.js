/* Pruebas Fase 1: cargar Excel de la IA (plantilla v1.3).
   Uso:  cd pruebas && npm install && npm test
   Los Excel de pruebas/datos son la T-129 y T-130 SIN nuestros precios
   (el repositorio es público). Los precios se inyectan aquí en memoria
   para probar que se separan a preciosLicitaciones. */
"use strict";
var path=require("path");
var assert=require("assert");
var ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js");
var F0=require("../licitaciones-fase0.js");

/* Mismas 6 etapas base que index.html (LICITACION_DEFAULT_STAGES). Se leen
   del propio index.html para no copiar a mano y detectar desajustes. */
var fs=require("fs");
function etapasBaseDesdeIndex(){
  var html=fs.readFileSync(path.join(__dirname,"..","index.html"),"utf8");
  var ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
  var fin=html.indexOf("];",ini);
  var codigo=html.slice(ini,fin+2).replace("var LICITACION_DEFAULT_STAGES=","return ");
  return new Function(codigo)();
}
var ETAPAS=etapasBaseDesdeIndex();

var pasadas=0,fallas=0,cola=[];
function prueba(nombre,fn){cola.push([nombre,fn]);}
async function correr(){
  for(var i=0;i<cola.length;i++){
    try{await cola[i][1]();pasadas++;console.log("  ✓ "+cola[i][0]);}
    catch(e){fallas++;console.log("  ✗ "+cola[i][0]+"\n      "+(e&&e.stack||e));}
  }
  console.log("\n"+pasadas+" pasaron, "+fallas+" fallaron");
  process.exit(fallas?1:0);
}
async function abrir(nombre,modificar){
  var wb=new ExcelJS.Workbook();
  await wb.xlsx.readFile(path.join(__dirname,"datos",nombre));
  if(modificar)modificar(wb);
  /* Ida y vuelta por buffer: igual que en el navegador (archivo -> load). */
  var buf=await wb.xlsx.writeBuffer();
  var wb2=new ExcelJS.Workbook();await wb2.xlsx.load(buf);
  return LX.normalizarLibro(wb2);
}
function col(ws,nombre){
  var c=0;ws.getRow(1).eachCell(function(cell,n){if(cell.value===nombre)c=n;});
  if(!c)throw new Error("No hay columna "+nombre);return c;
}
var crypto=require("crypto");
function sha(b){return crypto.createHash("sha256").update(b).digest("hex");}
function archivoDe(nombre){
  var bytes=fs.readFileSync(path.join(__dirname,"datos",nombre));
  return {bytes:bytes,archivo:{nombre:nombre,tamano:bytes.length,sha256:sha(bytes)},
    base64:LX.base64DesdeBytes(new Uint8Array(bytes))};
}
var T129=archivoDe("T-129_plantilla_1.3.xlsx");
function cargar(lectura,extra){
  var carga=LX.armarCarga(lectura.datos,Object.assign({etapasBase:ETAPAS,
    actor:"prueba@bajacs.com",actorNombre:"Prueba",now:"2026-12-21T18:00:00.000Z",
    ahoraLocal:"2026-12-21T10:00",importacionId:"carga-prueba",
    archivo:T129.archivo,archivoBase64:T129.base64,noEncontrados:lectura.noEncontrados},extra||{}));
  var docs=LX.documentosFirestore(carga,F0.planMigration,F0.licitacionResumen,
    {actor:"prueba@bajacs.com",now:"2026-12-21T18:00:00.000Z"});
  return {carga:carga,docs:docs};
}
var ID_OK=/^[A-Za-z0-9_-]+$/;

prueba("T-129: totales de la pantalla de revisión",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  assert.strictEqual(l.ok,true,(l.errores||[]).join(" | "));
  var r=l.resumen;
  assert.strictEqual(r.numero,"LA-50-GYR-050GYR003-T-129-2026");
  assert.strictEqual(r.fechas,11);
  assert.strictEqual(r.partidas,204);assert.strictEqual(r.renglones,268);
  assert.strictEqual(r.participamos,6);
  assert.deepStrictEqual(r.partidasParticipamos,[12,13,185,186,189,190]);
  assert.strictEqual(r.entregables,47);assert.strictEqual(r.descalifican,30);
  assert.strictEqual(r.apartados,40);assert.strictEqual(r.puntosCuidado,20);
  assert.strictEqual(r.contratos,24);assert.strictEqual(r.sumaContratos,190934580.53);
  assert.strictEqual(r.resultados.ADJUDICADA,83);assert.strictEqual(r.resultados.DESIERTA,121);
  assert.strictEqual(r.sinApartado,2);
  var frase=LX.resumenEnFrases(r)[0];
  assert.ok(/^Licitación LA-50-GYR-050GYR003-T-129-2026 del IMSS\. 11 fechas clave, 204 partidas/.test(frase),frase);
  assert.strictEqual(l.noEncontrados.length,13);
});

prueba("T-130: totales de la pantalla de revisión",async function(){
  var l=LX.leerPlantilla(await abrir("T-130_plantilla_1.3.xlsx"));
  assert.strictEqual(l.ok,true,(l.errores||[]).join(" | "));
  var r=l.resumen;
  assert.strictEqual(r.fechas,15);assert.strictEqual(r.partidas,39);assert.strictEqual(r.renglones,52);
  assert.strictEqual(r.participamos,0);assert.strictEqual(r.entregables,49);
  assert.strictEqual(r.descalifican,30);assert.strictEqual(r.apartados,40);
  assert.strictEqual(r.puntosCuidado,20);assert.strictEqual(r.contratos,9);
  assert.strictEqual(r.sumaContratos,88302268);
  assert.strictEqual(r.resultados.ADJUDICADA,23);assert.strictEqual(r.resultados.DESIERTA,14);
  assert.strictEqual(r.resultados.CANCELADA,2);
});

prueba("T-129: 6 etapas, 40 apartados en 3 grupos + 2 sin apartado, 8 pasos de descalificación",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var c=cargar(l).carga;
  assert.strictEqual(c.item.stages.length,6);
  var prop=c.item.stages[3];
  var apartados=prop.steps.filter(function(s){return s.origenHoja==="Requerimientos_ComprasMX";});
  assert.strictEqual(apartados.length,40);
  var grupos={};apartados.forEach(function(s){grupos[s.grupo]=(grupos[s.grupo]||0)+1;});
  assert.strictEqual(grupos["Legal-administrativo"],32);
  assert.strictEqual(grupos["Técnico"],6);
  var sin=prop.steps.filter(function(s){return /^Sin apartado/.test(s.grupo||"");});
  assert.strictEqual(sin.length,2);
  var te03=apartados.filter(function(s){return s.origenRef==="TE-03";})[0];
  assert.deepStrictEqual(te03.apartado.documentos.map(function(d){return d.id;}),
    ["E-031","E-032","E-033","E-034"]);
  var la14=apartados.filter(function(s){return s.origenRef==="LA-14";})[0];
  var la03=apartados.filter(function(s){return s.origenRef==="LA-03";})[0];
  assert.ok(la14.apartado.documentos.some(function(d){return d.id==="E-002";}));
  assert.ok(la03.apartado.documentos.some(function(d){return d.id==="E-002";}),
    "un mismo escrito aparece en dos apartados");
  var riesgos=c.item.stages[1].steps.filter(function(s){return s.origen==="excel";});
  assert.strictEqual(riesgos.length,8);
  var juntas=c.item.stages[2].steps.filter(function(s){return s.origenHoja==="Fechas";});
  assert.strictEqual(juntas.length,4);
  assert.strictEqual(juntas[0].title,"Revisar el acta de la junta del 23/09");
  /* Documentos que no van en la propuesta van a su etapa (3, 5, 6). */
  assert.ok(c.item.stages[2].steps.some(function(s){return s.origenRef==="E-001";}));
  assert.ok(c.item.stages[4].steps.some(function(s){return s.origenRef==="E-041";}));
  assert.strictEqual(c.item.stages[5].steps.filter(function(s){return s.origenHoja==="Entregables";}).length,6);
  /* Etapa 1 llena con la hoja Licitacion. */
  var reg=c.item.stages[0].steps[0];
  assert.strictEqual(reg.done,true);
  assert.ok(/T-129/.test(reg.value));
  assert.strictEqual(c.item.estado,"Participar");
  assert.strictEqual(c.item.juntaAt,"2026-09-23T15:00");
  assert.strictEqual(c.item.aperturaAt,"2026-11-09T09:30");
  assert.strictEqual(c.item.excel.zonaHoraria,"America/Tijuana");
  assert.strictEqual(c.item.excel.tasaIvaOferta,0.08);
  /* Hoy 21/12/2026: ya pasó el fallo -> etapa 6. */
  assert.strictEqual(c.item.currentStageId,c.item.stages[5].id);
});

prueba("IDs válidos para el portal y sin repetir",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var c=cargar(l).carga,vistos={};
  assert.ok(ID_OK.test(c.item.id));
  c.item.stages.forEach(function(st){
    assert.ok(ID_OK.test(st.id),st.id);
    st.steps.forEach(function(s){
      assert.ok(ID_OK.test(s.id),s.id);
      assert.ok(!vistos[s.id],"repetido "+s.id);vistos[s.id]=true;
      assert.ok(s.title.length<=240&&s.field.length<=240&&s.value.length<=2000);
    });
  });
});

prueba("Registros Firestore: un solo lote, tamaños seguros, ida y vuelta",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var r=cargar(l),docs=r.docs;
  assert.ok(docs.length<=450,"lote "+docs.length);
  var porTipo={};docs.forEach(function(d){porTipo[d.kind]=(porTipo[d.kind]||0)+1;});
  assert.strictEqual(porTipo.licitacion,1);assert.strictEqual(porTipo.etapa,6);
  assert.strictEqual(porTipo.precios,1);assert.strictEqual(porTipo.importacion,1);
  assert.strictEqual(porTipo.historial,1);assert.strictEqual(porTipo.excelOriginal,1);
  docs.forEach(function(d){
    assert.ok(F0.byteLength(d.data)<900*1024,d.path);
    assert.ok(!/migracionFase0/.test(JSON.stringify(d.data)),"sin marcas de migración: "+d.path);
    assert.ok(/^(licitaciones\/lic-[A-Za-z0-9_-]+(\/(etapas|pasos|datosExcel|importaciones|historial|excelOriginal)\/[A-Za-z0-9_-]+)?|preciosLicitaciones\/lic-[A-Za-z0-9_-]+)$/.test(d.path),d.path);
  });
  /* Ida y vuelta: lo que se guarda se reconstruye igual. */
  var rec={licitaciones:[],etapas:[],pasos:[],comentarios:[],adjuntos:[]};
  docs.forEach(function(d){
    var m={licitacion:"licitaciones",etapa:"etapas",paso:"pasos"}[d.kind];
    if(m){var x=JSON.parse(JSON.stringify(d.data));x.id=d.path.split("/").pop();rec[m].push(x);}
  });
  var back=F0.reconstruct(rec)[0];
  assert.strictEqual(back.id,r.carga.item.id);
  assert.strictEqual(back.currentStageId,r.carga.item.currentStageId);
  assert.deepStrictEqual(back.stages.map(function(s){return s.steps.length;}),
    r.carga.item.stages.map(function(s){return s.steps.length;}));
  var root=docs.filter(function(d){return d.kind==="licitacion";})[0].data;
  assert.strictEqual(root.resumen.pasos,
    r.carga.item.stages.reduce(function(n,s){return n+s.steps.length;},0));
  console.log("      T-129 = "+docs.length+" escrituras ("+JSON.stringify(porTipo)+")");
});

prueba("La primera edición no reescribe todo: reconstruir y volver a armar da los mismos registros",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var docs=cargar(l).docs;
  var rec={licitaciones:[],etapas:[],pasos:[],comentarios:[],adjuntos:[]},hashes={};
  docs.forEach(function(d){
    var m={licitacion:"licitaciones",etapa:"etapas",paso:"pasos"}[d.kind];
    if(!m)return;
    var x=JSON.parse(JSON.stringify(d.data));x.id=d.path.split("/").pop();rec[m].push(x);
    hashes[d.path]=F0.docHash(x);
  });
  var item=F0.reconstruct(rec)[0];
  var plan=F0.planMigration({licitaciones:[item],activity:[]},{actor:"otra@bajacs.com"});
  var distintos=plan.docs.filter(function(d){
    return (d.kind==="etapa"||d.kind==="paso")&&F0.docHash(d.data)!==hashes[d.path];});
  assert.strictEqual(distintos.length,0,distintos.slice(0,3).map(function(d){return d.path;}).join(", "));
});

prueba("El Excel original se guarda byte por byte, en el mismo lote y solo en excelOriginal",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var r=cargar(l),docs=r.docs;
  var partes=docs.filter(function(d){return d.kind==="excelOriginal";}).map(function(d){return d.data;});
  assert.ok(partes.length>=1);
  var bytes=LX.unirExcelOriginal(partes.slice().reverse());
  assert.strictEqual(Buffer.compare(Buffer.from(bytes),T129.bytes),0,"byte por byte");
  assert.strictEqual(sha(Buffer.from(bytes)),T129.archivo.sha256);
  partes.forEach(function(p){
    assert.ok(p.contenidoBase64.length<=600000);
    assert.strictEqual(p.cargadoPor,"prueba@bajacs.com");
    assert.strictEqual(p.licitacionId,r.carga.licId);
  });
  /* El contenido del archivo solo vive en excelOriginal. */
  docs.forEach(function(d){
    if(d.kind!=="excelOriginal")assert.ok(JSON.stringify(d.data).indexOf("contenidoBase64")<0,d.path);
  });
  var root=docs.filter(function(d){return d.kind==="licitacion";})[0].data;
  assert.strictEqual(root.excel.archivoOriginal.sha256,T129.archivo.sha256);
  assert.strictEqual(root.excel.archivoOriginal.partes,partes.length);
  assert.strictEqual(root.excel.importacionId,"carga-prueba");
});

prueba("Excel original grande se parte en varias piezas y se une igual",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var grande=crypto.randomBytes(1500000);
  var docs=cargar(l,{archivo:{nombre:"grande.xlsx",tamano:grande.length,sha256:sha(grande)},
    archivoBase64:LX.base64DesdeBytes(new Uint8Array(grande))}).docs;
  var partes=docs.filter(function(d){return d.kind==="excelOriginal";}).map(function(d){return d.data;});
  assert.strictEqual(partes.length,4);
  assert.deepStrictEqual(partes.map(function(p){return p.id;}),
    ["carga-prueba-01","carga-prueba-02","carga-prueba-03","carga-prueba-04"]);
  assert.strictEqual(Buffer.compare(Buffer.from(LX.unirExcelOriginal(partes)),grande),0);
  assert.throws(function(){LX.unirExcelOriginal(partes.slice(1));},/incompleto/);
  docs.forEach(function(d){assert.ok(F0.byteLength(d.data)<900*1024,d.path);});
});

prueba("Sin Excel original no se arma nada",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  assert.throws(function(){cargar(l,{archivoBase64:""});},/Falta el Excel original/);
});

prueba("Bloques de datosExcel con forma fija y máx. 1000 filas",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  /* 2,500 renglones de partidas: deben salir al menos 3 bloques. */
  var base=l.datos.partidas[0],muchas=[];
  for(var i=0;i<2500;i++){var x=Object.assign({},base);x.Renglon=i+1;x.Descripcion="x";muchas.push(x);}
  l.datos.partidas=muchas;
  var docs=cargar(l).docs.filter(function(d){return d.kind==="datosExcel";});
  var llaves=["actualizadoEn","actualizadoPor","filas","hoja","id","importacionId",
    "licitacionId","parte","partes","versionPlantilla"];
  docs.forEach(function(d){
    assert.deepStrictEqual(Object.keys(d.data).sort(),llaves,d.path);
    assert.ok(d.data.filas.length<=1000,d.path);
    assert.ok(LX.HOJAS_DATOS.indexOf(d.data.hoja)>=0);
    assert.ok(/^[A-Za-z]+-[0-9]{2}$/.test(d.data.id)&&d.path.endsWith("/"+d.data.id));
    assert.ok(d.data.parte>=1&&d.data.parte<=d.data.partes&&d.data.partes<=20);
  });
  assert.ok(docs.filter(function(d){return d.data.hoja==="partidas";}).length>=3);
});

prueba("Nuestros precios nunca van a datosExcel (Colaborador no los ve)",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    var ws=wb.getWorksheet("Partidas"),cP=col(ws,"Partida"),cPr=col(ws,"Precio_unitario_ofertado");
    /* Precios INVENTADOS: el repositorio es público. */
    var precios={12:1111,13:2222,185:3333,186:4444,189:5555,190:6666};
    for(var r=2;r<=ws.rowCount;r++){var p=ws.getRow(r).getCell(cP).value;
      if(precios[p])ws.getRow(r).getCell(cPr).value=precios[p];}
    var wr=wb.getWorksheet("Resultado_partidas");
    var c1=col(wr,"Partida"),c2=col(wr,"Nuestro_precio_unitario");
    for(var k=2;k<=wr.rowCount;k++)if(wr.getRow(k).getCell(c1).value===185)wr.getRow(k).getCell(c2).value=3333;
  }));
  var docs=cargar(l).docs;
  docs.filter(function(d){return d.kind==="datosExcel";}).forEach(function(d){
    var s=JSON.stringify(d.data);
    assert.ok(s.indexOf("Precio_unitario_ofertado")<0,d.path);
    assert.ok(s.indexOf("Nuestro_precio_unitario")<0,d.path);
  });
  var pr=docs.filter(function(d){return d.kind==="precios";})[0].data;
  assert.strictEqual(pr.partidas["185"].precioUnitario,3333);
  assert.strictEqual(Object.keys(pr.partidas).length,6);
  assert.strictEqual(pr.nuestroPrecioFallo["185"],3333);
  assert.strictEqual(pr.tasaIva,0.08);assert.strictEqual(pr.tasaIvaOrigen,"excel");
});

prueba("Sin Tasa_IVA_oferta usa el IVA de la empresa (8%)",async function(){
  var l=LX.leerPlantilla(await abrir("T-130_plantilla_1.3.xlsx",function(wb){
    var ws=wb.getWorksheet("Licitacion");
    ws.eachRow(function(row){if(row.getCell(1).value==="Tasa_IVA_oferta")row.getCell(2).value=null;});
  }));
  var pr=cargar(l).docs.filter(function(d){return d.kind==="precios";})[0].data;
  assert.strictEqual(pr.tasaIva,0.08);assert.strictEqual(pr.tasaIvaOrigen,"configuracion");
});

prueba("Plantilla 1.2 se rechaza con el mensaje de versión",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    wb.getWorksheet("LEEME").getCell("A2").value="Versión de plantilla: 1.2";
  }));
  assert.strictEqual(l.ok,false);
  assert.strictEqual(l.errores[0],"Este Excel es de otra versión de la plantilla. Pídele a la IA que use la versión 1.3.");
});

prueba("Un 7.1 que Excel volvió fecha se guarda como 7.1",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    var ws=wb.getWorksheet("Requerimientos_ComprasMX");
    ws.getRow(2).getCell(col(ws,"Num")).value=new Date(Date.UTC(2026,0,7));
  }));
  assert.strictEqual(l.ok,true);
  assert.strictEqual(l.datos.apartados[0].Num,"7.1");
});

prueba("Filas de ejemplo se avisan y no se cargan",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    var ws=wb.getWorksheet("Entregables");
    ws.getRow(3).getCell(col(ws,"Documento")).value="Escrito (EJEMPLO, bórralo)";
  }));
  assert.strictEqual(l.ok,false);
  assert.ok(/filas de ejemplo \(Entregables fila 3\)/.test(l.errores[0]),l.errores[0]);
});

prueba("Hoja obligatoria faltante y columnas leídas por nombre",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    wb.removeWorksheet(wb.getWorksheet("Riesgos_Dudas").id);
  }));
  assert.strictEqual(l.ok,false);
  assert.ok(/faltan estas hojas: Riesgos_Dudas/.test(l.errores[0]));
  /* Columnas en otro orden: se leen igual por el encabezado. */
  var l2=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx",function(wb){
    var ws=wb.getWorksheet("Riesgos_Dudas");
    ws.spliceColumns(1,0,["Extra"]);
  }));
  assert.strictEqual(l2.ok,true,(l2.errores||[]).join(" | "));
  assert.strictEqual(l2.datos.riesgos[0].ID,"R-001");
});

prueba("Fechas relativas y etapa por fecha simulada (5/11/2026 -> etapa 4)",async function(){
  var l=LX.leerPlantilla(await abrir("T-129_plantilla_1.3.xlsx"));
  var firma=l.datos.fechas.filter(function(e){return e.Evento==="FIRMA_CONTRATO";})[0];
  assert.deepStrictEqual(firma.relativa,{n:15,tipo:"habiles",ancla:"FALLO",
    texto:"15 días hábiles tras el fallo"});
  assert.strictEqual(firma.Fecha_vigente,"2026-12-30");
  var gar=l.datos.fechas.filter(function(e){return e.Evento==="ENTREGA_GARANTIA";})[0];
  assert.strictEqual(gar.relativa.ancla,"FIRMA_CONTRATO");
  assert.strictEqual(gar.relativa.tipo,"naturales");
  assert.strictEqual(LX.etapaPorFechas(l.datos.fechas,"2026-11-05T08:00"),3);
  assert.strictEqual(LX.etapaPorFechas(l.datos.fechas,"2026-08-01T08:00"),1);
  assert.strictEqual(LX.etapaPorFechas(l.datos.fechas,"2026-10-01T08:00"),2);
  assert.strictEqual(LX.etapaPorFechas(l.datos.fechas,"2026-11-20T08:00"),4);
  var t130=LX.leerPlantilla(await abrir("T-130_plantilla_1.3.xlsx"));
  var ent=t130.datos.fechas.filter(function(e){return e.Evento==="ENTREGA_BIENES";})[0];
  assert.strictEqual(ent.relativa.ancla,"NOTIFICACION_ORDEN_SUMINISTRO");
  var guias=t130.datos.fechas.filter(function(e){return e.Evento==="GUIAS_MECANICAS";})[0];
  assert.strictEqual(guias.relativa.ancla,"PLANO_AREA");
});

prueba("Lectura de valores sueltos",function(){
  assert.deepStrictEqual(LX.leerFecha("09/11/2026 09:30"),{iso:"2026-11-09T09:30"});
  assert.deepStrictEqual(LX.leerFecha("30/12/2026"),{iso:"2026-12-30"});
  assert.strictEqual(LX.leerFecha("31/02/2026"),null);
  assert.deepStrictEqual(LX.leerFecha(new Date(Date.UTC(2026,10,9,9,30))),{iso:"2026-11-09T09:30"});
  assert.strictEqual(LX.leerTasa("8%"),0.08);assert.strictEqual(LX.leerTasa(0.16),0.16);
  assert.strictEqual(LX.leerTasa(16),0.16);
  assert.strictEqual(LX.zonaHoraria("Baja California"),"America/Tijuana");
  assert.strictEqual(LX.zonaHoraria("SONORA"),"America/Hermosillo");
  assert.strictEqual(LX.zonaHoraria("CIUDAD DE MÉXICO"),"America/Mexico_City");
  assert.strictEqual(LX.ahoraEnZona("America/Tijuana",new Date("2026-12-21T07:30:00Z")),"2026-12-20T23:30");
  assert.strictEqual(LX.idLicitacion("LA-50-GYR-050GYR003-T-129-2026"),"lic-LA-50-GYR-050GYR003-T-129-2026");
});

correr();
