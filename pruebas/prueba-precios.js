/* Pruebas Fase 5: partidas, precios con IVA y carga masiva (T-129).
   Los precios de aquí son INVENTADOS (el repositorio es público). Si
   tienes a la mano el archivo esperado con los precios reales (no se
   sube), CARGA_ESPERADA=/ruta/T-129_carga_masiva_esperada.xlsx compara
   celda por celda contra él. */
"use strict";
var path=require("path"),fs=require("fs"),assert=require("assert");
var ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js"),LP=require("../licitaciones-precios.js");
var pasadas=0,fallas=0,cola=[];
function prueba(n,f){cola.push([n,f]);}
var DESCARGADA=path.join(__dirname,"datos","T-129_carga_masiva_descargada.xlsx");
async function partidasT129(){
  var wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(__dirname,"datos","T-129_plantilla_1.3.xlsx"));
  return LP.partidasDeFilas(LX.leerPlantilla(LX.normalizarLibro(wb)).datos.partidas);
}
async function hoja(buf){var wb=new ExcelJS.Workbook();await wb.xlsx.load(buf);return wb.worksheets[0];}
function filaDe(ws,partida){
  for(var r=8;r<=ws.rowCount;r++){if(ws.getRow(r).getCell(5).value===partida)return ws.getRow(r);}
  return null;
}
function v(cell){var x=cell.value;return x&&typeof x==="object"&&"result" in x?x.result:x;}

prueba("Partidas de la T-129: 204 partidas, 268 renglones por sede, participamos en 6; cantidad = suma de sedes",async function(){
  var l=await partidasT129(),r=LP.resumenPartidas(l);
  assert.deepStrictEqual(r,{partidas:204,renglones:268,participamos:6});
  assert.deepStrictEqual(l.filter(function(p){return p.participamos;}).map(function(p){return p.partida+":"+p.cantidad;}),
    ["12:12","13:111","185:25","186:43","189:62","190:4"]);
  var p13=l.filter(function(p){return p.partida===13;})[0];
  assert.strictEqual(p13.sedes.length,2);assert.strictEqual(p13.cucop,"53101-1394");
  /* Ninguna fila de datosExcel trae precio (se quitan al cargar). */
  assert.ok(l.every(function(p){return !("precioUnitario" in p);}));
});

prueba("Captura: precios y tasa en palabras de la gente",function(){
  assert.deepStrictEqual(LP.leerPrecio("237,500.00"),{vacio:false,valor:237500,error:""});
  assert.strictEqual(LP.leerPrecio("$ 1,234.5").valor,1234.5);
  assert.strictEqual(LP.leerPrecio("1234,5").valor,1234.5);
  assert.strictEqual(LP.leerPrecio("0.1234567").error,"Compras MX acepta máximo 6 decimales");
  assert.strictEqual(LP.leerPrecio("0").error,"El precio debe ser mayor que cero");
  assert.ok(LP.leerPrecio("doce mil").error);
  assert.strictEqual(LP.leerPrecio("  ").vacio,true);
  assert.strictEqual(LP.leerTasa("8"),0.08);assert.strictEqual(LP.leerTasa("16 %"),0.16);
  assert.strictEqual(LP.leerTasa("8.5"),0.085);assert.strictEqual(LP.leerTasa("-1"),null);
  assert.strictEqual(LP.leerTasa("abc"),null);assert.strictEqual(LP.tasaEnPorcentaje(0.08),"8");
  assert.strictEqual(LP.dinero(1860000),"$1,860,000.00");assert.strictEqual(LP.dinero(0.005),"$0.01");
  assert.strictEqual(LP.precioTexto(3333.333333),"3,333.333333");assert.strictEqual(LP.precioTexto(5),"5.00");
});

prueba("Cálculo igual que Compras MX: subtotal, IVA 8% y total redondeados a centavos",function(){
  /* El ejemplo de la guía (cantidad 25 al 8%). */
  var c=LP.calcular(74400,25,0.08);
  assert.deepStrictEqual([c.subtotal,c.iva,c.total],[1860000,148800,2008800]);
  c=LP.calcular(3333.333333,3,0.16);
  assert.deepStrictEqual([c.subtotal,c.iva,c.total],[10000,1600,11600]);
  c=LP.calcular(0.125,1,0.08);assert.deepStrictEqual([c.subtotal,c.iva,c.total],[0.13,0.01,0.14]);
});

prueba("Tabla y totales; guardar solo lo que cambió",async function(){
  var l=await partidasT129();
  var precios={tasaIva:0.08,partidas:{"12":{precioUnitario:1000},"13":{precioUnitario:2000},"1":{precioUnitario:50}}};
  var t=LP.tabla(l,function(n){return LP.precioDe(precios,n);},0.08);
  assert.strictEqual(t.totales.conPrecio,3);assert.strictEqual(t.totales.participamosConPrecio,2);
  assert.strictEqual(t.totales.fueraDeParticipamos,1);
  /* 12x1000 + 111x2000 + 14x50 = 234,700; IVA 18,776 */
  assert.deepStrictEqual([t.totales.subtotal,t.totales.iva,t.totales.total],[234700,18776,253476]);
  var a=LP.aplicarCambios(precios.partidas,{"12":1000,"13":2500,"1":null,"185":10},"sup@bajacs.com","2026-12-23T10:00:00Z");
  assert.strictEqual(a.cambiadas,3);
  assert.deepStrictEqual(Object.keys(a.partidas).sort(),["12","13","185"]);
  assert.deepStrictEqual(a.partidas["12"],{precioUnitario:1000},"12 no cambió");
  assert.strictEqual(a.partidas["13"].precioUnitario,2500);assert.strictEqual(a.partidas["13"].origen,"portal");
  assert.strictEqual(precios.partidas["13"].precioUnitario,2000,"no cambia lo guardado");
  assert.deepStrictEqual(LP.ofertas(l,function(n){return LP.precioDe({partidas:a.partidas},n);}).map(function(o){return o.partida;}),[12,13,185]);
});

prueba("Carga masiva: llena las partidas con precio, vacía las demás y avisa en palabras",async function(){
  var l=await partidasT129();
  var precios={"12":1000.5,"13":2500,"185":3333.333333,"999":10};
  var ofertas=Object.keys(precios).map(function(k){return {partida:Number(k),precioUnitario:precios[k]};});
  var portal=l.map(function(p){return {partida:p.partida,cantidad:p.partida===13?110:p.cantidad,claveCucop:p.cucop};});
  var r=await LP.llenarCargaMasiva(ExcelJS,fs.readFileSync(DESCARGADA),ofertas,{tasaIva:0.08,partidasPortal:portal});
  var rep=r.reporte;
  assert.strictEqual(rep.hoja,"Economico");assert.strictEqual(rep.partidasEnArchivo,204);
  assert.deepStrictEqual(rep.llenadas.map(function(x){return x.partida;}),[12,13,185]);
  assert.deepStrictEqual(rep.ofertasNoEncontradas,[999]);
  assert.ok(rep.avisos.some(function(a){return a==="La partida 13 dice cantidad 111 en Compras MX y 110 en el portal. Los montos se calcularon con la de Compras MX.";}),rep.avisos.join(" | "));
  assert.ok(rep.avisos.some(function(a){return /La partida 999 no está en el archivo de Compras MX/.test(a);}));
  var ws=await hoja(r.buffer);
  var f12=filaDe(ws,12),f185=filaDe(ws,185),f1=filaDe(ws,1);
  assert.deepStrictEqual([10,11,12,13,14].map(function(c){return v(f12.getCell(c));}),[1000.5,12006,960.48,0,12966.48]);
  assert.deepStrictEqual([10,11,12,13,14].map(function(c){return v(f185.getCell(c));}),[3333.333333,83333.33,6666.67,0,90000]);
  assert.deepStrictEqual([10,11,12,13,14].map(function(c){return f1.getCell(c).value;}),[null,null,null,null,null]);
  assert.strictEqual(f12.getCell(10).numFmt,"0.00####");
  /* 12006 + 111x2500 + 83333.33 */
  assert.strictEqual(rep.totalSinIva,372839.33);
  assert.strictEqual(rep.totalConIva,LP.r2(rep.totalSinIva+rep.totalIva));
  /* Lo demás del archivo queda igual (ID, descripción, encabezados). */
  var orig=await hoja(fs.readFileSync(DESCARGADA));
  assert.strictEqual(ws.rowCount,orig.rowCount);
  assert.strictEqual(ws.getRow(7).getCell(10).value,orig.getRow(7).getCell(10).value);
  assert.strictEqual(filaDe(ws,13).getCell(2).value,filaDe(orig,13).getCell(2).value);
  assert.strictEqual(LP.nombreArchivoSalida("T-129"),"Carga_masiva_T-129.xlsx");
});

prueba("Un archivo que no es la carga masiva se rechaza con un mensaje claro",async function(){
  var wb=new ExcelJS.Workbook();wb.addWorksheet("Hoja1").addRow(["Hola"]);
  var buf=await wb.xlsx.writeBuffer();
  await assert.rejects(LP.llenarCargaMasiva(ExcelJS,buf,[],{tasaIva:0.08}),/no parece la carga masiva de Compras MX/);
});

prueba("Opcional: igual al archivo esperado de la T-129 (CARGA_ESPERADA, no se sube)",async function(){
  var ruta=process.env.CARGA_ESPERADA;
  if(!ruta){console.log("    (sin CARGA_ESPERADA: se omite)");return;}
  var esp=await hoja(fs.readFileSync(ruta)),ofertas=[];
  for(var r=8;r<=esp.rowCount;r++){var row=esp.getRow(r),pu=v(row.getCell(10));
    if(typeof pu==="number")ofertas.push({partida:row.getCell(5).value,precioUnitario:pu});}
  assert.strictEqual(ofertas.length,6);
  var res=await LP.llenarCargaMasiva(ExcelJS,fs.readFileSync(DESCARGADA),ofertas,{tasaIva:0.08});
  var ws=await hoja(res.buffer),dif=0;
  for(var rr=8;rr<=esp.rowCount;rr++)for(var c=10;c<=14;c++){
    var a=v(ws.getRow(rr).getCell(c)),b=v(esp.getRow(rr).getCell(c));
    if((a==null?null:a)!==(b==null?null:b))dif++;}
  assert.strictEqual(dif,0,"celdas distintas: "+dif);
  console.log("    igual al esperado; total sin IVA "+LP.dinero(res.reporte.totalSinIva));
});

(async function(){
  for(var i=0;i<cola.length;i++){
    try{await cola[i][1]();pasadas++;console.log("  ✓ "+cola[i][0]);}
    catch(e){fallas++;console.log("  ✗ "+cola[i][0]+"\n    "+(e&&e.stack||e));}
  }
  console.log("\n"+pasadas+" pasaron, "+fallas+" fallaron");
  process.exit(fallas?1:0);
})();
