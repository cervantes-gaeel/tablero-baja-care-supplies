/* Variantes de la plantilla T-129 para probar "Qué cambia" (Fase 6a).
   Cambia celdas por NOMBRE de columna, borra y agrega renglones. */
"use strict";
function columnas(ws){
  var m={};ws.getRow(1).values.forEach(function(v,i){if(v)m[String(v)]=i;});return m;
}
function buscarFila(ws,col,valor){
  var c=columnas(ws)[col];
  for(var r=2;r<=ws.rowCount;r++){if(String(ws.getRow(r).getCell(c).value)===String(valor))return r;}
  return 0;
}
function poner(ws,r,valores){
  var c=columnas(ws);Object.keys(valores).forEach(function(k){
    if(!c[k])throw new Error("No hay columna "+k+" en "+ws.name);ws.getRow(r).getCell(c[k]).value=valores[k];});
  ws.getRow(r).commit();
}
function copiarFila(ws,r,valores){
  var vals=ws.getRow(r).values.slice();var nueva=ws.addRow(vals.slice(1));
  poner(ws,nueva.number,valores);return nueva.number;
}
function borrarFilas(ws,col,valor){
  for(var r=ws.rowCount;r>=2;r--){
    if(String(ws.getRow(r).getCell(columnas(ws)[col]).value)===String(valor))ws.spliceRows(r,1);
  }
}
function vaciarHoja(ws){
  var n=ws.getRow(1).cellCount;
  for(var r=2;r<=ws.rowCount;r++){var row=ws.getRow(r);for(var c=1;c<=n;c++)row.getCell(c).value=null;row.commit();}
}
/* "Antes del fallo": sin resultados ni contratos, con la apertura en su
   fecha original, E-042 con otro nombre, sin E-043, con un E-098 que
   después ya no viene, la partida 13 con otra cantidad y la 205. */
function antesDelFallo(wb){
  var f=wb.getWorksheet("Fechas");
  poner(f,buscarFila(f,"Evento","APERTURA"),{Fecha_vigente:"24/08/2026 10:00"});
  poner(f,buscarFila(f,"Evento","FALLO"),{Fecha_vigente:null,Estado_fecha:"VIGENTE"});
  vaciarHoja(wb.getWorksheet("Resultado_partidas"));
  vaciarHoja(wb.getWorksheet("Contratos_adjudicados"));
  var e=wb.getWorksheet("Entregables");
  poner(e,buscarFila(e,"ID","E-042"),{Documento:"Firma de contrato"});
  copiarFila(e,buscarFila(e,"ID","E-043"),{ID:"E-098",Documento:"Carta de crédito (ya no se pide)"});
  borrarFilas(e,"ID","E-043");
  var p=wb.getWorksheet("Partidas");
  var r13=0;for(var r=2;r<=p.rowCount;r++){var row=p.getRow(r);
    if(row.getCell(columnas(p).Partida).value===13&&row.getCell(columnas(p).Renglon).value===1){r13=r;break;}}
  var cant=p.getRow(r13).getCell(columnas(p).Cant_fija).value;
  poner(p,r13,{Cant_fija:cant-1});
  copiarFila(p,buscarFila(p,"Partida",1),{Partida:205,Renglon:1,Nombre_partida:"PARTIDA CANCELADA DE PRUEBA"});
  return wb;
}
/* "Después de una junta": OSD se mueve, E-099 nuevo, E-043 ya no viene,
   E-042 cambia de nombre, un contrato nuevo. */
function despuesDeJunta(wb){
  var f=wb.getWorksheet("Fechas");
  poner(f,buscarFila(f,"Evento","OSD"),{Fecha_vigente:"14/12/2026 12:00"});
  var e=wb.getWorksheet("Entregables");
  copiarFila(e,buscarFila(e,"ID","E-042"),{ID:"E-099",Documento:"Póliza de responsabilidad civil"});
  borrarFilas(e,"ID","E-043");
  poner(e,buscarFila(e,"ID","E-042"),{Documento:"Firma del contrato en la oficina de la dependencia"});
  var c=wb.getWorksheet("Contratos_adjudicados");
  copiarFila(c,2,{Licitante:"EMPRESA DE PRUEBA SA DE CV",Numero_contrato:"PRUEBA-001"});
  return wb;
}
module.exports={columnas:columnas,buscarFila:buscarFila,poner:poner,copiarFila:copiarFila,
  borrarFilas:borrarFilas,vaciarHoja:vaciarHoja,antesDelFallo:antesDelFallo,despuesDeJunta:despuesDeJunta};
