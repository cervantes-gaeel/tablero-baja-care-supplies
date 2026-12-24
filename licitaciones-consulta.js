/* Fase 6b Licitaciones: resultado del fallo, contratos, puntos de cuidado,
   documentos publicados e historial. Módulo sin DOM ni Firestore (probado
   en pruebas/prueba-consulta.js).
   Privacidad: si ganamos una partida, el "precio ganador" y el importe del
   contrato son NUESTROS precios. protegerMontos los quita de lo que lee
   todo el equipo y los regresa aparte (van a preciosLicitaciones, que el
   Colaborador no puede leer). */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesConsulta=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";
var RESERVADO="(monto reservado)";
function txt(v){return v==null?"":String(v).trim();}
function plano(v){return txt(v).normalize("NFD").replace(/[\u0300-\u036f]/g,"").toUpperCase();}
function ganamos(r){return !!r&&r.Participamos===true&&/^(ADJUDICAD|GANAD|GANAMOS)/.test(plano(r.Nuestro_resultado));}
/* "$75,000.00", "75,000.00 pesos", "MXN 75000" -> (monto reservado) */
function sinMontos(t){
  return txt(t).replace(/(?:MXN|\$)\s*\d[\d,]*(?:\.\d+)?(?:\s*(?:MXN|pesos|M\.?N\.?))?/gi,RESERVADO)
    .replace(/\b\d[\d,]*(?:\.\d+)?\s*(?:MXN|pesos)\b/gi,RESERVADO);
}
/* Si la IA escribió uno de NUESTROS montos dentro de un texto (un punto de
   cuidado, un documento, el título de un paso), se oculta: esos textos los
   lee todo el equipo. El Excel original lo conserva para Supervisor.
   ocultador(datos, precios) regresa la función que limpia un texto.
   - $9,191 / 9,191.00: siempre que sea un monto nuestro.
   - 9191 a secas: solo desde 1000, si no parece año ni parte de una clave.
   - "nuestro precio ... $X": se oculta aunque X no se conozca. */
function ocultador(datos,precios){
  var m={};datos=datos||{};precios=precios||{};
  function pon(v){if(typeof v==="number"&&isFinite(v)&&v>0)m[Math.round(v*100)/100]=true;}
  var suma={};
  (datos.partidas||[]).forEach(function(p){
    var pu=p.Precio_unitario_ofertado,k=String(p.Partida);
    if(typeof pu!=="number")pu=((precios.partidas||{})[k]||{}).precioUnitario;
    pon(pu);if(typeof pu!=="number")return;
    ["Cant_min","Cant_max","Cant_fija"].forEach(function(c){if(typeof p[c]!=="number"||!p[c])return;
      pon(pu*p[c]);var q=k+"|"+c+"|"+pu;suma[q]=(suma[q]||0)+pu*p[c];pon(suma[q]);});
  });
  (datos.resultados||[]).forEach(function(r){pon(r.Nuestro_precio_unitario);if(ganamos(r)){pon(r.Precio_unitario);pon(r.Importe_sin_IVA);}});
  (datos.contratos||[]).forEach(function(c){if(c.Es_nuestro===true)pon(c.Importe_sin_IVA);});
  Object.keys(precios.partidas||{}).forEach(function(k){pon((precios.partidas[k]||{}).precioUnitario);});
  Object.keys(precios.nuestroPrecioFallo||{}).forEach(function(k){pon(precios.nuestroPrecioFallo[k]);});
  var rs=precios.reservados||{};
  Object.keys(rs.resultados||{}).forEach(function(k){pon(rs.resultados[k].precioUnitario);pon(rs.resultados[k].importe);});
  Object.keys(rs.contratos||{}).forEach(function(k){pon(rs.contratos[k]);});
  var num=/(\$\s?)?(\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?/g;
  return function(t){
    if(typeof t!=="string"||!/\d/.test(t))return t;
    var s=t.replace(num,function(x,peso,ent,dec,pos){
      var v=Number(ent.replace(/,/g,"")+(dec||""));
      if(!m[v])return x;
      var antes=t.charAt(pos-1),fin=pos+x.length,desp=t.slice(fin,fin+2);
      if(/[\d.,]/.test(antes)||/^[.,]?\d/.test(desp))return x;
      if(!peso&&ent.indexOf(",")<0&&(v<1000||(!dec&&v>=1900&&v<=2100)||/[\w\/-]/.test(antes)||/^[\w\/-]/.test(desp)))return x;
      return RESERVADO;
    }).replace(/(\bnuestr[oa]s?\s+(?:precio|importe|oferta|propuesta|monto)[^.;$]{0,60}?)\$\s?\d[\d,]*(?:\.\d+)?/gi,function(x,g){return g.indexOf(RESERVADO)>=0?x:g+RESERVADO;});
    return s===t?t:s.split("("+RESERVADO+")").join(RESERVADO);
  };
}
function ocultarFila(f,limpia){var x=f;Object.keys(f||{}).forEach(function(k){
  if(typeof f[k]!=="string")return;var s=limpia(f[k]);
  if(s!==f[k]){if(x===f)x=Object.assign({},f);x[k]=s;}});return x;}
var HOJAS_TEXTO=["riesgos","documentosFuente","entregables","apartados","fechas","puntos"];
function ocultarEnTextos(datos,precios){
  var limpia=ocultador(datos,precios),o=datos;
  function pon(h,v){if(o===datos)o=Object.assign({},datos);o[h]=v;}
  HOJAS_TEXTO.forEach(function(h){if(!datos[h])return;
    var l=datos[h].map(function(f){return ocultarFila(f,limpia);});
    if(l.some(function(x,i){return x!==datos[h][i];}))pon(h,l);});
  if(datos.licitacion){var l=ocultarFila(datos.licitacion,limpia);if(l!==datos.licitacion)pon("licitacion",l);}
  return o;
}
/* Pasos creados por el Excel cuyo título trae un monto nuestro. */
function pasosConMontos(item,limpia){
  var l=[];(item.stages||[]).forEach(function(s){(s.steps||[]).forEach(function(p){
    if(p.origenHoja&&!p.eliminado&&(limpia(p.title)!==p.title||limpia(p.field)!==p.field))l.push(p);});});
  return l;
}
/* Bloques de datosExcel ya guardados -> solo los que hay que limpiar. */
function bloquesConMontos(bloques,precios){
  var d={partidas:[]};(bloques||[]).forEach(function(b){if(b.hoja==="partidas")d.partidas=d.partidas.concat(b.filas||[]);});
  var limpia=ocultador(d,precios),l=[],n=0;
  (bloques||[]).forEach(function(b){
    if(HOJAS_TEXTO.indexOf(b.hoja)<0&&b.hoja!=="licitacion")return;
    var filas=(b.filas||[]).map(function(f){
      if(b.hoja!=="licitacion")return ocultarFila(f,limpia);
      var c=ocultarFila((f||{}).campos||{},limpia);return c===f.campos?f:Object.assign({},f,{campos:c});});
    var k=filas.filter(function(x,i){return x!==b.filas[i];}).length;
    if(k){n+=k;l.push({id:b.id,filas:filas});}});
  return {bloques:l,filas:n,limpia:limpia};
}
function llaveContrato(c){return txt(c.Numero_contrato)||txt(c.Licitante);}
/* {resultados, contratos (sin montos nuestros), reservados}. No cambia los
   datos que recibe. */
function protegerMontos(datos){
  var res={resultados:{},contratos:{},motivos:{}};
  var resultados=(datos.resultados||[]).map(function(r){
    var x=Object.assign({},r),k=String(r.Partida);
    if(ganamos(r)){
      var m={};
      if(typeof r.Precio_unitario==="number")m.precioUnitario=r.Precio_unitario;
      if(typeof r.Importe_sin_IVA==="number")m.importe=r.Importe_sin_IVA;
      if(Object.keys(m).length){res.resultados[k]=m;x.Precio_unitario=null;x.Importe_sin_IVA=null;}
    }
    if(r.Participamos===true&&txt(r.Motivo)){
      var s=sinMontos(r.Motivo);
      if(s!==txt(r.Motivo)){res.motivos[k]=txt(r.Motivo);x.Motivo=s;}
    }
    return x;
  });
  var contratos=(datos.contratos||[]).map(function(c){
    if(c.Es_nuestro!==true||typeof c.Importe_sin_IVA!=="number")return c;
    res.contratos[llaveContrato(c)]=c.Importe_sin_IVA;
    return Object.assign({},c,{Importe_sin_IVA:null});
  });
  return {resultados:resultados,contratos:contratos,reservados:res};
}
/* Para Supervisor/Administrador: vuelve a poner lo reservado. */
function conReservados(datos,reservados){
  var v=reservados||{},rr=v.resultados||{},rc=v.contratos||{},rm=v.motivos||{};
  return {resultados:(datos.resultados||[]).map(function(r){
      var k=String(r.Partida),m=rr[k];
      if(!m&&!rm[k])return r;
      var x=Object.assign({},r);
      if(m){if(m.precioUnitario!=null)x.Precio_unitario=m.precioUnitario;if(m.importe!=null)x.Importe_sin_IVA=m.importe;}
      if(rm[k])x.Motivo=rm[k];return x;}),
    contratos:(datos.contratos||[]).map(function(c){
      var i=rc[llaveContrato(c)];return i==null?c:Object.assign({},c,{Importe_sin_IVA:i});})};
}
var NOMBRE_RESULTADO={ADJUDICADA:"Adjudicada",DESIERTA:"Desierta",CANCELADA:"Cancelada"};
var NOMBRE_NUESTRO={"NO PARTICIPAMOS":"No participamos","DESECHADA TECNICA":"Nos descalificaron en lo técnico",
  "DESECHADA ECONOMICA":"Nos descalificaron en lo económico","DESECHADA LEGAL":"Nos descalificaron en lo legal",
  "NO GANAMOS POR PRECIO":"Perdimos por precio","SOLVENTE NO GANADORA":"Cumplimos, pero ganó otro"};
/* Clave del Excel -> texto legible: "CAMBIO_FECHA" -> "Cambio fecha". */
var SIGLAS=/\b(osd|cfdi|pdf|rfc|sat|imss|issste|issstecali|isesalud|cofepris)\b/g;
function frase(v){var s=txt(v).replace(/_+/g," ").replace(/\s+/g," ").trim().toLowerCase();
  if(!s)return "";
  s=s.replace(SIGLAS,function(x){return x.toUpperCase();});
  return s.charAt(0).toUpperCase()+s.slice(1);}
/* La IA a veces cita hojas del Excel por su nombre técnico. */
var NOMBRE_HOJA={"documentos_fuente":"Documentos publicados","requerimientos_comprasmx":"Apartados de Compras MX",
  "riesgos_dudas":"Puntos de cuidado","contratos_adjudicados":"Contratos","resultado_partidas":"Resultado"};
function sinHojas(t){return String(t==null?"":t).replace(/\b(documentos_fuente|requerimientos_comprasmx|riesgos_dudas|contratos_adjudicados|resultado_partidas)\b/gi,
  function(x){return NOMBRE_HOJA[x.toLowerCase()];});}
var NOMBRE_CATEGORIA={BASES:"Bases",ESPECIFICACIONES:"Especificaciones técnicas",CONDICIONES:"Términos y condiciones",
  FORMATOS:"Formatos",CONTRATO:"Contrato","CAMBIO FECHA":"Cambios de fecha","MODIFICA BASES":"Cambios a las bases",
  RESULTADO:"Resultado",OSD:"Ronda de descuentos (OSD)",OTRO:"Otros"};
function nombreCategoria(v){return NOMBRE_CATEGORIA[plano(v).replace(/_+/g," ")]||frase(v)||"Otros";}
function nombreResultado(v){return NOMBRE_RESULTADO[plano(v)]||frase(v)||"Sin resultado";}
function nombreNuestro(r){
  if(ganamos(r))return "Ganamos";
  if(r.Participamos!==true)return "No participamos";
  return NOMBRE_NUESTRO[plano(r.Nuestro_resultado)]||frase(r.Nuestro_resultado)||"Sin dato de nuestro resultado";
}
function resumenResultado(resultados){
  var c={total:0,adjudicadas:0,desiertas:0,canceladas:0,participamos:0,ganadas:0,noGanadas:0,sinDato:0,partidasGanadas:[]};
  (resultados||[]).forEach(function(r){
    if(r.Partida==null)return;c.total++;
    var k=plano(r.Resultado);
    if(/^ADJUDICAD/.test(k))c.adjudicadas++;else if(/^DESIERT/.test(k))c.desiertas++;else if(/^CANCELAD/.test(k))c.canceladas++;
    if(r.Participamos!==true)return;
    c.participamos++;
    if(ganamos(r)){c.ganadas++;c.partidasGanadas.push(r.Partida);}
    else if(txt(r.Nuestro_resultado)||k)c.noGanadas++;
    else c.sinDato++;
  });
  return c;
}
/* Estado que se propone (la persona decide). */
function estadoSugerido(res){
  if(!res||!res.total)return "";
  if(res.ganadas)return "Ganada";
  if(res.participamos)return res.sinDato?"":"Perdida";
  return "Descartada";
}
/* Terminadas: Descartada y Perdida siempre; Ganada, solo cuando se cierra
   (todavía hay contrato, fianza, entrega y pago por atender). */
function terminada(item){
  var e=item&&item.estado;
  return e==="Descartada"||e==="Perdida"||(e==="Ganada"&&item.terminada===true);
}
function resumenContratos(contratos){
  var t={total:0,suma:0,nuestros:0,sumaNuestros:0};
  (contratos||[]).forEach(function(c){t.total++;var i=typeof c.Importe_sin_IVA==="number"?c.Importe_sin_IVA:0;
    t.suma+=i;if(c.Es_nuestro===true){t.nuestros++;t.sumaNuestros+=i;}});
  t.suma=Math.round(t.suma*100)/100;t.sumaNuestros=Math.round(t.sumaNuestros*100)/100;return t;
}
function ordenContratos(contratos){
  return (contratos||[]).slice().sort(function(a,b){
    return (b.Es_nuestro===true)-(a.Es_nuestro===true)
      ||(b.Importe_sin_IVA||0)-(a.Importe_sin_IVA||0)||txt(a.Licitante).localeCompare(txt(b.Licitante));});
}
var TIPOS=["DESECHAMIENTO","RIESGO","DUDA","OBSERVACION"];
var NOMBRE_TIPO={DESECHAMIENTO:"Nos puede descalificar",RIESGO:"Cuidado",DUDA:"Pregunta para la junta",OBSERVACION:"Nota"};
var PESO={ALTA:0,MEDIA:1,BAJA:2};
function gruposCuidado(riesgos){
  var m={};
  (riesgos||[]).forEach(function(r){var k=plano(r.Tipo)||"OBSERVACION";(m[k]=m[k]||[]).push(r);});
  return Object.keys(m).sort(function(a,b){var x=TIPOS.indexOf(a),y=TIPOS.indexOf(b);return (x<0?9:x)-(y<0?9:y);})
    .map(function(k){return {tipo:k,nombre:NOMBRE_TIPO[k]||frase(k),
      puntos:m[k].slice().sort(function(a,b){var x=PESO[plano(a.Prioridad)],y=PESO[plano(b.Prioridad)];
        return (x==null?3:x)-(y==null?3:y)||txt(a.ID).localeCompare(txt(b.ID));})};});
}
function gruposDocumentos(docs){
  var m={},o=[];
  (docs||[]).forEach(function(d){var k=nombreCategoria(d.Categoria);if(!m[k]){m[k]=[];o.push(k);}m[k].push(d);});
  return o.map(function(k){return {nombre:k,docs:m[k]};});
}
function cambiaAlgo(d){return d.Cambia_algo===true;}
/* Historial legible: cargas de Excel y fechas que se movieron. */
function historial(importaciones,historialFechas){
  var l=(importaciones||[]).map(function(i){
    return {en:txt(i.cargadoEn),tipo:"excel",titulo:i.tipo==="actualización"?"Se actualizó con un Excel nuevo":"Se cargó el Excel",
      detalle:i.cambios&&i.cambios.resumen||"",archivo:txt(i.archivo&&i.archivo.nombre),quien:txt(i.cargadoPor)};});
  Object.keys(historialFechas||{}).forEach(function(ev){
    (historialFechas[ev]||[]).forEach(function(h){
      l.push({en:txt(h.en),tipo:"fecha",evento:ev,antes:h.antes||"",despues:h.despues||""});});});
  return l.sort(function(a,b){return a.en<b.en?1:a.en>b.en?-1:0;});
}
return {RESERVADO:RESERVADO,frase:frase,sinHojas:sinHojas,nombreCategoria:nombreCategoria,ganamos:ganamos,sinMontos:sinMontos,ocultarEnTextos:ocultarEnTextos,ocultador:ocultador,pasosConMontos:pasosConMontos,bloquesConMontos:bloquesConMontos,protegerMontos:protegerMontos,conReservados:conReservados,
  nombreResultado:nombreResultado,nombreNuestro:nombreNuestro,resumenResultado:resumenResultado,estadoSugerido:estadoSugerido,
  terminada:terminada,resumenContratos:resumenContratos,ordenContratos:ordenContratos,gruposCuidado:gruposCuidado,
  gruposDocumentos:gruposDocumentos,cambiaAlgo:cambiaAlgo,historial:historial};
});
