/* Fase 1 Licitaciones: "Cargar Excel de la IA" (plantilla v1.3).
   Módulo sin DOM ni Firestore, probado en Node (pruebas/).
   - normalizarLibro(workbookExceljs): libro -> hojas con encabezados por
     nombre (fila 1), nunca por posición.
   - leerPlantilla(libro): valida versión 1.3, hojas, filas "(EJEMPLO",
     limpia valores (NO ENCONTRADO, SI/NO, fechas, Num de Compras MX) y
     devuelve datos + resumen + avisos.
   - armarCarga(datos, opciones): arma la licitación en memoria (6 etapas
     con pasos base + pasos del Excel) y TODOS los documentos Firestore
     para escribirlos juntos en un solo lote (todo o nada).
   Los precios (Precio_unitario_ofertado y Nuestro_precio_unitario) NO van
   a datosExcel: van a preciosLicitaciones/{id}, que Colaborador no lee.
   El Excel original va byte por byte (base64 en partes) a
   licitaciones/{id}/excelOriginal, que tampoco lee Colaborador.
   La actualización de una licitación existente ("Qué cambia") es Fase 6:
   aquí solo se detecta y se bloquea con un mensaje claro. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesExcel=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";

var VERSION_PLANTILLA="1.3";
var NO_ENCONTRADO="NO ENCONTRADO";
var MAX_LOTE=450;
/* Tope por documento de datosExcel: muy por debajo de 1 MiB. */
var MAX_BYTES_BLOQUE=300*1024;
var MAX_FILAS_BLOQUE=1000;
/* Excel original tal cual se subió: base64 en partes de <=600,000
   caracteres (~440 KB del archivo cada una), máx. 5 MB de archivo. */
var MAX_EXCEL_ORIGINAL_BYTES=5*1024*1024;
var MAX_CARACTERES_PARTE_ORIGINAL=600000;
var HOJAS_DATOS=["licitacion","fechas","partidas","entregables","apartados","riesgos",
  "documentosFuente","contratos","resultados","puntos"];

var HOJAS_OBLIGATORIAS=["Licitacion","Fechas","Partidas","Documentos_fuente",
  "Requerimientos_ComprasMX","Entregables","Riesgos_Dudas"];
var HOJAS_OPCIONALES=["Contratos_adjudicados","Resultado_partidas","Puntos"];

/* Hoja -> clave interna, columnas mínimas y columna llave. */
var HOJAS={
  Fechas:{clave:"fechas",llave:"Evento",columnas:["Evento","Fecha_original",
    "Fecha_vigente","Estado_fecha","Lugar","Etapa_portal","Paso_que_vence","Fuente"]},
  Partidas:{clave:"partidas",llave:"Partida",columnas:["Partida","Nombre_partida",
    "Renglon","Sede","Clave_CUCoP","Clave_cuadro_basico","Descripcion","Unidad",
    "Cant_min","Cant_max","Cant_fija","Requiere_instalacion","Participamos",
    "Precio_unitario_ofertado","Marca_modelo","Registro_sanitario"]},
  Documentos_fuente:{clave:"documentosFuente",llave:"Archivos",columnas:["Num",
    "Tipo_documento","Descripcion","Archivos","Categoria","Cambia_algo","Que_cambia"]},
  Requerimientos_ComprasMX:{clave:"apartados",llave:"Clave",columnas:["Clave",
    "Seccion","Num","Nombre_requerimiento","Descripcion","Obligatorio",
    "Entregables","Que_subir","Nombre_archivo_sugerido","Estado"]},
  Entregables:{clave:"entregables",llave:"ID",columnas:["ID","Etapa_portal",
    "Sobre","Documento","Que_debe_contener","Aplica_a","Formato","Obligatorio",
    "Desecha_si_falta","Referencia_bases","Requerimiento_ComprasMX","Estado"]},
  Riesgos_Dudas:{clave:"riesgos",llave:"ID",columnas:["ID","Tipo","Descripcion",
    "Referencia_bases","Pregunta_para_junta","Prioridad"]},
  Contratos_adjudicados:{clave:"contratos",llave:"Licitante",columnas:["Licitante",
    "Numero_contrato","Fecha_inicio","Fecha_fin","Importe_sin_IVA","Es_nuestro"]},
  Resultado_partidas:{clave:"resultados",llave:"Partida",columnas:["Partida",
    "Resultado","Licitante_ganador","Precio_unitario","Importe_sin_IVA",
    "Participamos","Nuestro_precio_unitario","Nuestro_resultado"]},
  Puntos:{clave:"puntos",llave:"Rubro",columnas:["Rubro","Subrubro","Puntos_max",
    "Como_se_acredita","Documento_soporte","Referencia_bases"]}
};
/* Columnas que se leen como texto aunque Excel las haya vuelto número/fecha. */
var COLUMNAS_TEXTO={Num:true,Clave:true,ID:true,Clave_CUCoP:true,
  Clave_cuadro_basico:true,Partida_presupuestal:true,Numero_contrato:true,
  Nombre_archivo_sugerido:true};
var COLUMNAS_SINO={Obligatorio:true,Desecha_si_falta:true,Participamos:true,
  Requiere_instalacion:true,Es_nuestro:true,Leido_por_IA:true,Cambia_algo:true,
  Compra_consolidada:true};
var COLUMNAS_FECHA={Fecha_original:true,Fecha_vigente:true,Fecha_inicio:true,
  Fecha_fin:true};
var COLUMNAS_NUMERO={Partida:true,Renglon:true,Etapa_portal:true,Cant_min:true,
  Cant_max:true,Cant_fija:true,Cantidad:true,Precio_unitario_ofertado:true,
  Precio_unitario:true,Importe_sin_IVA:true,Nuestro_precio_unitario:true,
  Puntos_max:true};
/* Precios propios: nunca salen a datosExcel (Colaborador los leería). */
var COLUMNAS_PRECIO_PROPIO={Precio_unitario_ofertado:true,Nuestro_precio_unitario:true};

var ZONAS={"BAJA CALIFORNIA":"America/Tijuana","BAJA CALIFORNIA SUR":"America/Mazatlan",
  "SONORA":"America/Hermosillo","SINALOA":"America/Mazatlan","NAYARIT":"America/Mazatlan",
  "CHIHUAHUA":"America/Chihuahua","QUINTANA ROO":"America/Cancun"};

var TRADUCCION_ESTADO_FECHA={VIGENTE:"Programada",REPROGRAMADA:"Se movió",
  ESTIMADA:"Aproximada",CELEBRADA:"Ya pasó",SUSPENDIDA:"Suspendida",CANCELADA:"Cancelada"};
var TRADUCCION_TIPO_RIESGO={DESECHAMIENTO:"Nos puede descalificar",RIESGO:"Cuidado",
  DUDA:"Pregunta para la junta",OBSERVACION:"Nota"};
var NOMBRES_EVENTO={PUBLICACION:"Publicación de la convocatoria",
  LIMITE_PREGUNTAS:"Fecha límite para enviar preguntas",
  JUNTA_ACLARACIONES:"Junta de aclaraciones",APERTURA:"Apertura de proposiciones",
  OSD:"Ronda de descuentos (OSD)",FALLO:"Fallo",RECTIFICACION_FALLO:"Corrección del fallo",
  FIRMA_CONTRATO:"Firma de contrato",ENTREGA_GARANTIA:"Entrega de fianza de cumplimiento",
  ENTREGA_BIENES:"Entrega de bienes",PLANO_AREA:"Entrega del plano del área",
  GUIAS_MECANICAS:"Entrega de guías mecánicas",
  NOTIFICACION_ORDEN_SUMINISTRO:"Notificación de la Orden de Suministro"};

/* ---------- utilidades ---------- */
function clone(v){return v==null?v:JSON.parse(JSON.stringify(v));}
function pad(n){return (n<10?"0":"")+n;}
function texto(v){return v==null?"":String(v).replace(/\s+/g," ").trim();}
function sinAcentos(s){return String(s||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"");}
function idSeguro(raw,max){
  var id=sinAcentos(raw).replace(/[^A-Za-z0-9_-]+/g,"-").replace(/-+/g,"-")
    .replace(/^-|-$/g,"");
  return id.slice(0,max||80)||"x";
}
function corto(s,max){s=texto(s);return s.length>max?s.slice(0,max-1).trim()+"…":s;}
function byteLength(v){
  var s=typeof v==="string"?v:JSON.stringify(v);
  if(typeof TextEncoder!=="undefined")return new TextEncoder().encode(s).length;
  return Buffer.byteLength(s,"utf8");
}
function esFechaValida(d){return d instanceof Date&&!isNaN(d.getTime());}

/* Valor de celda exceljs -> valor simple. Las fechas de Excel llegan como
   Date en UTC con la hora "de pared": se leen con getUTC*. */
function valorCelda(v){
  if(v==null)return null;
  if(esFechaValida(v))return v;
  if(typeof v!=="object")return v;
  if(Array.isArray(v.richText))return v.richText.map(function(t){return t.text||"";}).join("");
  if("result" in v)return valorCelda(v.result);
  if("text" in v&&typeof v.text!=="object")return v.text;
  if(v.text&&Array.isArray(v.text.richText))
    return v.text.richText.map(function(t){return t.text||"";}).join("");
  if("error" in v)return null;
  return null;
}

/* exceljs Workbook -> {hojas:{Nombre:{encabezados,filas:[{_fila, Col:valor}]}},
   celdas:{"LEEME!A2":...}}. Filas totalmente vacías se omiten. */
function normalizarLibro(wb){
  var libro={hojas:{},celdas:{}};
  (wb.worksheets||[]).forEach(function(ws){
    var enc=[];
    var fila1=ws.getRow(1);
    var maxCol=Math.max(ws.columnCount||0,fila1.cellCount||0);
    for(var c=1;c<=maxCol;c++)enc.push(texto(valorCelda(fila1.getCell(c).value)));
    var filas=[];
    for(var r=2;r<=ws.rowCount;r++){
      var row=ws.getRow(r),obj={_fila:r},vacia=true;
      for(var k=0;k<enc.length;k++){
        if(!enc[k])continue;
        var val=valorCelda(row.getCell(k+1).value);
        if(val!==null&&val!==""&&!(typeof val==="string"&&!val.trim()))vacia=false;
        obj[enc[k]]=val;
      }
      if(!vacia)filas.push(obj);
    }
    libro.hojas[ws.name]={encabezados:enc.filter(Boolean),filas:filas};
    if(ws.name==="LEEME")libro.celdas["LEEME!A2"]=valorCelda(ws.getCell("A2").value);
  });
  return libro;
}

/* "dd/mm/aaaa hh:mm" | "dd/mm/aaaa" | Date -> {iso:"YYYY-MM-DDTHH:MM"|"YYYY-MM-DD"} */
function leerFecha(v){
  if(v==null||v==="")return null;
  if(esFechaValida(v)){
    var d=v,hh=d.getUTCHours(),mi=d.getUTCMinutes();
    var dia=d.getUTCFullYear()+"-"+pad(d.getUTCMonth()+1)+"-"+pad(d.getUTCDate());
    return {iso:(hh||mi)?dia+"T"+pad(hh)+":"+pad(mi):dia};
  }
  if(typeof v==="number"&&v>20000&&v<80000){
    /* Número de serie de Excel (días desde 1899-12-30). */
    var ms=Math.round((v-25569)*86400000);
    return leerFecha(new Date(ms));
  }
  var s=texto(v);
  var m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?(?:\s*h)?$/i);
  if(m){
    var y=+m[3],mo=+m[2],da=+m[1];
    var test=new Date(Date.UTC(y,mo-1,da));
    if(test.getUTCFullYear()!==y||test.getUTCMonth()!==mo-1||test.getUTCDate()!==da)return null;
    var base=y+"-"+pad(mo)+"-"+pad(da);
    if(m[4]!=null){
      var h=+m[4],mm=+m[5];if(h>23||mm>59)return null;
      return {iso:base+"T"+pad(h)+":"+pad(mm)};
    }
    return {iso:base};
  }
  m=s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/);
  if(m)return {iso:m[1]+"-"+m[2]+"-"+m[3]+(m[4]?"T"+m[4]+":"+m[5]:"")};
  return null;
}
/* "15 días hábiles tras el fallo" -> {n:15,tipo:"habiles",ancla:"FALLO"} */
var ANCLAS=[[/orden de suministro/,"NOTIFICACION_ORDEN_SUMINISTRO"],
  [/plano/,"PLANO_AREA"],[/firma/,"FIRMA_CONTRATO"],
  [/fallo/,"FALLO"],[/apertura/,"APERTURA"],[/junta/,"JUNTA_ACLARACIONES"],
  [/entrega/,"ENTREGA_BIENES"]];
function leerFechaRelativa(v){
  var s=sinAcentos(texto(v)).toLowerCase();
  var m=s.match(/(\d+)\s*dias?\s*(habiles|naturales)\s*(?:tras|despues de|posteriores? a|a partir de|contados? a partir de)\s*(.+)$/);
  if(!m)return null;
  var ancla="";
  for(var i=0;i<ANCLAS.length;i++)if(ANCLAS[i][0].test(m[3])){ancla=ANCLAS[i][1];break;}
  return {n:+m[1],tipo:m[2],ancla:ancla,texto:texto(v)};
}
/* Num de Compras MX: Excel a veces lo vuelve fecha (7.1 -> 7 de enero). */
function leerNum(v){
  if(v==null)return "";
  if(esFechaValida(v))return v.getUTCDate()+"."+(v.getUTCMonth()+1);
  if(typeof v==="number"){
    /* Serie de fecha de Excel (celda con formato de texto que ya era fecha). */
    if(v>=20000&&v<80000&&Math.floor(v)===v)return leerNum(new Date(Math.round((v-25569)*86400000)));
    return String(v);
  }
  return texto(v);
}
function leerSiNo(v){
  var s=sinAcentos(texto(v)).toUpperCase();
  if(s==="SI"||s==="SÍ"||s==="TRUE"||s==="X")return true;
  if(s==="NO"||s==="FALSE")return false;
  return null;
}
function leerNumero(v){
  if(v==null||v==="")return null;
  if(typeof v==="number")return isFinite(v)?v:null;
  var s=texto(v).replace(/[$,\s]/g,"").replace(/MXN|M\.N\./gi,"");
  if(/^-?\d+(\.\d+)?%$/.test(s))return Number(s.slice(0,-1))/100;
  return /^-?\d+(\.\d+)?$/.test(s)?Number(s):null;
}
function leerTasa(v){
  if(v==null||v==="")return null;
  if(typeof v==="number")return v>1?v/100:v;
  var s=texto(v).replace(/\s/g,"");
  var m=s.match(/^(\d+(?:\.\d+)?)%?$/);
  if(!m)return null;
  var n=Number(m[1]);return n>1?n/100:n;
}
function listaClaves(v){
  return texto(v).split(/[;,]/).map(function(x){return x.trim();}).filter(Boolean);
}
/* Requerimiento_ComprasMX: "no-va" | "sin-espacio" | "claves" | "". La IA a
   veces agrega una nota ("NO VA EN LA PROPUESTA (es el envío)"). */
function tipoRequerimiento(v){
  var s=sinAcentos(texto(v)).toUpperCase();
  if(!s)return "";
  if(s.indexOf("NO VA EN LA PROPUESTA")===0)return "no-va";
  if(s.indexOf("SIN ESPACIO PROPIO")===0)return "sin-espacio";
  return "claves";
}
function esNoEncontrado(v){return typeof v==="string"&&texto(v).toUpperCase()===NO_ENCONTRADO;}

/* ---------- lectura y validación ---------- */
function leerPlantilla(libro){
  var errores=[],avisos=[],noEncontrados=[];
  var hojas=(libro&&libro.hojas)||{};
  var version=texto(libro&&libro.celdas&&libro.celdas["LEEME!A2"]);
  var mv=version.match(/versi[oó]n de plantilla:\s*([\d.]+)/i);
  if(!hojas.LEEME||!mv||mv[1]!==VERSION_PLANTILLA){
    errores.push("Este Excel es de otra versión de la plantilla. Pídele a la IA que use la versión "
      +VERSION_PLANTILLA+".");
    return {ok:false,errores:errores,avisos:avisos,noEncontrados:noEncontrados};
  }
  var faltan=HOJAS_OBLIGATORIAS.filter(function(h){return !hojas[h];});
  if(faltan.length){
    errores.push("Al Excel le faltan estas hojas: "+faltan.join(", ")
      +". Pídele a la IA que use la plantilla completa, sin borrar hojas.");
  }
  Object.keys(HOJAS).forEach(function(nombre){
    var h=hojas[nombre];if(!h)return;
    var falta=HOJAS[nombre].columnas.filter(function(c){return h.encabezados.indexOf(c)<0;});
    if(falta.length)errores.push("En la hoja "+nombre+" faltan las columnas: "+falta.join(", ")
      +". No cambies los encabezados de la fila 1.");
  });
  if(hojas.Licitacion){
    var encL=hojas.Licitacion.encabezados;
    if(encL.indexOf("Campo")<0||encL.indexOf("Valor")<0)
      errores.push("La hoja Licitacion debe tener las columnas Campo y Valor.");
  }
  /* Filas de ejemplo: se avisa y no se carga. */
  var ejemplos=[];
  Object.keys(hojas).forEach(function(nombre){
    if(nombre==="LEEME"||nombre==="Catalogos"||nombre==="Tipos_documento")return;
    hojas[nombre].filas.forEach(function(f){
      var hay=Object.keys(f).some(function(k){
        return k!=="_fila"&&typeof f[k]==="string"&&f[k].toUpperCase().indexOf("(EJEMPLO")>=0;});
      if(hay)ejemplos.push(nombre+" fila "+f._fila);
    });
  });
  if(ejemplos.length){
    errores.push("El Excel todavía trae filas de ejemplo ("+ejemplos.slice(0,5).join("; ")
      +(ejemplos.length>5?"…":"")+"). Pídele a la IA que las borre antes de cargarlo.");
  }
  if(errores.length)return {ok:false,errores:errores,avisos:avisos,noEncontrados:noEncontrados};

  function limpiar(nombreHoja,fila){
    var out={};
    Object.keys(fila).forEach(function(col){
      if(col==="_fila")return;
      var v=fila[col];
      if(esNoEncontrado(v)){
        noEncontrados.push({hoja:nombreHoja,fila:fila._fila,columna:col});
        out[col]=null;return;
      }
      if(COLUMNAS_TEXTO[col]){out[col]=col==="Num"?leerNum(v):
        (v==null?"":(typeof v==="number"?String(v):texto(v)));return;}
      if(COLUMNAS_SINO[col]){var b=leerSiNo(v);out[col]=b;return;}
      if(COLUMNAS_NUMERO[col]){
        var n=leerNumero(v);
        if(n===null&&v!=null&&texto(v)!=="")out[col]=texto(v);else out[col]=n;
        return;
      }
      if(COLUMNAS_FECHA[col]){
        var f=leerFecha(v);out[col]=f?f.iso:(v==null?null:texto(v));return;
      }
      out[col]=v==null?null:(esFechaValida(v)?leerFecha(v).iso:
        (typeof v==="string"?texto(v):v));
    });
    out._fila=fila._fila;
    return out;
  }
  var datos={versionPlantilla:VERSION_PLANTILLA,licitacion:{},fuentesLicitacion:{}};
  hojas.Licitacion.filas.forEach(function(f){
    var campo=texto(f.Campo);if(!campo)return;
    var v=f.Valor;
    if(esNoEncontrado(v)){noEncontrados.push({hoja:"Licitacion",fila:f._fila,columna:campo});v=null;}
    else if(esFechaValida(v))v=leerFecha(v).iso;
    else if(typeof v==="string")v=texto(v);
    datos.licitacion[campo]=(v===""?null:v);
    if(f.Fuente)datos.fuentesLicitacion[campo]=texto(f.Fuente);
  });
  Object.keys(HOJAS).forEach(function(nombre){
    var def=HOJAS[nombre];
    datos[def.clave]=hojas[nombre]?hojas[nombre].filas.map(function(f){
      return limpiar(nombre,f);}):[];
  });
  /* Fechas: interpreta original/vigente/relativa. */
  datos.fechas.forEach(function(ev){
    ev.Evento=texto(ev.Evento).toUpperCase();
    var crudo=hojas.Fechas.filas.filter(function(f){return f._fila===ev._fila;})[0]||{};
    ev.relativa=null;
    ["Fecha_original","Fecha_vigente"].forEach(function(col){
      var v=ev[col];
      if(v&&!/^\d{4}-\d{2}-\d{2}/.test(v)){
        var rel=leerFechaRelativa(v);
        if(rel){if(!ev.relativa)ev.relativa=rel;ev[col]=null;}
        else avisos.push("Fechas fila "+ev._fila+": no se entendió la fecha \""+texto(crudo[col])
          +"\" de "+ev.Evento+". Se guarda como texto y se podrá poner a mano.");
      }
    });
  });
  var numero=texto(datos.licitacion.Numero_procedimiento);
  if(!numero)errores.push("La hoja Licitacion no trae el Numero_procedimiento. Sin ese número no se puede identificar la licitación.");
  /* Llaves repetidas: avisan, no bloquean (salvo apartados y entregables). */
  function repetidas(lista,llaveFn){
    var vistos={},rep=[];
    lista.forEach(function(x){var k=llaveFn(x);if(!k)return;
      if(vistos[k]&&rep.indexOf(k)<0)rep.push(k);vistos[k]=true;});
    return rep;
  }
  var repAp=repetidas(datos.apartados,function(x){return x.Clave;});
  if(repAp.length)errores.push("Hay apartados de Compras MX repetidos: "+repAp.join(", ")+".");
  var repEn=repetidas(datos.entregables,function(x){return x.ID;});
  if(repEn.length)errores.push("Hay documentos por entregar con el mismo ID: "+repEn.join(", ")+".");
  var repFe=repetidas(datos.fechas,function(x){return x.Evento;});
  if(repFe.length)avisos.push("Hay fechas clave repetidas: "+repFe.join(", ")+". Se usa la primera.");
  datos.entregables.forEach(function(e){
    var et=Number(e.Etapa_portal);
    if(!(et>=1&&et<=6)){
      avisos.push("El documento "+(e.ID||"sin ID")+" no trae una etapa del 1 al 6; se pone en la etapa 4.");
      e.Etapa_portal=4;
    }
  });
  /* Entregables que dicen ir a un apartado que no existe. */
  var claves={};datos.apartados.forEach(function(a){if(a.Clave)claves[a.Clave]=true;});
  datos.entregables.forEach(function(e){
    if(tipoRequerimiento(e.Requerimiento_ComprasMX)!=="claves")return;
    listaClaves(e.Requerimiento_ComprasMX).forEach(function(k){
      if(!claves[k])avisos.push("El documento "+e.ID+" dice ir en el apartado "+k
        +", que no está en la hoja Requerimientos_ComprasMX.");
    });
  });
  if(errores.length)return {ok:false,errores:errores,avisos:avisos,noEncontrados:noEncontrados};
  var resumen=resumir(datos);
  return {ok:true,errores:[],avisos:avisos,noEncontrados:noEncontrados,datos:datos,resumen:resumen};
}

function resumir(datos){
  var partidas={},participamos={};
  datos.partidas.forEach(function(p){
    if(p.Partida==null)return;var k=String(p.Partida);
    partidas[k]=true;if(p.Participamos===true)participamos[k]=true;
  });
  var resultados={};
  datos.resultados.forEach(function(r){
    var k=texto(r.Resultado).toUpperCase();if(!k)return;
    resultados[k]=(resultados[k]||0)+1;
  });
  var sumaContratos=datos.contratos.reduce(function(s,c){
    return s+(typeof c.Importe_sin_IVA==="number"?c.Importe_sin_IVA:0);},0);
  return {
    numero:texto(datos.licitacion.Numero_procedimiento),
    nombre:texto(datos.licitacion.Nombre),
    dependencia:texto(datos.licitacion.Dependencia),
    fechas:datos.fechas.length,
    partidas:Object.keys(partidas).length,
    renglones:datos.partidas.length,
    participamos:Object.keys(participamos).length,
    partidasParticipamos:Object.keys(participamos).map(Number).sort(function(a,b){return a-b;}),
    entregables:datos.entregables.length,
    descalifican:datos.entregables.filter(function(e){return e.Desecha_si_falta===true;}).length,
    apartados:datos.apartados.length,
    sinApartado:datos.entregables.filter(function(e){
      return tipoRequerimiento(e.Requerimiento_ComprasMX)==="sin-espacio";}).length,
    puntosCuidado:datos.riesgos.length,
    documentosPublicados:datos.documentosFuente.length,
    contratos:datos.contratos.length,
    sumaContratos:Math.round(sumaContratos*100)/100,
    resultados:resultados
  };
}

function nombreDependencia(dep){
  /* "050GYR - INSTITUTO MEXICANO DEL SEGURO SOCIAL" -> "Instituto Mexicano del Seguro Social" */
  var s=texto(dep).replace(/^[A-Z0-9]+\s*[-–—]\s*/,"");
  return s;
}
function siglasDependencia(dep){
  var s=sinAcentos(nombreDependencia(dep)).toUpperCase();
  if(/SEGURO SOCIAL/.test(s)&&/INSTITUTO MEXICANO/.test(s))return "IMSS";
  if(/ISSSTE|SEGURIDAD Y SERVICIOS SOCIALES/.test(s))return "ISSSTE";
  return "";
}
function fmtMonto(n){
  return "$"+Number(n||0).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
}
/* Frase de "Revisa antes de guardar". */
function resumenEnFrases(resumen){
  var dep=siglasDependencia(resumen.dependencia)||nombreDependencia(resumen.dependencia);
  var partes=[resumen.fechas+(resumen.fechas===1?" fecha clave":" fechas clave"),
    resumen.partidas+(resumen.partidas===1?" partida":" partidas")
      +(resumen.renglones!==resumen.partidas?" ("+resumen.renglones+" renglones por sede)":""),
    resumen.entregables+" documentos por entregar",
    resumen.apartados+" apartados de Compras MX",
    resumen.puntosCuidado+(resumen.puntosCuidado===1?" punto de cuidado":" puntos de cuidado")];
  var frases=["Licitación "+resumen.numero+(dep?" del "+dep:"")+". "+partes.join(", ")+"."];
  if(resumen.participamos)frases.push("Participamos en "+resumen.participamos
    +(resumen.participamos===1?" partida: ":" partidas: ")+resumen.partidasParticipamos.join(", ")+".");
  if(resumen.descalifican)frases.push(resumen.descalifican
    +" documentos nos descalifican si faltan.");
  if(resumen.contratos)frases.push(resumen.contratos+" contratos por "
    +fmtMonto(resumen.sumaContratos)+" sin IVA.");
  var r=resumen.resultados||{},rp=[];
  if(r.ADJUDICADA)rp.push(r.ADJUDICADA+" adjudicadas");
  if(r.DESIERTA)rp.push(r.DESIERTA+" desiertas");
  if(r.CANCELADA)rp.push(r.CANCELADA+" canceladas");
  if(rp.length)frases.push("Resultado del fallo: "+rp.join(", ")+".");
  return frases;
}
/* Etiqueta en palabras para un dato que la IA no encontró. */
function describirNoEncontrado(x){
  var nombres={Licitacion:"Datos de la licitación",Fechas:"Fechas clave",
    Partidas:"Partidas",Entregables:"Documentos por entregar",
    Requerimientos_ComprasMX:"Apartados de Compras MX",Riesgos_Dudas:"Puntos de cuidado",
    Documentos_fuente:"Documentos publicados",Contratos_adjudicados:"Contratos",
    Resultado_partidas:"Resultado",Puntos:"Puntos"};
  return (nombres[x.hoja]||x.hoja)+": "+String(x.columna).replace(/_/g," ")
    +(x.hoja==="Licitacion"?"":" (renglón "+x.fila+" del Excel)");
}

/* ---------- fechas y etapa actual ---------- */
function fechaEvento(ev){return (ev&&(ev.Fecha_vigente||ev.Fecha_original))||"";}
function conHora(iso){return iso&&iso.length===10?iso+"T00:00":iso;}
function eventoPorCodigo(fechas,codigo){
  return (fechas||[]).filter(function(e){return e.Evento===codigo;})[0]||null;
}
/* Etapa actual por fechas (índice 0..5). Antes del límite de preguntas
   (o de la primera junta si no hay límite): 2 (índice 1). */
function etapaPorFechas(fechas,ahoraIso){
  var ahora=conHora(ahoraIso||"");
  function f(cod){return conHora(fechaEvento(eventoPorCodigo(fechas,cod)));}
  var juntas=(fechas||[]).filter(function(e){
    return /^(JUNTA_ACLARACIONES|CIERRE_JUNTA)/.test(e.Evento)&&fechaEvento(e);})
    .map(function(e){return conHora(fechaEvento(e));}).sort();
  var limite=f("LIMITE_PREGUNTAS")||juntas[0]||"";
  var finJuntas=juntas.length?juntas[juntas.length-1]:"";
  var apertura=f("APERTURA"),fallo=f("FALLO");
  if(!ahora)return 1;
  if(fallo&&ahora>=fallo)return 5;
  if(apertura&&ahora>=apertura)return 4;
  if(finJuntas&&ahora>=finJuntas)return 3;
  if(limite&&ahora>=limite)return 2;
  return 1;
}
function zonaHoraria(entidad){
  var k=sinAcentos(texto(entidad)).toUpperCase();
  return ZONAS[k]||"America/Mexico_City";
}
/* "Ahora" en la zona de la licitación como "YYYY-MM-DDTHH:MM". */
function ahoraEnZona(zona,fecha){
  var d=fecha||new Date();
  try{
    var p={};new Intl.DateTimeFormat("en-CA",{timeZone:zona,year:"numeric",month:"2-digit",
      day:"2-digit",hour:"2-digit",minute:"2-digit",hourCycle:"h23"})
      .formatToParts(d).forEach(function(x){p[x.type]=x.value;});
    return p.year+"-"+p.month+"-"+p.day+"T"+p.hour+":"+p.minute;
  }catch(e){return d.toISOString().slice(0,16);}
}
function ddmm(iso){return iso?iso.slice(8,10)+"/"+iso.slice(5,7):"";}

/* ---------- armado de la licitación ---------- */
function nuevoPaso(stageId,clave,titulo,info,extra){
  var p={id:stageId+"-"+clave,title:corto(titulo,240),field:corto(info,240),type:"text",
    value:"",owner:"",dueDate:"",done:false,doneBy:"",doneByEmail:"",doneAt:"",
    table:null,origen:"base"};
  if(extra)Object.keys(extra).forEach(function(k){p[k]=extra[k];});
  return p;
}
/* etapasBase: [{key,name,steps:[[clave,titulo,info],...]}] (LICITACION_DEFAULT_STAGES). */
function armarCarga(datos,opciones){
  opciones=opciones||{};
  var now=opciones.now||new Date().toISOString();
  var actor=String(opciones.actor||"").toLowerCase();
  var actorNombre=opciones.actorNombre||actor;
  datos=consulta().ocultarEnTextos(datos);
  var lic=datos.licitacion||{};
  var numero=texto(lic.Numero_procedimiento);
  var licId="lic-"+idSeguro(numero,100);
  var etapasBase=opciones.etapasBase||[];
  if(etapasBase.length!==6)throw new Error("Faltan las 6 etapas base del portal.");
  var zona=zonaHoraria(lic.Entidad);
  var fechas=datos.fechas||[];
  var junta=eventoPorCodigo(fechas,"JUNTA_ACLARACIONES");
  var apertura=eventoPorCodigo(fechas,"APERTURA");
  function aDateTime(iso){return iso?(iso.length===10?iso+"T00:00":iso.slice(0,16)):"";}
  var decision=texto(lic.Decision_participar);
  var estado=/^SI\b/i.test(sinAcentos(decision))?"Participar":
    (/^NO\b/i.test(decision)?"Descartada":"Por revisar");
  var dep=nombreDependencia(lic.Dependencia);
  var item={id:licId,institucion:corto(dep||lic.Dependencia||"Dependencia sin registrar",160),
    numero:corto(numero,120),objeto:corto(lic.Nombre||"",600),
    juntaAt:aDateTime(fechaEvento(junta)),aperturaAt:aDateTime(fechaEvento(apertura)),
    estado:estado,responsable:"",enlace:"",notas:corto(lic.Descripcion||"",2000),
    createdAt:now,updatedAt:now,estructuraLicitacionVersion:1,stages:[],currentStageId:"",
    origen:"excel"};
  var participamos=resumir(datos).partidasParticipamos;

  var stages=etapasBase.map(function(def){
    var stageId=licId+"-"+def.key;
    return {id:stageId,name:def.name,steps:def.steps.map(function(sd){
      /* Fase 2: el vencimiento lo calcula el portal con las fechas clave
         (licitaciones-fechas.js); aquí no se copia ninguna fecha. */
      return nuevoPaso(stageId,sd[0],sd[1],sd[2]);
    })};
  });
  function stageByKey(k){return stages.filter(function(s){return s.id===licId+"-"+k;})[0];}
  function baseStep(k,clave){
    var st=stageByKey(k);
    return st&&st.steps.filter(function(s){return s.id===st.id+"-"+clave;})[0];
  }
  /* Etapa 1: la hoja Licitacion llena la "Información" de sus pasos. */
  var reg=baseStep("deteccion","registrar");
  if(reg){
    reg.value=corto([numero,dep,lic.Nombre].filter(Boolean).join(" · "),2000);
    reg.done=true;reg.doneBy=actorNombre||"Equipo";reg.doneByEmail=actor;
    reg.doneAt=now.slice(0,10);
  }
  var giro=baseStep("deteccion","giro");
  if(giro&&participamos.length)giro.value="Partidas en que participamos: "+participamos.join(", ");
  var dec=baseStep("deteccion","decision");
  if(dec&&decision)dec.value=corto(decision,2000);

  var porEtapa=["deteccion","bases","junta","propuesta","apertura","fallo"];
  /* Etapa 2: un paso por punto de cuidado DESECHAMIENTO + ALTA. */
  var bases=stageByKey("bases");
  (datos.riesgos||[]).forEach(function(r){
    if(texto(r.Tipo).toUpperCase()!=="DESECHAMIENTO"||texto(r.Prioridad).toUpperCase()!=="ALTA")return;
    bases.steps.push(nuevoPaso(bases.id,"x-"+idSeguro(r.ID||r._fila),"Revisar: "+texto(r.Descripcion),
      [r.Referencia_bases,"Nos puede descalificar"].filter(Boolean).join(" · "),
      {origen:"excel",origenRef:texto(r.ID),origenHoja:"Riesgos_Dudas"}));
  });
  /* Etapa 3: un paso por junta o cierre de junta; preguntas como sub-lista. */
  var juntaSt=stageByKey("junta");
  fechas.forEach(function(ev){
    if(!/^(JUNTA_ACLARACIONES|CIERRE_JUNTA)/.test(ev.Evento))return;
    var f=fechaEvento(ev);var esCierre=/^CIERRE/.test(ev.Evento);
    var titulo=(esCierre?"Revisar el acta del cierre de la junta":"Revisar el acta de la junta")
      +(f?" del "+ddmm(f):"");
    var p=nuevoPaso(juntaSt.id,"x-"+idSeguro(ev.Evento),titulo,
      [ev.Paso_que_vence,ev.Lugar].filter(Boolean).join(" · "),
      {origen:"excel",origenRef:ev.Evento,origenHoja:"Fechas"});
    juntaSt.steps.push(p);
  });
  var preguntas=[];
  (datos.riesgos||[]).forEach(function(r){
    if(r.Pregunta_para_junta)preguntas.push("• "+texto(r.Pregunta_para_junta)+" ("+texto(r.ID)+")");
  });
  (datos.entregables||[]).forEach(function(e){
    if(tipoRequerimiento(e.Requerimiento_ComprasMX)==="sin-espacio")
      preguntas.push("• ¿En qué apartado de Compras MX se sube: "+texto(e.Documento)+"? ("+e.ID+")");
  });
  var enviar=baseStep("junta","enviar-preguntas");
  if(enviar&&preguntas.length)enviar.value=corto("Preguntas para la junta:\n"+preguntas.join("\n"),2000);

  /* Documentos por entregar por apartado. */
  var docsPorClave={};
  (datos.entregables||[]).forEach(function(e){
    if(tipoRequerimiento(e.Requerimiento_ComprasMX)!=="claves")return;
    listaClaves(e.Requerimiento_ComprasMX).forEach(function(k){
      (docsPorClave[k]=docsPorClave[k]||[]).push(e);});
  });
  function resumenDoc(e){
    return {id:texto(e.ID),documento:corto(e.Documento,240),
      obligatorio:e.Obligatorio===true,descalificaSiFalta:e.Desecha_si_falta===true};
  }
  /* Etapa 4: un paso por apartado de Compras MX (orden del Excel). */
  var prop=stageByKey("propuesta");
  var grupos={"LEGAL-ADMINISTRATIVO":"Legal-administrativo","TECNICO":"Técnico",
    "ECONOMICO":"Económico","EXTRA OBLIGATORIO":"Extra obligatorio"};
  (datos.apartados||[]).forEach(function(a){
    var docs=(docsPorClave[a.Clave]||[]).map(resumenDoc);
    var seccion=sinAcentos(texto(a.Seccion)).toUpperCase();
    var nombreCMX=[a.Num,a.Nombre_requerimiento].filter(Boolean).join(" ");
    var titulo=texto(a.Que_subir)||texto(a.Nombre_requerimiento)||a.Clave;
    var info=[a.Clave+" · "+nombreCMX,
      docs.length?"Documentos: "+docs.map(function(d){return d.id;}).join(", "):"",
      a.Nombre_archivo_sugerido?"Archivo: "+a.Nombre_archivo_sugerido:""].filter(Boolean).join(" · ");
    prop.steps.push(nuevoPaso(prop.id,"x-"+idSeguro(a.Clave),titulo,info,{
      origen:"excel",origenRef:texto(a.Clave),origenHoja:"Requerimientos_ComprasMX",
      grupo:grupos[seccion]||texto(a.Seccion),
      apartado:{clave:texto(a.Clave),seccion:texto(a.Seccion),num:texto(a.Num),
        nombre:corto(a.Nombre_requerimiento,240),obligatorio:a.Obligatorio===true,
        nombreArchivo:texto(a.Nombre_archivo_sugerido),documentos:docs},
      descalificaSiFalta:docs.some(function(d){return d.descalificaSiFalta;})}));
  });
  /* Documentos sin apartado (preguntar en la junta) y documentos que no van
     en la propuesta (a su etapa). */
  (datos.entregables||[]).forEach(function(e){
    var req=tipoRequerimiento(e.Requerimiento_ComprasMX);
    var et=Math.min(6,Math.max(1,Number(e.Etapa_portal)||4));
    var info=[e.Que_debe_contener,e.Referencia_bases].filter(Boolean).join(" · ");
    var extra={origen:"excel",origenRef:texto(e.ID),origenHoja:"Entregables",
      descalificaSiFalta:e.Desecha_si_falta===true,documento:resumenDoc(e)};
    if(req==="sin-espacio"){
      extra.grupo="Sin apartado en Compras MX: preguntar en la junta";
      prop.steps.push(nuevoPaso(prop.id,"x-"+idSeguro(e.ID),texto(e.Documento),info,extra));
      return;
    }
    if(req==="claves"&&et===4)return; /* ya va en su apartado */
    if(et===4&&!req){
      extra.grupo="Sin apartado en Compras MX: preguntar en la junta";
      prop.steps.push(nuevoPaso(prop.id,"x-"+idSeguro(e.ID),texto(e.Documento),info,extra));
      return;
    }
    var st=stageByKey(porEtapa[et-1]);
    st.steps.push(nuevoPaso(st.id,"x-"+idSeguro(e.ID),texto(e.Documento),info,extra));
  });
  item.stages=stages;
  var ahora=ahoraEnZona(zona,opciones.ahora?new Date(opciones.ahora):undefined);
  if(opciones.ahoraLocal)ahora=opciones.ahoraLocal;
  item.currentStageId=stages[etapaPorFechas(fechas,ahora)].id;

  var res=resumir(datos);
  var importacionId=opciones.importacionId||("carga-"+now.replace(/[^0-9]/g,"").slice(0,14)
    +"-"+Math.random().toString(36).slice(2,6));
  var arch=opciones.archivo||{};
  item.excel={importacionId:importacionId,
    archivoOriginal:{nombre:texto(arch.nombre),tamano:Number(arch.tamano)||0,
      sha256:texto(arch.sha256)},
    numeroProcedimiento:numero,codigoExpediente:texto(lic.Codigo_expediente),
    dependencia:texto(lic.Dependencia),unidadCompradora:texto(lic.Unidad_compradora),
    entidad:texto(lic.Entidad),zonaHoraria:zona,criterioEvaluacion:texto(lic.Criterio_evaluacion),
    tasaIvaOferta:leerTasa(lic.Tasa_IVA_oferta),decisionParticipar:decision,
    versionPlantilla:datos.versionPlantilla,cargadoEn:now,cargadoPor:actor,
    resumen:{fechas:res.fechas,partidas:res.partidas,renglones:res.renglones,
      participamos:res.participamos,entregables:res.entregables,
      apartados:res.apartados,puntosCuidado:res.puntosCuidado,contratos:res.contratos,
      resultados:datos.resultados.length}};

  /* El portal pasa su ensureStateShape: así lo guardado ya está en la forma
     normalizada y la primera edición no reescribe todos los pasos. */
  if(typeof opciones.normalizar==="function")item=opciones.normalizar(item)||item;
  return {licId:licId,item:item,docs:documentosExcel(datos,item,opciones,now,actor)};
}

/* Partes en bloques de <=300 KB por hoja: pocas escrituras y pocas lecturas. */
function bloques(filas,maxBytes){
  var out=[],cur=[],bytes=2;
  filas.forEach(function(f){
    var b=byteLength(f)+1;
    if(cur.length&&(bytes+b>maxBytes||cur.length>=MAX_FILAS_BLOQUE)){out.push(cur);cur=[];bytes=2;}
    cur.push(f);bytes+=b;
  });
  if(cur.length||!out.length)out.push(cur);
  return out;
}
function sinPrecios(fila){
  var x={};Object.keys(fila).forEach(function(k){if(!COLUMNAS_PRECIO_PROPIO[k])x[k]=fila[k];});
  return x;
}
function consulta(){
  return (typeof module!=="undefined"&&module.exports&&typeof require==="function")
    ?require("./licitaciones-consulta.js"):(typeof window!=="undefined"?window:globalThis).LicitacionesConsulta;
}
function documentosExcel(datos,item,opciones,now,actor){
  var licId=item.id,docs=[];
  var importacionId=item.excel.importacionId;
  /* Fase 6b: si ganamos, el precio ganador es el nuestro: va aparte. */
  var LC=consulta();
  var pub=LC.protegerMontos(datos);
  var hojas={
    licitacion:[{campos:datos.licitacion,fuentes:datos.fuentesLicitacion||{}}],
    fechas:datos.fechas,partidas:datos.partidas.map(sinPrecios),
    entregables:datos.entregables,apartados:datos.apartados,riesgos:datos.riesgos,
    documentosFuente:datos.documentosFuente,contratos:pub.contratos,
    resultados:pub.resultados.map(sinPrecios),puntos:datos.puntos
  };
  Object.keys(hojas).forEach(function(hoja){
    var partes=bloques(hojas[hoja]||[],MAX_BYTES_BLOQUE);
    partes.forEach(function(filas,i){
      var id=hoja+"-"+pad(i+1);
      docs.push({path:"licitaciones/"+licId+"/datosExcel/"+id,kind:"datosExcel",data:{
        id:id,licitacionId:licId,hoja:hoja,parte:i+1,partes:partes.length,
        filas:filas,importacionId:importacionId,versionPlantilla:datos.versionPlantilla,
        actualizadoEn:now,actualizadoPor:actor}});
    });
  });
  /* Precios propios: solo Supervisor/Administrador. */
  var precios={};
  datos.partidas.forEach(function(p){
    if(p.Partida==null||typeof p.Precio_unitario_ofertado!=="number")return;
    precios[String(p.Partida)]={precioUnitario:p.Precio_unitario_ofertado,
      origen:"excel",actualizadoEn:now};
  });
  var nuestroFallo={};
  datos.resultados.forEach(function(r){
    if(r.Partida==null||typeof r.Nuestro_precio_unitario!=="number")return;
    nuestroFallo[String(r.Partida)]=r.Nuestro_precio_unitario;
  });
  var tasa=item.excel.tasaIvaOferta;
  docs.push({path:"preciosLicitaciones/"+licId,kind:"precios",data:{
    licitacionId:licId,moneda:"MXN",
    tasaIva:typeof tasa==="number"?tasa:(typeof opciones.ivaPorDefecto==="number"?opciones.ivaPorDefecto:0.08),
    tasaIvaOrigen:typeof tasa==="number"?"excel":"configuracion",
    partidas:precios,nuestroPrecioFallo:nuestroFallo,reservados:pub.reservados,
    creadoEn:now,actualizadoEn:now,actualizadoPor:actor}});
  /* Excel original byte por byte (puede traer nuestros precios): en
     excelOriginal, que solo leen Supervisor/Administrador. */
  var b64=opciones.archivoBase64;
  if(typeof b64!=="string"||!b64)
    throw new Error("Falta el Excel original; no se guardó nada.");
  var partesB64=[];
  for(var i=0;i<b64.length;i+=MAX_CARACTERES_PARTE_ORIGINAL)
    partesB64.push(b64.slice(i,i+MAX_CARACTERES_PARTE_ORIGINAL));
  var archivo=opciones.archivo||{};
  partesB64.forEach(function(contenido,i){
    var id=importacionId+"-"+pad(i+1);
    docs.push({path:"licitaciones/"+licId+"/excelOriginal/"+id,kind:"excelOriginal",data:{
      id:id,licitacionId:licId,importacionId:importacionId,parte:i+1,partes:partesB64.length,
      nombre:texto(archivo.nombre).slice(0,200)||"excel.xlsx",tamano:Number(archivo.tamano)||0,
      sha256:texto(archivo.sha256),
      mime:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      contenidoBase64:contenido,cargadoPor:actor,cargadoEn:now}});
  });
  item.excel.archivoOriginal.partes=partesB64.length;
  var res=resumir(datos);
  docs.push({path:"licitaciones/"+licId+"/importaciones/"+importacionId,kind:"importacion",data:{
    id:importacionId,licitacionId:licId,tipo:"primera carga",
    archivo:opciones.archivo||{},versionPlantilla:datos.versionPlantilla,
    excelOriginalPartes:partesB64.length,
    /* La suma de contratos incluiría el nuestro: no se guarda aquí. */
    resumen:(function(){var x=clone(res);delete x.sumaContratos;return x;})(),noEncontrados:(opciones.noEncontrados||[]).length,
    avisos:(opciones.avisos||[]).slice(0,50),
    cargadoPor:actor,cargadoEn:now}});
  docs.push({path:"licitaciones/"+licId+"/historial/"+importacionId,kind:"historial",data:{
    id:importacionId,licitacionId:licId,tipo:"carga-excel",
    texto:"Se cargó el Excel de la IA ("+(opciones.archivo&&opciones.archivo.nombre||"plantilla "
      +datos.versionPlantilla)+"): "+resumenEnFrases(res)[0],
    actor:actor,fecha:now,origen:"excel"}});
  return {importacionId:importacionId,extra:docs};
}

/* base64 <-> bytes, igual en navegador y Node. */
function base64DesdeBytes(bytes){
  if(typeof Buffer!=="undefined"&&typeof window==="undefined")
    return Buffer.from(bytes).toString("base64");
  var bin="",paso=0x8000;
  for(var i=0;i<bytes.length;i+=paso)
    bin+=String.fromCharCode.apply(null,bytes.subarray(i,i+paso));
  return btoa(bin);
}
function bytesDesdeBase64(b64){
  if(typeof Buffer!=="undefined"&&typeof window==="undefined")
    return new Uint8Array(Buffer.from(b64,"base64"));
  var bin=atob(b64),out=new Uint8Array(bin.length);
  for(var i=0;i<bin.length;i++)out[i]=bin.charCodeAt(i);
  return out;
}
/* Partes de excelOriginal (en cualquier orden) -> bytes del archivo. */
function unirExcelOriginal(partes){
  var lista=(partes||[]).slice().sort(function(a,b){return a.parte-b.parte;});
  if(!lista.length)throw new Error("No hay Excel original guardado.");
  var total=lista[0].partes;
  if(lista.length!==total||lista.some(function(p,i){return p.parte!==i+1||p.partes!==total;}))
    throw new Error("El Excel original está incompleto ("+lista.length+" de "+total+" partes).");
  return bytesDesdeBase64(lista.map(function(p){return p.contenidoBase64;}).join(""));
}

/* Licitación en memoria + extras -> lista final de documentos Firestore.
   planMigration (licitaciones-fase0.js) arma raíz/etapas/pasos con la
   misma forma que el resto del portal; aquí se quitan sus marcas de
   migración y se agregan datosExcel, precios, importación e historial. */
function documentosFirestore(carga,planMigration,licitacionResumen,opts){
  opts=opts||{};
  var plan=planMigration({licitaciones:[clone(carga.item)],activity:[]},
    {actor:opts.actor||"",now:opts.now});
  var docs=[];
  plan.docs.forEach(function(d){
    if(["licitacion","etapa","paso"].indexOf(d.kind)<0)return;
    var data=clone(d.data);
    delete data.migracionFase0;
    if(d.kind==="licitacion"){
      data.resumen=licitacionResumen(carga.item);
      data.creadoPor=opts.actor||"";data.origen="excel";
    }
    docs.push({path:d.path,kind:d.kind,data:data});
  });
  carga.docs.extra.forEach(function(d){docs.push(d);});
  if(docs.length>MAX_LOTE)throw new Error("La licitación genera "+docs.length
    +" registros y el máximo para guardarla de una sola vez es "+MAX_LOTE+".");
  docs.forEach(function(d){
    if(byteLength(d.data)>900*1024)throw new Error("Un registro de "+d.path
      +" quedó demasiado grande para guardarse.");
  });
  return docs;
}

return {VERSION_PLANTILLA:VERSION_PLANTILLA,MAX_EXCEL_ORIGINAL_BYTES:MAX_EXCEL_ORIGINAL_BYTES,
  MAX_FILAS_BLOQUE:MAX_FILAS_BLOQUE,HOJAS_DATOS:HOJAS_DATOS,
  base64DesdeBytes:base64DesdeBytes,bytesDesdeBase64:bytesDesdeBase64,
  unirExcelOriginal:unirExcelOriginal,HOJAS_OBLIGATORIAS:HOJAS_OBLIGATORIAS,
  HOJAS_OPCIONALES:HOJAS_OPCIONALES,MAX_LOTE:MAX_LOTE,
  TRADUCCION_ESTADO_FECHA:TRADUCCION_ESTADO_FECHA,TRADUCCION_TIPO_RIESGO:TRADUCCION_TIPO_RIESGO,
  NOMBRES_EVENTO:NOMBRES_EVENTO,
  normalizarLibro:normalizarLibro,leerPlantilla:leerPlantilla,resumir:resumir,
  resumenEnFrases:resumenEnFrases,describirNoEncontrado:describirNoEncontrado,
  leerFecha:leerFecha,leerFechaRelativa:leerFechaRelativa,leerNum:leerNum,
  leerTasa:leerTasa,etapaPorFechas:etapaPorFechas,zonaHoraria:zonaHoraria,
  ahoraEnZona:ahoraEnZona,armarCarga:armarCarga,documentosFirestore:documentosFirestore,
  idLicitacion:function(numero){return "lic-"+idSeguro(numero,100);},
  nombreDependencia:nombreDependencia,siglasDependencia:siglasDependencia};
});
