/* Fase 6a Licitaciones: actualizar una licitación con un Excel nuevo.
   Módulo sin DOM ni Firestore (probado en pruebas/prueba-actualizar.js).
   - queCambia(viejos, nuevos): qué trae de distinto el Excel nuevo,
     empatando cada hoja por su llave (Fechas por Evento, Entregables por
     ID, apartados por Clave, Partidas por Partida + Renglon, Resultado
     por Partida, Contratos por Licitante, Riesgos por ID, Documentos
     fuente por Archivos).
   - fusionar(viejo, nuevo): la licitación que queda. Lo que trae el
     Excel se actualiza; lo que hicieron las personas no se toca
     (palomitas, responsable, comentarios, ligas, fecha puesta a mano,
     información escrita, documentos palomeados, pasos a mano). Lo que
     ya no viene en el Excel no se borra: queda marcado yaNoAparece.
   - fusionarPrecios: los precios capturados en el portal mandan. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesActualizar=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";

function clone(x){return x==null?x:JSON.parse(JSON.stringify(x));}
/* JSON con llaves ordenadas: para saber si algo cambió de verdad. */
function estable(x){
  if(Array.isArray(x))return "["+x.map(estable).join(",")+"]";
  if(x&&typeof x==="object")return "{"+Object.keys(x).sort().map(function(k){
    return x[k]===undefined?"":JSON.stringify(k)+":"+estable(x[k]);}).filter(Boolean).join(",")+"}";
  return JSON.stringify(x===undefined?null:x);
}
function txt(v){return v==null?"":String(v).trim();}
function igual(a,b){return JSON.stringify(a==null?null:a)===JSON.stringify(b==null?null:b);}
function porLlave(filas,fn){
  var m={},orden=[];
  (filas||[]).forEach(function(f){
    var k=fn(f);if(k==null||k==="")return;
    if(!m[k])orden.push(k);
    m[k]=f;
  });
  return {m:m,orden:orden};
}

/* Hojas guardadas en datosExcel (bloques) -> mismas llaves que leerPlantilla. */
function datosDeBloques(bloques,importacionId){
  var todos=(bloques||[]).filter(Boolean);
  var lista=todos.filter(function(b){return b.importacionId===importacionId;});
  if(!lista.length&&todos.length){
    var ult=todos.map(function(b){return String(b.importacionId||"");}).sort().pop();
    lista=todos.filter(function(b){return String(b.importacionId||"")===ult;});
  }
  var out={fechas:[],partidas:[],entregables:[],apartados:[],riesgos:[],documentosFuente:[],
    contratos:[],resultados:[],puntos:[],licitacion:{}};
  lista.slice().sort(function(a,b){return (a.parte||0)-(b.parte||0);}).forEach(function(b){
    if(b.hoja==="licitacion"){var f=(b.filas||[])[0];if(f&&f.campos)out.licitacion=f.campos;return;}
    if(out[b.hoja])(b.filas||[]).forEach(function(f){out[b.hoja].push(f);});
  });
  return out;
}

/* Fecha efectiva de un evento (vigente > original > relativa). */
function fechaEvento(f){
  if(!f)return null;
  if(f.Fecha_vigente)return String(f.Fecha_vigente);
  if(f.Fecha_original)return String(f.Fecha_original);
  return null;
}
function relativaTexto(f){
  var r=f&&f.relativa;
  if(!r)return "";
  return r.texto||[r.cantidad,r.tipo,r.desde].filter(Boolean).join(" ");
}
function cantidadFila(f){
  var v=[f.Cant_fija,f.Cant_max,f.Cant_min].filter(function(x){return typeof x==="number";})[0];
  return v==null?null:v;
}
function quitaPrecios(f){var c=clone(f)||{};delete c.Precio_unitario_ofertado;delete c.Nuestro_precio_unitario;delete c._fila;return c;}

function queCambia(viejos,nuevos){
  viejos=viejos||{};nuevos=nuevos||{};
  var r={fechasMovidas:[],fechasNuevas:[],fechasConFecha:[],fechasQuitadas:[],
    docsNuevos:[],docsQuitados:[],docsRenombrados:[],docsCambianEtapa:[],
    apartadosNuevos:[],apartadosQuitados:[],apartadosCambiados:[],
    partidasNuevas:[],partidasQuitadas:[],cantidadesCambiadas:[],
    resultadosNuevos:[],resultadosCambiados:[],contratosNuevos:[],
    riesgosNuevos:[],riesgosQuitados:[],documentosFuenteNuevos:[]};
  /* Fechas por Evento. */
  var fv=porLlave(viejos.fechas,function(f){return txt(f.Evento);}),
    fn=porLlave(nuevos.fechas,function(f){return txt(f.Evento);});
  fn.orden.forEach(function(k){
    var a=fv.m[k],b=fn.m[k];
    if(!a){r.fechasNuevas.push({evento:k,fecha:fechaEvento(b),relativa:relativaTexto(b)});return;}
    var fa=fechaEvento(a),fb=fechaEvento(b);
    if(fa&&fb&&fa!==fb)r.fechasMovidas.push({evento:k,antes:fa,despues:fb,estado:txt(b.Estado_fecha)});
    else if(!fa&&fb)r.fechasConFecha.push({evento:k,despues:fb,antes:relativaTexto(a)});
    else if(fa&&!fb&&relativaTexto(b))r.fechasMovidas.push({evento:k,antes:fa,despues:null,relativa:relativaTexto(b)});
  });
  fv.orden.forEach(function(k){if(!fn.m[k])r.fechasQuitadas.push({evento:k,fecha:fechaEvento(fv.m[k])});});
  /* Entregables por ID. */
  var ev=porLlave(viejos.entregables,function(f){return txt(f.ID);}),
    en=porLlave(nuevos.entregables,function(f){return txt(f.ID);});
  en.orden.forEach(function(k){
    var a=ev.m[k],b=en.m[k];
    if(!a){r.docsNuevos.push({id:k,documento:txt(b.Documento),descalifica:b.Desecha_si_falta===true,
      etapa:b.Etapa_portal});return;}
    if(txt(a.Documento)!==txt(b.Documento))r.docsRenombrados.push({id:k,antes:txt(a.Documento),despues:txt(b.Documento)});
    if(a.Etapa_portal!==b.Etapa_portal)r.docsCambianEtapa.push({id:k,documento:txt(b.Documento),antes:a.Etapa_portal,despues:b.Etapa_portal});
  });
  ev.orden.forEach(function(k){if(!en.m[k])r.docsQuitados.push({id:k,documento:txt(ev.m[k].Documento)});});
  /* Apartados por Clave. */
  var av=porLlave(viejos.apartados,function(f){return txt(f.Clave);}),
    an=porLlave(nuevos.apartados,function(f){return txt(f.Clave);});
  an.orden.forEach(function(k){
    var a=av.m[k],b=an.m[k];
    if(!a){r.apartadosNuevos.push({clave:k,queSubir:txt(b.Que_subir)});return;}
    if(txt(a.Que_subir)!==txt(b.Que_subir)||txt(a.Entregables)!==txt(b.Entregables)
      ||txt(a.Nombre_archivo_sugerido)!==txt(b.Nombre_archivo_sugerido))
      r.apartadosCambiados.push({clave:k,queSubir:txt(b.Que_subir)});
  });
  av.orden.forEach(function(k){if(!an.m[k])r.apartadosQuitados.push({clave:k,queSubir:txt(av.m[k].Que_subir)});});
  /* Partidas por Partida + Renglon (se resume por partida). */
  function llaveP(f){return f.Partida==null?null:String(f.Partida)+"|"+(f.Renglon==null?"":String(f.Renglon));}
  var pv=porLlave(viejos.partidas,llaveP),pn=porLlave(nuevos.partidas,llaveP);
  var partV={},partN={};
  pv.orden.forEach(function(k){partV[k.split("|")[0]]=true;});
  pn.orden.forEach(function(k){partN[k.split("|")[0]]=true;});
  Object.keys(partN).forEach(function(p){if(!partV[p])r.partidasNuevas.push(Number(p));});
  Object.keys(partV).forEach(function(p){if(!partN[p])r.partidasQuitadas.push(Number(p));});
  var cant={};
  pn.orden.forEach(function(k){
    var a=pv.m[k],b=pn.m[k];if(!a)return;
    var ca=cantidadFila(a),cb=cantidadFila(b);
    if(ca!==cb){var p=k.split("|")[0];
      cant[p]=cant[p]||{partida:Number(p),antes:0,despues:0};}
  });
  Object.keys(cant).forEach(function(p){
    var sum=function(src){var t=0;src.orden.forEach(function(k){if(k.split("|")[0]===p)t+=cantidadFila(src.m[k])||0;});return t;};
    cant[p].antes=sum(pv);cant[p].despues=sum(pn);
    if(cant[p].antes!==cant[p].despues)r.cantidadesCambiadas.push(cant[p]);
  });
  ["partidasNuevas","partidasQuitadas"].forEach(function(k){r[k].sort(function(a,b){return a-b;});});
  r.cantidadesCambiadas.sort(function(a,b){return a.partida-b.partida;});
  /* Resultado por Partida. */
  var rv=porLlave(viejos.resultados,function(f){return f.Partida==null?null:String(f.Partida);}),
    rn=porLlave(nuevos.resultados,function(f){return f.Partida==null?null:String(f.Partida);});
  rn.orden.forEach(function(k){
    var a=rv.m[k],b=rn.m[k];
    var item={partida:Number(k),resultado:txt(b.Resultado),ganador:txt(b.Licitante_ganador),
      participamos:b.Participamos===true,nuestro:txt(b.Nuestro_resultado)};
    if(!a)r.resultadosNuevos.push(item);
    else if(!igual(quitaPrecios(a),quitaPrecios(b)))r.resultadosCambiados.push(item);
  });
  /* Contratos por Licitante. */
  var cv=porLlave(viejos.contratos,function(f){return txt(f.Licitante);}),
    cn=porLlave(nuevos.contratos,function(f){return txt(f.Licitante);});
  cn.orden.forEach(function(k){if(!cv.m[k])r.contratosNuevos.push({licitante:k,numero:txt(cn.m[k].Numero_contrato),
    nuestro:cn.m[k].Es_nuestro===true});});
  /* Riesgos por ID. */
  var qv=porLlave(viejos.riesgos,function(f){return txt(f.ID);}),
    qn=porLlave(nuevos.riesgos,function(f){return txt(f.ID);});
  qn.orden.forEach(function(k){if(!qv.m[k])r.riesgosNuevos.push({id:k,descripcion:txt(qn.m[k].Descripcion)});});
  qv.orden.forEach(function(k){if(!qn.m[k])r.riesgosQuitados.push({id:k,descripcion:txt(qv.m[k].Descripcion)});});
  /* Documentos publicados por Archivos. */
  var dv=porLlave(viejos.documentosFuente,function(f){return txt(f.Archivos);}),
    dn=porLlave(nuevos.documentosFuente,function(f){return txt(f.Archivos);});
  dn.orden.forEach(function(k){if(!dv.m[k])r.documentosFuenteNuevos.push({archivos:k,tipo:txt(dn.m[k].Tipo_documento),
    descripcion:txt(dn.m[k].Descripcion),queCambia:txt(dn.m[k].Que_cambia)});});
  r.total=Object.keys(r).reduce(function(n,k){return Array.isArray(r[k])?n+r[k].length:n;},0);
  r.hayCambios=r.total>0;
  return r;
}

/* Frase corta para el aviso al guardar ("3 fechas cambiaron, 2 documentos nuevos"). */
function plural(n,uno,varios){return n+" "+(n===1?uno:varios);}
function resumenCorto(c){
  var p=[];
  var nf=c.fechasMovidas.length+c.fechasConFecha.length;
  if(nf)p.push(plural(nf,"fecha cambió","fechas cambiaron"));
  if(c.docsNuevos.length)p.push(plural(c.docsNuevos.length,"documento nuevo","documentos nuevos"));
  if(c.docsQuitados.length)p.push(plural(c.docsQuitados.length,"documento ya no aparece","documentos ya no aparecen"));
  if(c.apartadosNuevos.length)p.push(plural(c.apartadosNuevos.length,"apartado nuevo","apartados nuevos"));
  if(c.partidasQuitadas.length)p.push(plural(c.partidasQuitadas.length,"partida ya no aparece","partidas ya no aparecen"));
  if(c.resultadosNuevos.length)p.push(plural(c.resultadosNuevos.length,"resultado nuevo","resultados nuevos"));
  if(c.contratosNuevos.length)p.push(plural(c.contratosNuevos.length,"contrato nuevo","contratos nuevos"));
  return p.length?p.join(", "):(c.hayCambios?"cambios menores":"sin cambios");
}

/* ---------- Fusión ---------- */
var CAMPOS_PERSONA=["id","value","owner","dueDate","done","doneBy","doneByEmail","doneAt","table",
  "comments","docs","docsListos","eliminado"];
function esDeExcel(s){return s&&s.origen==="excel";}
function llaveRef(s){return s&&s.origenHoja&&s.origenRef?s.origenHoja+"|"+s.origenRef:"";}
function soloFecha(v){return String(v||"").slice(0,10);}

/* viejo: licitación completa guardada (con etapas, pasos, comentarios y
   ligas). nuevo: la que arma el Excel nuevo (armarCarga). cambios: queCambia.
   Regresa {item, conteo}. */
function fusionar(viejo,nuevo,cambios,opts){
  opts=opts||{};
  var item=clone(viejo),cuenta={actualizados:0,nuevos:0,yaNoAparecen:0,regresan:0,
    infoConservada:0,fechasLiberadas:0,movidos:0};
  var importacionId=nuevo.excel&&nuevo.excel.importacionId||"";
  /* Raíz: solo lo que es del Excel. */
  ["juntaAt","aperturaAt"].forEach(function(k){if(nuevo[k])item[k]=nuevo[k];});
  var hist=(viejo.excel&&viejo.excel.historialFechas)||{};
  item.excel=clone(nuevo.excel);
  item.excel.historialFechas=clone(hist);
  item.excel.primeraCarga=(viejo.excel&&(viejo.excel.primeraCarga||viejo.excel.cargadoEn))||"";
  (cambios&&cambios.fechasMovidas||[]).concat(cambios&&cambios.fechasConFecha||[]).forEach(function(m){
    var l=item.excel.historialFechas[m.evento]=(item.excel.historialFechas[m.evento]||[]).slice(-19);
    l.push({antes:m.antes||null,despues:m.despues||null,importacionId:importacionId,en:opts.ahora||""});
  });
  if(nuevo.currentStageId)item.currentStageId=nuevo.currentStageId;
  item.updatedAt=opts.ahora||item.updatedAt;
  /* Fechas que se movieron: una fecha de vencimiento copiada de la fecha
     vieja se libera para que tome la nueva. */
  var fechasViejas={};
  (cambios&&cambios.fechasMovidas||[]).forEach(function(m){if(m.antes)fechasViejas[soloFecha(m.antes)]=true;});
  /* Índice de pasos viejos. */
  var porId={},porRef={},dondeId={};
  (item.stages||[]).forEach(function(st){
    (st.steps||[]).forEach(function(s){porId[s.id]=s;dondeId[s.id]=st.id;var r=llaveRef(s);if(r)porRef[r]=s;});
  });
  var vistos={};
  var etapasPorId={};(item.stages||[]).forEach(function(st){etapasPorId[st.id]=st;});
  (nuevo.stages||[]).forEach(function(stN){
    var stV=etapasPorId[stN.id];
    if(!stV){stV=clone(stN);stV.steps=[];item.stages.push(stV);etapasPorId[stN.id]=stV;}
    (stN.steps||[]).forEach(function(sN){
      if(!esDeExcel(sN))return;
      var sV=porId[sN.id]||porRef[llaveRef(sN)];
      if(sV&&esDeExcel(sV)){
        vistos[sV.id]=true;
        var antes=estable(sV);
        Object.keys(sN).forEach(function(k){
          if(CAMPOS_PERSONA.indexOf(k)>=0)return;
          sV[k]=clone(sN[k]);
        });
        Object.keys(sV).forEach(function(k){
          if(CAMPOS_PERSONA.indexOf(k)<0&&!(k in sN)&&k!=="yaNoAparece"&&k!=="yaNoApareceDesde")delete sV[k];
        });
        /* Información: si la persona no la tocó (vacía o igual), toma la del Excel. */
        if(txt(sN.value)&&txt(sV.value)!==txt(sN.value)){
          if(!txt(sV.value)||txt(sV.value)===txt(sV.valorExcel))sV.value=sN.value;
          else cuenta.infoConservada++;
        }
        if(txt(sN.value))sV.valorExcel=sN.value;
        if(sV.yaNoAparece){delete sV.yaNoAparece;delete sV.yaNoApareceDesde;cuenta.regresan++;}
        /* Cambió de etapa en el Excel: se mueve con todo lo de la persona. */
        if(dondeId[sV.id]!==stN.id){
          var desde=etapasPorId[dondeId[sV.id]];
          if(desde)desde.steps=desde.steps.filter(function(x){return x!==sV;});
          stV.steps.push(sV);dondeId[sV.id]=stN.id;cuenta.movidos++;
        }
        if(estable(sV)!==antes)cuenta.actualizados++;
      }else if(!sV){
        var nuevoPaso=clone(sN);
        if(txt(nuevoPaso.value))nuevoPaso.valorExcel=nuevoPaso.value;
        /* Va después del último paso del Excel de esa etapa. */
        var ult=-1;stV.steps.forEach(function(x,i){if(esDeExcel(x))ult=i;});
        stV.steps.splice(ult+1,0,nuevoPaso);
        porId[nuevoPaso.id]=nuevoPaso;dondeId[nuevoPaso.id]=stN.id;vistos[nuevoPaso.id]=true;
        cuenta.nuevos++;
      }
    });
  });
  /* Lo del Excel anterior que ya no viene: se marca, no se borra. Y una
     fecha de vencimiento igual a la fecha vieja de un evento que se movió
     (la copió el portal) se libera para que tome la nueva. */
  (item.stages||[]).forEach(function(st){
    (st.steps||[]).forEach(function(s){
      if(s.dueDate&&fechasViejas[soloFecha(s.dueDate)]){s.dueDate="";cuenta.fechasLiberadas++;}
      if(!esDeExcel(s)||vistos[s.id])return;
      if(!s.yaNoAparece){s.yaNoAparece=true;s.yaNoApareceDesde=importacionId;cuenta.yaNoAparecen++;}
    });
  });
  return {item:item,conteo:cuenta};
}

/* Precios: lo capturado en el portal manda; el Excel solo llena huecos. */
function fusionarPrecios(viejo,nuevo,ivaPorDefecto){
  viejo=viejo||{};nuevo=nuevo||{};
  var partidas=clone(viejo.partidas||{});
  Object.keys(nuevo.partidas||{}).forEach(function(k){
    if(partidas[k]&&partidas[k].origen==="portal")return;
    partidas[k]=clone(nuevo.partidas[k]);
  });
  var tasa,origen;
  if(viejo.tasaIvaOrigen==="portal"&&typeof viejo.tasaIva==="number"){tasa=viejo.tasaIva;origen="portal";}
  else if(nuevo.tasaIvaOrigen==="excel"&&typeof nuevo.tasaIva==="number"){tasa=nuevo.tasaIva;origen="excel";}
  else if(typeof viejo.tasaIva==="number"){tasa=viejo.tasaIva;origen=viejo.tasaIvaOrigen||"configuracion";}
  else{tasa=typeof nuevo.tasaIva==="number"?nuevo.tasaIva:(typeof ivaPorDefecto==="number"?ivaPorDefecto:0.08);
    origen=nuevo.tasaIvaOrigen||"configuracion";}
  var out=Object.assign({},clone(viejo),{
    licitacionId:nuevo.licitacionId||viejo.licitacionId,moneda:viejo.moneda||nuevo.moneda||"MXN",
    partidas:partidas,tasaIva:tasa,tasaIvaOrigen:origen,
    nuestroPrecioFallo:Object.assign({},viejo.nuestroPrecioFallo||{},nuevo.nuestroPrecioFallo||{}),
    actualizadoEn:nuevo.actualizadoEn||viejo.actualizadoEn,actualizadoPor:nuevo.actualizadoPor||viejo.actualizadoPor});
  delete out.migracionFase0;
  if(!out.creadoEn)out.creadoEn=nuevo.creadoEn||nuevo.actualizadoEn||"";
  return out;
}

/* Bloques de datosExcel del Excel anterior que el nuevo ya no usa: se
   vacían (las reglas no dejan borrarlos a Supervisor). */
function bloquesSobrantes(idsViejos,idsNuevos){
  var n={};(idsNuevos||[]).forEach(function(i){n[i]=true;});
  return (idsViejos||[]).filter(function(i){return !n[i];});
}

/* Frases para "Qué cambia" (grupos con título y renglones). fmt(fecha)->texto. */
function grupos(c,fmt,nombreEvento){
  fmt=fmt||function(x){return x||"Por definir";};
  nombreEvento=nombreEvento||function(e){return e;};
  var g=[];
  function add(titulo,lista,fn,tono){if(lista.length)g.push({titulo:titulo,tono:tono||"",renglones:lista.map(fn)});}
  add("Fechas que se movieron",c.fechasMovidas,function(m){
    return nombreEvento(m.evento)+": "+fmt(m.antes)+" → "+(m.despues?fmt(m.despues):"Por definir ("+m.relativa+")");},"aviso");
  add("Fechas que ya tienen día",c.fechasConFecha,function(m){return nombreEvento(m.evento)+": "+fmt(m.despues);},"aviso");
  add("Fechas nuevas",c.fechasNuevas,function(m){return nombreEvento(m.evento)+": "+(m.fecha?fmt(m.fecha):"Por definir");});
  add("Documentos nuevos",c.docsNuevos,function(d){return d.id+" · "+d.documento+(d.descalifica?" (si falta, nos descalifican)":"");});
  add("Documentos que cambiaron de nombre (revisa que sea el mismo)",c.docsRenombrados,function(d){
    return d.id+": “"+d.antes+"” → “"+d.despues+"”";},"aviso");
  add("Documentos que cambian de etapa",c.docsCambianEtapa,function(d){return d.id+" · "+d.documento+": etapa "+d.antes+" → "+d.despues;});
  add("Documentos que ya no aparecen (quedan en gris, no se borran)",c.docsQuitados,function(d){return d.id+" · "+d.documento;},"gris");
  add("Apartados de Compras MX nuevos",c.apartadosNuevos,function(a){return a.clave+" · "+a.queSubir;});
  add("Apartados de Compras MX que cambiaron",c.apartadosCambiados,function(a){return a.clave+" · "+a.queSubir;});
  add("Apartados que ya no aparecen (quedan en gris)",c.apartadosQuitados,function(a){return a.clave+" · "+a.queSubir;},"gris");
  add("Partidas que ya no aparecen (canceladas)",c.partidasQuitadas.length?[c.partidasQuitadas]:[],function(l){return "Partidas "+l.join(", ");},"gris");
  add("Partidas nuevas",c.partidasNuevas.length?[c.partidasNuevas]:[],function(l){return "Partidas "+l.join(", ");});
  add("Cantidades que cambiaron",c.cantidadesCambiadas,function(p){return "Partida "+p.partida+": "+p.antes+" → "+p.despues;},"aviso");
  add("Resultados nuevos",c.resultadosNuevos,function(x){return "Partida "+x.partida+": "+(x.resultado||"sin resultado")
    +(x.ganador?" · "+x.ganador:"")+(x.participamos&&x.nuestro?" · nosotros: "+x.nuestro:"");});
  add("Resultados que cambiaron",c.resultadosCambiados,function(x){return "Partida "+x.partida+": "+(x.resultado||"sin resultado")+(x.ganador?" · "+x.ganador:"");},"aviso");
  add("Contratos nuevos",c.contratosNuevos,function(x){return x.licitante+(x.numero?" · "+x.numero:"")+(x.nuestro?" (nuestro)":"");});
  add("Puntos de cuidado nuevos",c.riesgosNuevos,function(x){return x.id+" · "+x.descripcion;});
  add("Puntos de cuidado que ya no aparecen",c.riesgosQuitados,function(x){return x.id+" · "+x.descripcion;},"gris");
  add("Documentos publicados nuevos",c.documentosFuenteNuevos,function(x){
    return (x.tipo?x.tipo+": ":"")+(x.descripcion||x.archivos)+(x.queCambia?" — "+x.queCambia:"");});
  return g;
}

return {datosDeBloques:datosDeBloques,queCambia:queCambia,resumenCorto:resumenCorto,grupos:grupos,
  fusionar:fusionar,fusionarPrecios:fusionarPrecios,bloquesSobrantes:bloquesSobrantes,
  CAMPOS_PERSONA:CAMPOS_PERSONA};
});
