/* Fase 2 Licitaciones: fechas clave, vencimientos, "Hoy", línea de tiempo
   y calendario. Módulo sin DOM ni Firestore (probado en pruebas/).
   Todas las fechas son texto "YYYY-MM-DD" o "YYYY-MM-DDTHH:MM" en la zona
   de la licitación; "hoy" lo da el portal ya calculado en esa zona (o la
   fecha simulada). Nunca se usa la hora del servidor ni la del navegador
   para decidir qué día es.
   - resolverEventos(filasFechas, opciones): fecha vigente > original >
     relativa ("15 días hábiles tras el fallo", encadenadas) > "Por definir".
   - venceDePaso(paso, indiceEtapa, contexto): reglas de la sección
     "Cómo se calculan las fechas" de la especificación.
   - estadoFecha / agenda / hoy / lineaDeTiempo / mes: lo que pinta la página. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesFechas=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";

var NOMBRES={PUBLICACION:"Publicación de la convocatoria",
  LIMITE_PREGUNTAS:"Límite para enviar preguntas",
  JUNTA_ACLARACIONES:"Junta de aclaraciones",CIERRE_JUNTA:"Cierre de la junta",
  APERTURA:"Apertura de proposiciones",OSD:"Ronda de descuentos (OSD)",FALLO:"Fallo",
  RECTIFICACION_FALLO:"Corrección del fallo",FIRMA_CONTRATO:"Firma de contrato",
  ENTREGA_GARANTIA:"Entrega de fianza de cumplimiento",ENTREGA_BIENES:"Entrega de bienes",
  PLANO_AREA:"Entrega del plano del área",GUIAS_MECANICAS:"Entrega de guías mecánicas",
  NOTIFICACION_ORDEN_SUMINISTRO:"Notificación de la Orden de Suministro"};
var NOMBRES_CORTOS={PUBLICACION:"Publicación",LIMITE_PREGUNTAS:"Límite preguntas",
  JUNTA_ACLARACIONES:"Junta",CIERRE_JUNTA:"Cierre junta",APERTURA:"Apertura",OSD:"OSD",
  FALLO:"Fallo",RECTIFICACION_FALLO:"Corrección fallo",FIRMA_CONTRATO:"Firma",
  ENTREGA_GARANTIA:"Fianza",ENTREGA_BIENES:"Entrega",PLANO_AREA:"Plano",
  GUIAS_MECANICAS:"Guías",NOTIFICACION_ORDEN_SUMINISTRO:"Orden de suministro"};
var ANCLA_TEXTO={FALLO:"el fallo",FIRMA_CONTRATO:"la firma del contrato",
  PLANO_AREA:"recibir el plano",NOTIFICACION_ORDEN_SUMINISTRO:"la Orden de Suministro",
  APERTURA:"la apertura",JUNTA_ACLARACIONES:"la junta",ENTREGA_BIENES:"la entrega"};
var MESES=["enero","febrero","marzo","abril","mayo","junio","julio","agosto",
  "septiembre","octubre","noviembre","diciembre"];
var MESES_CORTOS=["ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"];
var DIAS=["domingo","lunes","martes","miércoles","jueves","viernes","sábado"];
var DIAS_CORTOS=["dom","lun","mar","mié","jue","vie","sáb"];

/* ---------- días ---------- */
function pad(n){return (n<10?"0":"")+n;}
function soloDia(iso){return String(iso||"").slice(0,10);}
function esIsoDia(s){return /^\d{4}-\d{2}-\d{2}$/.test(String(s||""));}
function aUTC(dia){var p=dia.split("-");return Date.UTC(+p[0],+p[1]-1,+p[2]);}
function deUTC(ms){var d=new Date(ms);
  return d.getUTCFullYear()+"-"+pad(d.getUTCMonth()+1)+"-"+pad(d.getUTCDate());}
function sumarDias(dia,n){return deUTC(aUTC(dia)+n*86400000);}
function diaSemana(dia){return new Date(aUTC(dia)).getUTCDay();}
function diferenciaDias(a,b){return Math.round((aUTC(soloDia(a))-aUTC(soloDia(b)))/86400000);}
/* N-ésimo lunes (1 = lunes) de un mes. */
function nEsimoDia(anio,mes,diaSem,n){
  var d=new Date(Date.UTC(anio,mes-1,1)),c=0;
  while(true){if(d.getUTCDay()===diaSem&&++c===n)return deUTC(d.getTime());
    d=new Date(d.getTime()+86400000);}
}
/* Descanso obligatorio (Ley Federal del Trabajo, art. 74). El 1 de octubre
   de cada seis años (transmisión del Ejecutivo) también cuenta. Los días
   que publique la dependencia se agregan en Configuración. */
function diasInhabilesLey(anio){
  var lista=[anio+"-01-01",nEsimoDia(anio,2,1,1),nEsimoDia(anio,3,1,3),anio+"-05-01",
    anio+"-09-16",nEsimoDia(anio,11,1,3),anio+"-12-25"];
  if((anio-2024)%6===0)lista.push(anio+"-10-01");
  return lista;
}
function conjuntoInhabiles(extra,anios){
  var set={};
  (anios||[]).forEach(function(a){diasInhabilesLey(a).forEach(function(d){set[d]=true;});});
  (extra||[]).forEach(function(d){if(esIsoDia(d))set[d]=true;});
  return set;
}
function crearCalendario(extra){
  var cache={},extras={};
  (extra||[]).forEach(function(d){if(esIsoDia(d))extras[d]=true;});
  function esInhabil(dia){
    var a=+dia.slice(0,4);
    if(!cache[a]){cache[a]={};diasInhabilesLey(a).forEach(function(d){cache[a][d]=true;});}
    return !!(cache[a][dia]||extras[dia]);
  }
  function esHabil(dia){var w=diaSemana(dia);return w!==0&&w!==6&&!esInhabil(dia);}
  /* n>0: n días hábiles DESPUÉS de dia; n<0: antes. */
  function sumarHabiles(dia,n){
    var d=soloDia(dia),paso=n<0?-1:1,faltan=Math.abs(n);
    while(faltan>0){d=sumarDias(d,paso);if(esHabil(d))faltan--;}
    return d;
  }
  return {esHabil:esHabil,esInhabil:esInhabil,sumarHabiles:sumarHabiles};
}

/* ---------- fechas clave ---------- */
function codigoBase(c){return String(c||"").replace(/_\d+$/,"");}
function nombreEvento(codigo){
  var c=String(codigo||""),base=codigoBase(c),m=c.match(/_(\d+)$/);
  var n=NOMBRES[c]||NOMBRES[base]||c.replace(/_/g," ").toLowerCase();
  if(m&&NOMBRES[base])n+=" ("+m[1]+"ª)";
  return n;
}
function nombreCorto(codigo){
  var c=String(codigo||""),base=codigoBase(c),m=c.match(/_(\d+)$/);
  return (NOMBRES_CORTOS[c]||NOMBRES_CORTOS[base]||nombreEvento(c))+(m&&NOMBRES_CORTOS[base]?" "+m[1]:"");
}
function esFecha(v){return /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2})?$/.test(String(v||""));}
function contarMovimientos(fila,original,vigente){
  var flechas=(String(fila.Fuente||"").match(/→/g)||[]).length;
  if(flechas)return flechas;
  if(original&&vigente&&original!==vigente)return 1;
  return String(fila.Estado_fecha||"").toUpperCase()==="REPROGRAMADA"?1:0;
}
/* filas: datosExcel "fechas" (ya limpiadas por licitaciones-excel.js). */
function resolverEventos(filas,opciones){
  opciones=opciones||{};
  var cal=opciones.calendario||crearCalendario(opciones.inhabiles);
  var lista=[],porCodigo={};
  (filas||[]).forEach(function(f,i){
    var codigo=String(f.Evento||"").toUpperCase().trim();
    if(!codigo||porCodigo[codigo])return;
    var original=esFecha(f.Fecha_original)?f.Fecha_original:"";
    var vigente=esFecha(f.Fecha_vigente)?f.Fecha_vigente:"";
    var estado=String(f.Estado_fecha||"").toUpperCase();
    var ev={codigo:codigo,nombre:nombreEvento(codigo),corto:nombreCorto(codigo),orden:i,
      fecha:vigente||original||"",original:"",movimientos:0,
      estado:estado,aproximada:estado==="ESTIMADA",cancelada:estado==="CANCELADA",
      suspendida:estado==="SUSPENDIDA",relativa:f.relativa||null,porDefinir:"",
      sinLeer:"",lugar:f.Lugar||"",etapa:Number(f.Etapa_portal)||0,
      pasoQueVence:f.Paso_que_vence||"",fuente:f.Fuente||"",calculada:false};
    if(vigente&&original&&vigente!==original)ev.original=original;
    ev.movimientos=ev.original?contarMovimientos(f,original,vigente):
      (estado==="REPROGRAMADA"?contarMovimientos(f,original,vigente):0);
    if(!ev.fecha&&!ev.relativa){
      var crudo=[f.Fecha_vigente,f.Fecha_original].filter(function(x){return x&&!esFecha(x);})[0];
      if(crudo)ev.sinLeer=String(crudo);
    }
    lista.push(ev);porCodigo[codigo]=ev;
  });
  /* Relativas, encadenadas (guías <- plano <- fallo). */
  for(var vuelta=0;vuelta<6;vuelta++){
    lista.forEach(function(ev){
      if(ev.fecha||!ev.relativa||!ev.relativa.ancla)return;
      var ancla=porCodigo[ev.relativa.ancla];
      if(!ancla||!ancla.fecha)return;
      var base=soloDia(ancla.fecha);
      ev.fecha=ev.relativa.tipo==="habiles"?cal.sumarHabiles(base,ev.relativa.n)
        :sumarDias(base,ev.relativa.n);
      ev.calculada=true;ev.aproximada=true;
    });
  }
  lista.forEach(function(ev){
    if(!ev.fecha&&ev.relativa){
      var ancla=ANCLA_TEXTO[ev.relativa.ancla]||nombreEvento(ev.relativa.ancla).toLowerCase();
      ev.porDefinir="Por definir: "+ev.relativa.n+" días "
        +(ev.relativa.tipo==="habiles"?"hábiles":"naturales")+" después "
        +(/^el /.test(ancla)?"del "+ancla.slice(3):"de "+ancla);
    }
  });
  return lista;
}
/* Licitación sin Excel: junta y apertura del encabezado. */
function eventosDeEncabezado(item){
  var l=[];
  if(esFecha(item&&item.juntaAt))l.push({codigo:"JUNTA_ACLARACIONES",nombre:NOMBRES.JUNTA_ACLARACIONES,
    corto:"Junta",fecha:item.juntaAt,etapa:3,original:"",movimientos:0,aproximada:false,
    relativa:null,porDefinir:"",lugar:"",fuente:"Datos de la licitación",estado:""});
  if(esFecha(item&&item.aperturaAt))l.push({codigo:"APERTURA",nombre:NOMBRES.APERTURA,
    corto:"Apertura",fecha:item.aperturaAt,etapa:5,original:"",movimientos:0,aproximada:false,
    relativa:null,porDefinir:"",lugar:"",fuente:"Datos de la licitación",estado:""});
  return l;
}
function evento(eventos,codigo){
  return (eventos||[]).filter(function(e){return e.codigo===codigo&&e.fecha;})[0]||null;
}
function juntas(eventos){
  return (eventos||[]).filter(function(e){
    return /^(JUNTA_ACLARACIONES|CIERRE_JUNTA)/.test(e.codigo)&&e.fecha&&!e.cancelada;})
    .sort(function(a,b){return a.fecha<b.fecha?-1:a.fecha>b.fecha?1:0;});
}

/* ---------- vencimientos de pasos ---------- */
function contexto(eventos,opciones){
  opciones=opciones||{};
  var cal=opciones.calendario||crearCalendario(opciones.inhabiles);
  var lim=evento(eventos,"LIMITE_PREGUNTAS"),js=juntas(eventos);
  var limite=null;
  if(lim)limite={fecha:soloDia(lim.fecha),regla:"Fecha límite para enviar preguntas"};
  else if(js.length)limite={fecha:cal.sumarHabiles(soloDia(js[0].fecha),-2),
    regla:"2 días hábiles antes de la primera junta"};
  var fechasEventos={};
  (eventos||[]).forEach(function(e){if(e.fecha)fechasEventos[soloDia(e.fecha)]=true;});
  return {eventos:eventos||[],cal:cal,limite:limite,juntas:js,fechasEventos:fechasEventos,
    apertura:evento(eventos,"APERTURA"),fallo:evento(eventos,"FALLO"),osd:evento(eventos,"OSD")};
}
function claveBase(paso,etapaId){
  var id=String(paso&&paso.id||""),pre=String(etapaId||"")+"-";
  if(etapaId&&id.indexOf(pre)===0)return id.slice(pre.length);
  return "";
}
function deEvento(ev,regla,desfaseHabiles,cal){
  if(!ev||!ev.fecha)return null;
  var dia=soloDia(ev.fecha);
  if(desfaseHabiles)dia=cal.sumarHabiles(dia,desfaseHabiles);
  return {fecha:dia,regla:regla,aproximada:!!ev.aproximada,evento:ev.codigo};
}
var CLAVES_ETAPA6=[[/fianza|garant/i,"ENTREGA_GARANTIA"],[/plano/i,"PLANO_AREA"],
  [/gu[ií]as?\b/i,"GUIAS_MECANICAS"],[/orden de suministro/i,"NOTIFICACION_ORDEN_SUMINISTRO"],
  [/contrato|firma/i,"FIRMA_CONTRATO"],[/entreg|instal|capacit|bienes/i,"ENTREGA_BIENES"]];
/* paso: {id,title,origenHoja,origenRef}; etapa: {id}; indice 0..5. */
function venceDePaso(paso,etapa,indice,ctx){
  var cal=ctx.cal,k=claveBase(paso,etapa&&etapa.id),titulo=String(paso&&paso.title||"");
  var esExcel=paso&&paso.origen==="excel";
  if(indice===0||indice===1){
    return ctx.limite?{fecha:ctx.limite.fecha,regla:ctx.limite.regla,aproximada:false}:null;
  }
  if(indice===2){
    if(esExcel&&paso.origenHoja==="Fechas"){
      var ev=evento(ctx.eventos,paso.origenRef);
      return deEvento(ev,"1 día hábil después de "+(ev?ev.nombre.toLowerCase():"la junta"),1,cal);
    }
    if(k==="asistir-junta"&&ctx.juntas.length)
      return deEvento(ctx.juntas[0],"Día de la primera junta",0,cal);
    if((k==="acta"||k==="actualizar")&&ctx.juntas.length)
      return deEvento(ctx.juntas[ctx.juntas.length-1],"1 día hábil después de la última junta",1,cal);
    return ctx.limite?{fecha:ctx.limite.fecha,regla:ctx.limite.regla,aproximada:false}:null;
  }
  if(indice===3){
    if(k==="entregar")return deEvento(ctx.apertura,"1 día hábil antes de la apertura (la hora oficial es la de la apertura)",-1,cal);
    return deEvento(ctx.apertura,"3 días hábiles antes de la apertura",-3,cal);
  }
  if(indice===4){
    if(/descuento|\bOSD\b/i.test(titulo)&&ctx.osd)return deEvento(ctx.osd,"Ronda de descuentos (OSD)",0,cal);
    return deEvento(ctx.apertura,"Día de la apertura",0,cal);
  }
  if(indice===5){
    if(k==="fallo")return deEvento(ctx.fallo,"Día del fallo",0,cal);
    if(k==="contrato")return deEvento(evento(ctx.eventos,"FIRMA_CONTRATO"),"Firma de contrato",0,cal);
    if(k==="perdida"||k==="archivo")return null;
    for(var i=0;i<CLAVES_ETAPA6.length;i++){
      if(CLAVES_ETAPA6[i][0].test(titulo)){
        var e6=evento(ctx.eventos,CLAVES_ETAPA6[i][1]);
        if(e6)return deEvento(e6,e6.nombre,0,cal);
      }
    }
    return null;
  }
  return null;
}
/* Fecha que manda: la "Fecha compromiso" que alguien puso a mano; si no hay
   (o es la que el portal copió de una fecha clave al crear la licitación),
   la calculada por las reglas. */
function fechaDePaso(paso,etapa,indice,ctx){
  var calc=venceDePaso(paso,etapa,indice,ctx);
  var manual=esIsoDia(paso&&paso.dueDate)&&!ctx.fechasEventos[paso.dueDate]?paso.dueDate:"";
  if(manual)return {fecha:manual,regla:"Fecha compromiso puesta por el equipo",manual:true,
    aproximada:false,calculada:calc};
  if(calc){calc.manual=false;calc.calculada=calc;return calc;}
  if(esIsoDia(paso&&paso.dueDate))
    return {fecha:paso.dueDate,regla:"Fecha compromiso",manual:true,aproximada:false,calculada:null};
  return null;
}

/* ---------- estado de una fecha (color siempre con texto) ---------- */
function dias(n){return n===1?"1 día":n+" días";}
function estadoFecha(fecha,hoy,opciones){
  opciones=opciones||{};
  if(opciones.cancelada)return {clase:"pasado",texto:"Cancelada"};
  if(opciones.suspendida)return {clase:"aprox",texto:"Suspendida"};
  if(!fecha)return {clase:"aprox",texto:opciones.porDefinir?"Por definir":"Sin fecha"};
  if(opciones.listo)return {clase:"listo",texto:"Listo"};
  var d=diferenciaDias(fecha,hoy);
  var aprox=opciones.aproximada?" · Aproximada":"";
  if(opciones.evento){
    var yaPaso=d<0||(d===0&&fecha.length>10&&hoy.length>10&&fecha.slice(11)<hoy.slice(11));
    if(yaPaso)return {clase:"pasado",texto:"Ya pasó"};
  }else if(d<0)return {clase:"atrasado",texto:"Atrasado "+dias(-d),dias:d};
  if(d===0)return {clase:"pronto",texto:(opciones.evento?"Es hoy":"Vence hoy")+aprox,dias:0,aprox:!!opciones.aproximada};
  if(d<=3)return {clase:"pronto",texto:(d===1?"Vence mañana":"Vence en "+dias(d))+aprox,dias:d,aprox:!!opciones.aproximada};
  if(d<=7)return {clase:"semana",texto:"Vence en "+dias(d)+aprox,dias:d,aprox:!!opciones.aproximada};
  return {clase:"futuro",texto:"Faltan "+dias(d)+aprox,dias:d,aprox:!!opciones.aproximada};
}

/* ---------- agenda: fechas clave + vencimientos agrupados ---------- */
function agenda(item,eventos,ctx,hoy){
  var items=[],porDefinir=[];
  (eventos||[]).forEach(function(ev){
    if(!ev.fecha){
      if(ev.porDefinir||ev.sinLeer)porDefinir.push({tipo:"evento",evento:ev,titulo:ev.nombre,
        texto:ev.porDefinir||("Fecha sin leer: "+ev.sinLeer),etapa:ev.etapa});
      return;
    }
    items.push({tipo:"evento",clave:"ev-"+ev.codigo,fecha:ev.fecha,evento:ev,titulo:ev.nombre,
      corto:ev.corto,subtitulo:[ev.lugar,ev.relativa&&ev.calculada?ev.relativa.texto:""]
        .filter(Boolean).join(" · "),
      aproximada:!!ev.aproximada,etapaIndice:ev.etapa?ev.etapa-1:-1,
      estado:estadoFecha(ev.fecha,hoy,{evento:true,aproximada:ev.aproximada,
        cancelada:ev.cancelada,suspendida:ev.suspendida})});
  });
  var grupos={};
  (item.stages||[]).forEach(function(etapa,i){
    (etapa.steps||[]).forEach(function(paso){
      /* Fase 6a: lo que ya no aparece en el último Excel no vence. */
      if(paso.yaNoAparece)return;
      var v=fechaDePaso(paso,etapa,i,ctx);if(!v)return;
      var clave=v.fecha+"|"+etapa.id+"|"+(paso.done?"1":"0")+"|"+v.regla;
      var g=grupos[clave];
      if(!g){g=grupos[clave]={tipo:"pasos",clave:"p-"+clave,fecha:v.fecha,etapaId:etapa.id,
        etapaIndice:i,etapaNombre:String(etapa.name||"").replace(/^\d+\.\s*/,""),
        regla:v.regla,listo:!!paso.done,pasos:[],aproximada:!!v.aproximada};items.push(g);}
      g.pasos.push({id:paso.id,titulo:paso.title||"Paso sin nombre"});
    });
  });
  items.forEach(function(it){
    if(it.tipo!=="pasos")return;
    var n=it.pasos.length;
    it.titulo=n===1?it.pasos[0].titulo:(n+" pasos de "+it.etapaNombre);
    it.corto=n===1?it.pasos[0].titulo:(n+" pasos");
    it.subtitulo=(n===1?it.etapaNombre+" · ":"")+it.regla;
    it.estado=estadoFecha(it.fecha,hoy,{listo:it.listo,aproximada:it.aproximada});
  });
  items.sort(function(a,b){
    var fa=soloDia(a.fecha),fb=soloDia(b.fecha);
    if(fa!==fb)return fa<fb?-1:1;
    if(a.tipo!==b.tipo)return a.tipo==="evento"?-1:1;
    return (a.fecha<b.fecha)?-1:(a.fecha>b.fecha)?1:0;
  });
  return {items:items,porDefinir:porDefinir};
}
/* Tarjeta de Hoy: atrasado primero (lo más viejo arriba), luego lo próximo. */
/* Máximo 3 renglones: lo atrasado primero, pero si hay algo próximo se
   deja al menos un lugar para lo que viene (que no lo tapen pendientes
   viejos). */
function lo_que_sigue(ag,maximo){
  maximo=maximo||3;
  var vivos=ag.items.filter(function(it){
    return it.estado.clase!=="listo"&&it.estado.clase!=="pasado";});
  var atrasados=vivos.filter(function(it){return it.estado.clase==="atrasado";});
  var proximos=vivos.filter(function(it){return it.estado.clase!=="atrasado";});
  var nA=Math.min(atrasados.length,proximos.length?maximo-1:maximo);
  var mostrar=atrasados.slice(0,nA).concat(proximos.slice(0,maximo-nA));
  var pasosAtrasados=atrasados.reduce(function(n,it){return n+(it.tipo==="pasos"?it.pasos.length:1);},0);
  return {mostrar:mostrar,restantes:Math.max(0,vivos.length-mostrar.length),
    atrasados:atrasados.length,pasosAtrasados:pasosAtrasados};
}

/* ---------- línea de tiempo ---------- */
function cierresEtapas(eventos,ctx){
  var js=ctx.juntas,fin=evento(eventos,"FIRMA_CONTRATO");
  var conFecha=(eventos||[]).filter(function(e){return e.fecha;})
    .map(function(e){return soloDia(e.fecha);}).sort();
  var ultima=conFecha.length?conFecha[conFecha.length-1]:"";
  return [ctx.limite?ctx.limite.fecha:"",ctx.limite?ctx.limite.fecha:"",
    js.length?soloDia(js[js.length-1].fecha):"",
    ctx.apertura?soloDia(ctx.apertura.fecha):"",ctx.fallo?soloDia(ctx.fallo.fecha):"",
    fin?soloDia(fin.fecha):(ultima&&ctx.fallo&&ultima>soloDia(ctx.fallo.fecha)?ultima:"")];
}
function lineaDeTiempo(item,eventos,ctx,hoy){
  var nombres=(item.stages||[]).map(function(s){return String(s.name||"").replace(/^\d+\.\s*/,"");});
  while(nombres.length<6)nombres.push("Etapa "+(nombres.length+1));
  nombres=nombres.slice(0,6);
  var conFecha=(eventos||[]).filter(function(e){return e.fecha;})
    .map(function(e){return soloDia(e.fecha);}).sort();
  var pub=evento(eventos,"PUBLICACION");
  var inicio=pub?soloDia(pub.fecha):(conFecha[0]?sumarDias(conFecha[0],-7):"");
  var c=cierresEtapas(eventos,ctx);
  /* Fechas de corte crecientes; las que faltan se interpolan. */
  var cortes=[inicio].concat(c),conocidos=cortes.filter(Boolean).length;
  var proporcional=conocidos>=3&&!!cortes[0];
  if(proporcional){
    for(var i=1;i<cortes.length;i++){
      if(cortes[i]&&cortes[i]<cortes[i-1])cortes[i]=cortes[i-1];
    }
    var ultimoIdx=0;
    for(var j=1;j<cortes.length;j++){
      if(cortes[j]){
        if(j-ultimoIdx>1){
          var a=aUTC(cortes[ultimoIdx]),b=aUTC(cortes[j]);
          for(var m=ultimoIdx+1;m<j;m++)cortes[m]=deUTC(a+(b-a)*(m-ultimoIdx)/(j-ultimoIdx));
        }
        ultimoIdx=j;
      }
    }
    for(var t=ultimoIdx+1;t<cortes.length;t++)cortes[t]=sumarDias(cortes[t-1],14);
  }
  var anchos=[];
  if(proporcional){
    var total=0,brutos=[];
    for(var s=0;s<6;s++){var len=Math.max(0,diferenciaDias(cortes[s+1],cortes[s]));brutos.push(len);total+=len;}
    var MIN=7;
    brutos=brutos.map(function(x){return total?Math.max(MIN,x*100/total):100/6;});
    var suma=brutos.reduce(function(x,y){return x+y;},0);
    anchos=brutos.map(function(x){return x*100/suma;});
  }else{for(var q=0;q<6;q++)anchos.push(100/6);}
  var bordes=[0];anchos.forEach(function(w){bordes.push(bordes[bordes.length-1]+w);});
  function pct(fecha){
    if(!fecha)return null;
    var dia=soloDia(fecha);
    if(!proporcional)return null;
    if(dia<=cortes[0])return 0;
    for(var k=0;k<6;k++){
      if(dia<=cortes[k+1]){
        var len=diferenciaDias(cortes[k+1],cortes[k]);
        var f=len>0?diferenciaDias(dia,cortes[k])/len:1;
        return bordes[k]+f*(bordes[k+1]-bordes[k]);
      }
    }
    return 100;
  }
  var puntos=(eventos||[]).filter(function(e){return e.fecha;}).map(function(e){
    var p=pct(e.fecha);
    if(p===null){
      var idx=Math.min(5,Math.max(0,(e.etapa||1)-1));
      p=(bordes[idx]+bordes[idx+1])/2;
    }
    return {evento:e,pct:Math.max(0,Math.min(100,p))};
  }).sort(function(a,b){return a.pct-b.pct;});
  /* Etiquetas en hasta tres renglones si quedan muy juntas (el punto
     siempre queda sobre la línea; solo baja el texto). */
  var ultimoPorFila=[-100,-100,-100],SEP=11;
  puntos.forEach(function(p){
    var fila=-1;
    for(var f=0;f<3;f++)if(p.pct-ultimoPorFila[f]>=SEP){fila=f;break;}
    if(fila<0){fila=0;for(var g=1;g<3;g++)if(ultimoPorFila[g]<ultimoPorFila[fila])fila=g;}
    p.fila=fila;ultimoPorFila[fila]=p.pct;
    p.borde=p.pct>90?"der":(p.pct<8?"izq":"");
  });
  var hoyPct=proporcional?pct(hoy):null;
  var actual=-1;
  if(proporcional){for(var z=0;z<6;z++)if(soloDia(hoy)<=cortes[z+1]){actual=z;break;}
    if(actual<0)actual=6;}
  return {proporcional:proporcional,tramos:nombres.map(function(n,k){
      return {nombre:n,indice:k,ancho:anchos[k],desde:proporcional?cortes[k]:"",
        hasta:proporcional?cortes[k+1]:"",estado:actual<0?"":(k<actual?"pasada":k===actual?"actual":"futura")};}),
    puntos:puntos,hoyPct:hoyPct,inicio:proporcional?cortes[0]:"",fin:proporcional?cortes[6]:""};
}

/* ---------- calendario de un mes (lunes a domingo) ---------- */
function mes(anio,mesNum,ag,hoy){
  var primero=anio+"-"+pad(mesNum)+"-01";
  var w=diaSemana(primero),desplazo=(w+6)%7;
  var inicio=sumarDias(primero,-desplazo);
  var porDia={};
  ag.items.forEach(function(it){var d=soloDia(it.fecha);(porDia[d]=porDia[d]||[]).push(it);});
  var semanas=[],d=inicio;
  for(var s=0;s<6;s++){
    var sem=[];
    for(var k=0;k<7;k++){
      sem.push({dia:d,numero:+d.slice(8,10),delMes:+d.slice(5,7)===mesNum,
        hoy:d===soloDia(hoy),items:porDia[d]||[]});
      d=sumarDias(d,1);
    }
    semanas.push(sem);
    if(+d.slice(5,7)!==mesNum&&s>=3)break;
  }
  var lista=Object.keys(porDia).filter(function(x){return x.slice(0,7)===primero.slice(0,7);})
    .sort().map(function(x){return {dia:x,hoy:x===soloDia(hoy),items:porDia[x]};});
  return {anio:anio,mes:mesNum,titulo:MESES[mesNum-1]+" "+anio,semanas:semanas,lista:lista};
}

/* ---------- Fase 3: resumen de agenda guardado en la raíz ----------
   La pantalla de inicio no abre los 94 pasos de cada licitación (serían
   cientos de lecturas). Cuando alguien abre una licitación, el portal
   guarda en resumen.agenda los vencimientos pendientes ya calculados y las
   fechas clave; el estado ("Atrasado", "Vence en N días") se calcula al
   mostrar, así el resumen no cambia cada día. */
function esPasoDeDocumento(paso){
  return paso&&paso.origen==="excel"&&(paso.origenHoja==="Requerimientos_ComprasMX"
    ||/^Sin apartado/.test(String(paso.grupo||"")));
}
function resumenAgenda(item,ag){
  var items=[];
  ag.items.forEach(function(it){
    if(it.tipo==="pasos"){
      if(it.listo)return;
      items.push({t:"p",f:soloDia(it.fecha),tit:it.titulo,corto:it.corto,sub:it.regla,
        st:it.etapaId,ei:it.etapaIndice,p:it.pasos.length===1?it.pasos[0].id:"",n:it.pasos.length,
        ap:!!it.aproximada});
    }else{
      var e=it.evento;
      items.push({t:"e",f:e.fecha,tit:e.nombre,corto:e.corto,sub:e.lugar||"",c:e.codigo,
        ap:!!e.aproximada,x:e.cancelada?"c":(e.suspendida?"s":"")});
    }
  });
  items=items.slice(0,80);
  var etapa4=(item.stages||[])[3],docs=[],deExcel=true;
  if(etapa4){
    docs=etapa4.steps.filter(function(p){return esPasoDeDocumento(p)&&!p.yaNoAparece;});
    /* Sin Excel no hay apartados: se cuentan los pasos de la etapa 4 y la
       tarjeta lo dice así ("pasos de la propuesta"), no "documentos". */
    if(!docs.length){docs=etapa4.steps.slice();deExcel=false;}
  }
  return {v:1,items:items,deExcel:deExcel,docsTotal:docs.length,
    docsFaltan:docs.filter(function(x){return !x.done;}).length,
    porDefinir:ag.porDefinir.map(function(p){return {tit:p.titulo,txt:p.texto};}).slice(0,20)};
}
/* Resumen guardado -> renglones con estado de hoy, como agenda(). */
function agendaDeResumen(res,hoy,extra){
  var items=[];
  ((res&&res.items)||[]).forEach(function(r){
    var it;
    if(r.t==="p"){
      it={tipo:"pasos",fecha:r.f,titulo:r.tit,corto:r.corto,subtitulo:r.sub,etapaId:r.st,
        etapaIndice:r.ei,pasos:r.p?[{id:r.p,titulo:r.tit}]:new Array(r.n||1).fill({id:""}),
        aproximada:!!r.ap,listo:false};
      it.estado=estadoFecha(r.f,hoy,{aproximada:r.ap});
    }else{
      it={tipo:"evento",fecha:r.f,titulo:r.tit,corto:r.corto,subtitulo:r.sub,aproximada:!!r.ap,
        evento:{codigo:r.c,nombre:r.tit,corto:r.corto,aproximada:!!r.ap}};
      it.estado=estadoFecha(r.f,hoy,{evento:true,aproximada:r.ap,cancelada:r.x==="c",suspendida:r.x==="s"});
    }
    if(extra)Object.keys(extra).forEach(function(k){it[k]=extra[k];});
    items.push(it);
  });
  return {items:items,porDefinir:((res&&res.porDefinir)||[]).map(function(p){
    var x={titulo:p.tit,texto:p.txt};if(extra)Object.keys(extra).forEach(function(k){x[k]=extra[k];});return x;})};
}
/* Esta semana: lo atrasado primero (lo más viejo arriba) y luego lo de
   los próximos 7 días, en orden de fecha. */
function estaSemana(items,hoy,dias){
  var limite=sumarDias(soloDia(hoy),dias||7);
  var atrasados=[],proximos=[];
  items.forEach(function(it){
    var c=it.estado.clase;
    if(c==="listo"||c==="pasado")return;
    if(c==="atrasado"){atrasados.push(it);return;}
    if(it.fecha&&soloDia(it.fecha)<=limite)proximos.push(it);
  });
  function porFecha(a,b){return a.fecha<b.fecha?-1:a.fecha>b.fecha?1:0;}
  return atrasados.sort(porFecha).concat(proximos.sort(porFecha));
}
/* Próxima fecha clave que no ha pasado. */
function proximaFecha(items){
  var ev=items.filter(function(it){return it.tipo==="evento"&&it.estado.clase!=="pasado"
    &&it.estado.clase!=="listo"&&it.estado.texto!=="Cancelada";});
  ev.sort(function(a,b){return a.fecha<b.fecha?-1:a.fecha>b.fecha?1:0;});
  return ev[0]||null;
}
/* "LA-50-GYR-050GYR003-T-129-2026" -> "T-129". */
function numeroCorto(numero){
  var s=String(numero||"").trim(),m=s.match(/(?:^|-)([A-Z]{1,3}-\d{1,5})-\d{4}$/i);
  if(m)return m[1].toUpperCase();
  m=s.match(/([A-Z]{1,3}-?\d{2,6})$/i);
  return m?m[1].toUpperCase():(s.length>18?s.slice(-18):s);
}

/* ---------- textos ---------- */
function textoHoy(hoy){
  var d=soloDia(hoy);
  return "Hoy es "+DIAS[diaSemana(d)]+" "+(+d.slice(8,10))+" de "+MESES[+d.slice(5,7)-1]+" de "+d.slice(0,4);
}
function fmtDia(iso,conAnio){
  var d=soloDia(iso);if(!esIsoDia(d))return "";
  return DIAS_CORTOS[diaSemana(d)]+" "+(+d.slice(8,10))+" "+MESES_CORTOS[+d.slice(5,7)-1]
    +(conAnio?" "+d.slice(0,4):"");
}
function fmtHora(iso){
  if(String(iso||"").length<16)return "";
  var h=+iso.slice(11,13),m=iso.slice(14,16),ap=h<12?"a.m.":"p.m.";
  var h12=h%12===0?12:h%12;return h12+":"+m+" "+ap;
}
function fmtFechaHora(iso,conAnio){
  var h=fmtHora(iso);return fmtDia(iso,conAnio)+(h?" · "+h:"");
}

return {NOMBRES:NOMBRES,MESES:MESES,DIAS_CORTOS:DIAS_CORTOS,
  diasInhabilesLey:diasInhabilesLey,crearCalendario:crearCalendario,
  sumarDias:sumarDias,diferenciaDias:diferenciaDias,diaSemana:diaSemana,
  resolverEventos:resolverEventos,eventosDeEncabezado:eventosDeEncabezado,
  nombreEvento:nombreEvento,contexto:contexto,venceDePaso:venceDePaso,
  fechaDePaso:fechaDePaso,estadoFecha:estadoFecha,agenda:agenda,
  loQueSigue:lo_que_sigue,lineaDeTiempo:lineaDeTiempo,mes:mes,
  textoHoy:textoHoy,fmtDia:fmtDia,fmtHora:fmtHora,fmtFechaHora:fmtFechaHora,
  resumenAgenda:resumenAgenda,agendaDeResumen:agendaDeResumen,estaSemana:estaSemana,
  proximaFecha:proximaFecha,numeroCorto:numeroCorto,esPasoDeDocumento:esPasoDeDocumento};
});
