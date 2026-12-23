/* Fase 4 Licitaciones: apartados de Compras MX en la etapa 4.
   Módulo sin DOM ni Firestore (probado en pruebas/prueba-apartados.js).
   - Cada apartado es un paso de la etapa 4 con paso.apartado = {clave,
     seccion, num, nombre, obligatorio, nombreArchivo, documentos:[{id,
     documento, obligatorio, descalificaSiFalta}]} (lo arma la carga del
     Excel, Fase 1).
   - La palomita de cada documento vive en paso.docsListos = {"E-002":
     {por, email, en}}. Un documento que va en dos apartados (E-002 en
     LA-03 y LA-14) se palomea una vez y queda igual en ambos.
   - Un apartado queda listo cuando todos sus documentos están listos y
     tiene al menos una liga del PDF (en plan gratuito no se suben archivos).
   - Compras MX acepta nombres de archivo de máximo 15 caracteres. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesApartados=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";

var SIN_APARTADO="Sin apartado en Compras MX: preguntar en la junta";
var ORDEN_GRUPOS=["Legal-administrativo","Técnico","Económico","Extra obligatorio"];
var MAX_NOMBRE=15;

function esApartado(paso){return !!(paso&&paso.apartado&&paso.apartado.clave);}
function esSinApartado(paso){return !!(paso&&/^Sin apartado/.test(String(paso.grupo||"")));}
/* ¿La etapa se pinta agrupada como Compras MX? */
function etapaAgrupada(etapa){
  return !!(etapa&&(etapa.steps||[]).some(function(p){return esApartado(p)||esSinApartado(p);}));
}
function ligasDe(paso){
  return (paso&&paso.docs||[]).filter(function(d){return d&&(d.url||d.kind==="file"||d.kind==="image");});
}
function docListo(paso,id){
  var m=paso&&paso.docsListos;
  return !!(m&&typeof m==="object"&&m[id]);
}

/* Estado de un apartado (o de un documento sin apartado). */
function estado(paso){
  if(esApartado(paso)){
    var ap=paso.apartado;
    var docs=(ap.documentos||[]).map(function(d){
      var marca=paso.docsListos&&paso.docsListos[d.id];
      return {id:d.id,documento:d.documento||d.id,obligatorio:d.obligatorio!==false,
        descalificaSiFalta:!!d.descalificaSiFalta,listo:!!marca,marca:marca||null};
    });
    var listos=docs.filter(function(d){return d.listo;}).length;
    var ligas=ligasDe(paso).length;
    var faltanDocs=docs.length-listos;
    var listoCalc=faltanDocs===0&&ligas>0;
    return {tipo:"apartado",clave:ap.clave,docs:docs,total:docs.length,listos:listos,
      faltanDocs:faltanDocs,ligas:ligas,faltaLiga:ligas===0,listoCalculado:listoCalc,
      listo:!!paso.done,opcional:ap.obligatorio===false,
      descalificaPendientes:docs.filter(function(d){return d.descalificaSiFalta&&!d.listo;}).length,
      descalifica:docs.some(function(d){return d.descalificaSiFalta;})};
  }
  var d=paso&&paso.documento;
  return {tipo:esSinApartado(paso)?"sin-apartado":"paso",clave:"",docs:[],total:0,listos:0,
    faltanDocs:0,ligas:ligasDe(paso).length,faltaLiga:false,listoCalculado:!!(paso&&paso.done),
    listo:!!(paso&&paso.done),opcional:false,
    descalifica:!!(paso&&(paso.descalificaSiFalta||(d&&d.descalificaSiFalta))),
    descalificaPendientes:(paso&&!paso.done&&(paso.descalificaSiFalta||(d&&d.descalificaSiFalta)))?1:0};
}

/* Qué le falta a un apartado, en palabras. */
function queFalta(est){
  if(est.tipo!=="apartado")return [];
  var f=[];
  if(est.faltanDocs)f.push(est.faltanDocs===1?"falta 1 documento por palomear"
    :"faltan "+est.faltanDocs+" documentos por palomear");
  if(est.faltaLiga)f.push("falta la liga del PDF");
  return f;
}

/* Grupos de la etapa: generales (pasos de siempre) y los de Compras MX
   en el orden de la proposición; "Sin apartado" al final. */
function grupos(etapa){
  var generales=[],porNombre={},orden=[];
  (etapa&&etapa.steps||[]).forEach(function(p,i){
    var g=esApartado(p)?(p.grupo||p.apartado.seccion||"Otros apartados")
      :esSinApartado(p)?SIN_APARTADO:"";
    if(!g){generales.push({paso:p,indice:i});return;}
    if(!porNombre[g]){porNombre[g]={nombre:g,pasos:[],sinApartado:g===SIN_APARTADO};orden.push(g);}
    porNombre[g].pasos.push({paso:p,indice:i});
  });
  orden.sort(function(a,b){
    function peso(n){if(n===SIN_APARTADO)return 99;var i=ORDEN_GRUPOS.indexOf(n);return i<0?50:i;}
    return peso(a)-peso(b);
  });
  var lista=orden.map(function(n){
    var g=porNombre[n];
    /* Fase 6a: lo que ya no aparece en el último Excel no cuenta. */
    var vigentes=g.pasos.filter(function(x){return !x.paso.yaNoAparece;});
    g.total=vigentes.length;
    g.listos=vigentes.filter(function(x){return x.paso.done;}).length;
    g.descalificaPendientes=vigentes.reduce(function(s,x){return s+estado(x.paso).descalificaPendientes;},0);
    g.slug=n.toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"");
    return g;
  });
  return {generales:generales,grupos:lista};
}

/* Resumen de la etapa para el encabezado de "Apartados de Compras MX". */
function resumenEtapa(etapa){
  var ap=0,apListos=0,desc={},descListos={};
  (etapa&&etapa.steps||[]).forEach(function(p){
    if(p.yaNoAparece)return;
    if(esApartado(p)){
      ap++;if(p.done)apListos++;
      estado(p).docs.forEach(function(d){
        if(!d.descalificaSiFalta)return;
        desc[d.id]=true;if(d.listo)descListos[d.id]=true;
      });
    }else if(esSinApartado(p)){
      var d=p.documento||{};
      if(d.descalificaSiFalta||p.descalificaSiFalta){
        var id=d.id||p.id;desc[id]=true;if(p.done)descListos[id]=true;
      }
    }
  });
  var nd=Object.keys(desc).length,ndl=Object.keys(descListos).length;
  return {apartados:ap,apartadosListos:apListos,descalifican:nd,descalificanListos:ndl,
    descalificanFaltan:nd-ndl};
}

/* Otros apartados donde va cada documento de este paso. */
function otrosApartados(item,paso){
  var r={};
  if(!esApartado(paso))return r;
  var ids={};(paso.apartado.documentos||[]).forEach(function(d){ids[d.id]=true;});
  (item&&item.stages||[]).forEach(function(et){
    (et.steps||[]).forEach(function(p){
      if(p===paso||p.id===paso.id||!esApartado(p))return;
      (p.apartado.documentos||[]).forEach(function(d){
        if(ids[d.id])(r[d.id]=r[d.id]||[]).push({clave:p.apartado.clave,pasoId:p.id,etapaId:et.id});
      });
    });
  });
  return r;
}
/* Apartados que comparten algún documento con este (para la liga). */
function apartadosHermanos(item,paso){
  var o=otrosApartados(item,paso),vistos={},r=[];
  Object.keys(o).forEach(function(k){o[k].forEach(function(x){
    if(!vistos[x.pasoId]){vistos[x.pasoId]=true;r.push(x);}});});
  return r;
}

/* Palomea (o quita) un documento en todos los apartados donde va.
   Regresa los pasos que cambiaron. */
function marcarDocumento(item,docId,listo,actor,ahora){
  var cambiados=[];
  (item&&item.stages||[]).forEach(function(et){
    (et.steps||[]).forEach(function(p){
      if(!esApartado(p))return;
      if(!(p.apartado.documentos||[]).some(function(d){return d.id===docId;}))return;
      var m=(p.docsListos&&typeof p.docsListos==="object")?Object.assign({},p.docsListos):{};
      if(listo){
        if(m[docId])return;
        m[docId]={por:String(actor&&actor.nombre||"").slice(0,160),
          email:String(actor&&actor.email||"").slice(0,200),en:String(ahora||"").slice(0,30)};
      }else{
        if(!m[docId])return;
        delete m[docId];
      }
      p.docsListos=m;
      cambiados.push({paso:p,etapa:et});
    });
  });
  return cambiados;
}

/* Deja la palomita del apartado igual a lo calculado (todos los
   documentos listos + al menos una liga). Solo para apartados. Con
   direccion "subir" (se palomeó un documento o se agregó una liga) solo
   completa; con "bajar" (se quitó algo) solo regresa a pendiente. Así una
   palomita puesta a mano no se pierde por palomear otro documento.
   Regresa "completado", "pendiente" o "" si no cambió. */
function sincronizarListo(paso,actor,hoy,direccion){
  if(!esApartado(paso))return "";
  var e=estado(paso);
  if(e.listoCalculado&&!paso.done&&direccion!=="bajar"){
    paso.done=true;paso.doneBy=String(actor&&actor.nombre||"");
    paso.doneByEmail=String(actor&&actor.email||"");paso.doneAt=hoy||"";
    return "completado";
  }
  if(!e.listoCalculado&&paso.done&&direccion!=="subir"){
    paso.done=false;paso.doneBy="";paso.doneByEmail="";paso.doneAt="";
    return "pendiente";
  }
  return "";
}

/* Nombre de archivo para Compras MX. */
function esNombreDeArchivo(n){return /\.[a-z0-9]{2,5}$/i.test(String(n||"").trim());}
function nombreValido(n){
  n=String(n||"").trim();
  return !!n&&n.length<=MAX_NOMBRE&&!/[\\/:*?"<>|]/.test(n);
}
function proponerNombre(nombre,clave){
  var ext=(String(nombre||"").match(/\.[a-z0-9]{2,5}$/i)||[".pdf"])[0].toLowerCase();
  var base=String(clave||"").replace(/[^A-Za-z0-9]/g,"").toUpperCase();
  if(!base)base=String(nombre||"archivo").replace(/\.[a-z0-9]{2,5}$/i,"")
    .normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/[^A-Za-z0-9]/g,"");
  return base.slice(0,MAX_NOMBRE-ext.length)+ext;
}
/* Lo que se muestra como "Nombre del archivo" del apartado. */
function nombreDelApartado(paso){
  if(!esApartado(paso))return {nombre:"",nota:"",valido:true};
  var ap=paso.apartado,n=String(ap.nombreArchivo||"").trim();
  if(!n)return {nombre:proponerNombre("",ap.clave),nota:"Nombre propuesto por el portal",valido:true,propuesto:true};
  if(!esNombreDeArchivo(n))return {nombre:"",nota:n,valido:true};
  if(nombreValido(n))return {nombre:n,nota:"",valido:true};
  return {nombre:proponerNombre(n,ap.clave),nota:"El nombre del Excel (“"+n+"”) tiene "+n.length
    +" caracteres; Compras MX acepta máximo "+MAX_NOMBRE+".",valido:false,original:n,propuesto:true};
}

/* Lista para subir a Compras MX: un renglón por apartado, en orden. */
function listaParaSubir(item){
  var filas=[];
  (item&&item.stages||[]).forEach(function(et){
    var g=grupos(et);
    g.grupos.forEach(function(gr){
      if(gr.sinApartado)return;
      gr.pasos.forEach(function(x){
        if(x.paso.yaNoAparece)return;
        var p=x.paso,ap=p.apartado,e=estado(p),nom=nombreDelApartado(p);
        filas.push({grupo:gr.nombre,clave:ap.clave,num:ap.num||"",nombreCMX:ap.nombre||"",
          queSubir:p.title||"",archivo:nom.nombre,notaArchivo:nom.nota,listo:!!p.done,
          opcional:ap.obligatorio===false,faltan:queFalta(e),
          ligas:ligasDe(p).filter(function(d){return d.url;}).map(function(d){
            return {titulo:d.title||d.url,url:d.url};})});
      });
    });
  });
  return filas;
}
function textoListaParaSubir(item,filas){
  filas=filas||listaParaSubir(item);
  var lineas=["Lista para subir a Compras MX"+(item&&item.numero?" · "+item.numero:"")],grupo="";
  filas.forEach(function(f){
    if(f.grupo!==grupo){grupo=f.grupo;lineas.push("","== "+grupo+" ==");}
    lineas.push((f.listo?"[✓] ":"[ ] ")+f.clave+" ("+[f.num,f.nombreCMX].filter(Boolean).join(" ")+")"
      +(f.archivo?" → "+f.archivo:"")+(f.opcional?" · opcional":""));
    lineas.push("    "+f.queSubir);
    f.ligas.forEach(function(l){lineas.push("    "+l.titulo+": "+l.url);});
    if(!f.listo&&f.faltan.length)lineas.push("    Pendiente: "+f.faltan.join(" y "));
  });
  return lineas.join("\n");
}

return {SIN_APARTADO:SIN_APARTADO,ORDEN_GRUPOS:ORDEN_GRUPOS,MAX_NOMBRE:MAX_NOMBRE,
  esApartado:esApartado,esSinApartado:esSinApartado,etapaAgrupada:etapaAgrupada,
  ligasDe:ligasDe,docListo:docListo,estado:estado,queFalta:queFalta,grupos:grupos,
  resumenEtapa:resumenEtapa,otrosApartados:otrosApartados,apartadosHermanos:apartadosHermanos,
  marcarDocumento:marcarDocumento,sincronizarListo:sincronizarListo,
  esNombreDeArchivo:esNombreDeArchivo,nombreValido:nombreValido,proponerNombre:proponerNombre,
  nombreDelApartado:nombreDelApartado,listaParaSubir:listaParaSubir,
  textoListaParaSubir:textoListaParaSubir};
});
