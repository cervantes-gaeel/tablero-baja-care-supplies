/* Fase 0 Licitaciones en plan gratuito: respaldo JSON descargable,
   migración idempotente a Firestore y conteos. Sin Storage/Blaze.
   Adjuntos nuevos: solo liga. Embebidos previos: metadata en
   adjuntos/{id} y contenido aparte en adjuntosContenido/{id}.
   storagePath queda reservado para activar Storage sin rehacer IDs.
   v51: contenido nuevo solo migración admin antes de activar, con
   marca de migración + respaldo verificable en reglas. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesFase0=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";
function clone(v){return v==null?v:JSON.parse(JSON.stringify(v));}
function isObj(v){return !!v&&typeof v==="object"&&!Array.isArray(v);}
function canonical(v){
  if(Array.isArray(v))return v.map(canonical);
  if(isObj(v)){var o={};Object.keys(v).sort().forEach(function(k){
    if(v[k]!==undefined)o[k]=canonical(v[k]);});return o;}
  return v;
}
function stableStringify(v){return JSON.stringify(canonical(v));}
function byteLength(v){
  var s=typeof v==="string"?v:stableStringify(v);
  if(typeof TextEncoder!=="undefined")return new TextEncoder().encode(s).length;
  return Buffer.byteLength(s,"utf8");
}
async function sha256(text){
  if(typeof crypto!=="undefined"&&crypto.subtle&&typeof TextEncoder!=="undefined"){
    var buf=await crypto.subtle.digest("SHA-256",new TextEncoder().encode(text));
    return Array.from(new Uint8Array(buf)).map(function(b){
      return b.toString(16).padStart(2,"0");}).join("");
  }
  return require("crypto").createHash("sha256").update(text).digest("hex");
}
function safeDocId(raw,fallback){
  var id=String(raw||fallback||"registro").trim()
    .replace(/\//g,"_").replace(/^\.+$/,"_").slice(0,240);
  return id||fallback||"registro";
}
function safeFileName(raw){
  var n=String(raw||"archivo").split(/[\\/]/).pop()
    .replace(/[^\w.\- áéíóúÁÉÍÓÚñÑ()]/g,"_").slice(0,120);
  return n||"archivo";
}
function dataUrlParts(src){
  if(typeof src!=="string")return null;
  var m=src.match(/^data:([^;,]+)?(;base64)?,([\s\S]*)$/);
  if(!m)return null;
  return {mime:m[1]||"application/octet-stream",base64:!!m[2],data:m[3]||""};
}
function attachmentData(doc){
  if(!doc)return null;
  var src=doc.data||doc.src||"";
  var p=dataUrlParts(src);
  return p&&p.base64&&p.data.length>=4?p:null;
}
var MAX_CONTENIDO_FIRESTORE_BYTES=900*1024;
function countsFromLicitaciones(list){
  var c={licitaciones:0,etapas:0,pasos:0,palomitas:0,comentarios:0,
    adjuntos:0,adjuntosArchivo:0,adjuntosLiga:0,adjuntosContenido:0,
    responsables:0,
    responsablesDistintos:[]};
  var names={};
  (Array.isArray(list)?list:[]).forEach(function(item){
    if(!item)return;c.licitaciones++;
    if(String(item.responsable||"").trim()){
      c.responsables++;names[String(item.responsable).trim()]=true;}
    (item.stages||[]).forEach(function(stage){
      c.etapas++;
      (stage.steps||[]).forEach(function(step){
        c.pasos++;if(step.done)c.palomitas++;
        if(String(step.owner||"").trim()){
          c.responsables++;names[String(step.owner).trim()]=true;}
        c.comentarios+=(step.comments||[]).length;
        (step.docs||[]).forEach(function(doc){
          c.adjuntos++;
          if(attachmentData(doc)||doc.contenidoRef||doc.proveedor==="firestore"){
            c.adjuntosArchivo++;c.adjuntosContenido++;
          }else if(doc.proveedor==="storage"||
              (doc.storagePath&&doc.kind!=="link"))c.adjuntosArchivo++;
          else c.adjuntosLiga++;
        });
      });
    });
  });
  c.responsablesDistintos=Object.keys(names).sort(function(a,b){
    return a.localeCompare(b,"es");});
  return c;
}
function countsEqual(a,b){
  return ["licitaciones","etapas","pasos","palomitas","comentarios",
    "adjuntos","adjuntosArchivo","adjuntosLiga","adjuntosContenido",
    "responsables"]
    .every(function(k){return Number(a&&a[k]||0)===Number(b&&b[k]||0);})
    &&stableStringify(a&&a.responsablesDistintos||[])===
      stableStringify(b&&b.responsablesDistintos||[]);
}
function oldDocumentBreakdown(data){
  data=data||{};var multi=data.multiproyectos||{};
  var parts={
    total:byteLength(data),
    multiproyectos:byteLength(multi),
    proyectos:byteLength(multi.projects||[]),
    programas:byteLength(multi.programasCatalogo||[]),
    licitaciones:byteLength(multi.licitaciones||[]),
    actividad:byteLength(multi.activity||[]),
    usuariosRoles:byteLength(data.usuariosRoles||{}),
    otros:0
  };
  var known=parts.proyectos+parts.programas+parts.licitaciones+
    parts.actividad+parts.usuariosRoles;
  parts.otros=Math.max(0,parts.total-known);
  parts.limiteSeguridad=880*1024;
  parts.margenSeguridad=parts.limiteSeguridad-parts.total;
  parts.sinLicitaciones=parts.total-parts.licitaciones;
  parts.margenSinLicitaciones=parts.limiteSeguridad-parts.sinLicitaciones;
  return parts;
}
var HOLIDAYS={
  "2026":["2026-01-01","2026-02-02","2026-03-16","2026-05-01",
    "2026-09-16","2026-11-16","2026-12-25"],
  "2027":["2027-01-01","2027-02-01","2027-03-15","2027-05-01",
    "2027-09-16","2027-11-15","2027-12-25"]
};
function defaultConfig(){
  return {
    version:2,fuenteDatos:"anterior",modoArchivos:"liga",
    storageHabilitado:false,viejoLicitacionesBloqueado:false,
    diasInhabiles:HOLIDAYS["2026"].concat(HOLIDAYS["2027"]),
    ivaPorDefecto:0.08, /* editable por Administrador */
    reglasVencimiento:{
      etapas1y2:"limitePreguntas_o_2DiasHabilesAntesPrimeraJunta",
      enviarPreguntas:"limitePreguntas",
      revisarActaJunta:"1DiaHabilDespuesJunta",
      apartadosEtapa4:"3DiasHabilesAntesApertura",
      firmarEnviar:"1DiaHabilAntesApertura",
      rondaDescuentos:"fechaOSD",
      etapa6:"fechaRelativaPropia"
    },
    limitesArchivos:{contenidoFirestoreBytes:MAX_CONTENIDO_FIRESTORE_BYTES,
      pdfBytesFuturoStorage:25*1024*1024,excelBytesFuturoStorage:2*1024*1024,
      imagenBytesFuturoStorage:10*1024*1024,
      avisoTotalBytesFuturoStorage:4*1024*1024*1024}
  };
}

var TEXT_SAVE_DELAY_MS=2800;
var MAX_BATCH_WRITES=450;
function licitacionResumen(item){
  var etapas=0,pasos=0,completados=0,etapaActual="",fechasPendientes=[];
  (item&&item.stages||[]).forEach(function(stage){
    /* Fase 6a: lo que ya no aparece en el último Excel no cuenta. */
    var vig=(stage.steps||[]).filter(function(x){return !x.yaNoAparece;});
    etapas++;var total=vig.length;
    var done=vig.filter(function(x){return x.done;}).length;
    pasos+=total;completados+=done;
    vig.forEach(function(x){if(!x.done&&x.dueDate)fechasPendientes.push(x.dueDate);});
    if(!etapaActual&&(!total||done<total))etapaActual=stage.name||"";
  });
  return {etapas:etapas,pasos:pasos,completados:completados,fechasPendientes:fechasPendientes,
    etapaActual:etapaActual||(pasos?"Todas las etapas completadas":"Sin pasos todavía")};
}
function createDebouncedSaver(delayMs,save,timers){
  timers=timers||{setTimeout:setTimeout,clearTimeout:clearTimeout};
  var timer=null,pending=false,lastArgs=null;
  function run(){timer=null;if(!pending)return;pending=false;
    var args=lastArgs||[];lastArgs=null;return save.apply(null,args);}
  return {
    schedule:function(){pending=true;lastArgs=Array.prototype.slice.call(arguments);
      if(timer)timers.clearTimeout(timer);
      timer=timers.setTimeout(run,delayMs);},
    flush:function(){if(timer)timers.clearTimeout(timer);return run();},
    cancel:function(){if(timer)timers.clearTimeout(timer);timer=null;pending=false;lastArgs=null;},
    pending:function(){return pending;}
  };
}
function hashString(text){
  var h1=0x811c9dc5,h2=0x01000193;
  for(var i=0;i<text.length;i++){var c=text.charCodeAt(i);
    h1=Math.imul(h1^c,0x01000193)>>>0;
    h2=Math.imul(h2+c+i,0x85ebca6b)>>>0;}
  return h1.toString(16).padStart(8,"0")+h2.toString(16).padStart(8,"0");
}
function normalizedForHash(data){
  var copy=clone(data||{});
  delete copy.migracionFase0;delete copy.respaldoId;
  delete copy.migracionContenido;delete copy.origenMigracion;
  delete copy.migradoEn;delete copy.migradoPor;
  return copy;
}
function docHash(data){return hashString(stableStringify(normalizedForHash(data)));}
function diffDocs(previousHashes,docs,knownPaths,opts){
  opts=opts||{};previousHashes=previousHashes||{};
  var present={},ops=[],nextHashes={};
  (docs||[]).forEach(function(doc){
    if(!doc||!doc.path)return;
    present[doc.path]=true;
    var hash=docHash(doc.data);nextHashes[doc.path]=hash;
    if(previousHashes[doc.path]!==hash)
      ops.push({type:"set",path:doc.path,data:clone(doc.data),
        merge:opts.merge!==false,kind:doc.kind||""});
  });
  (knownPaths||Object.keys(previousHashes)).forEach(function(path){
    if(present[path])return;
    if(/\/adjuntosContenido\//.test(path))
      ops.push({type:"delete",path:path,kind:"adjuntoContenido"});
    else ops.push({type:"set",path:path,merge:true,kind:"eliminado",
      data:{eliminado:true,actualizadoEn:opts.now||new Date().toISOString()}});
  });
  return {ops:ops,present:present,nextHashes:nextHashes};
}
/* v62: un Colaborador solo puede escribir lo que sus reglas permiten. Al
   borrar algo, el plan renumera "orden" en lo demás; si eso iba en el lote,
   las reglas negaban TODO, también su palomita. Aquí se parte de lo que hay
   guardado y solo se cambia lo suyo. Sirve para Licitaciones y Proyectos. */
var CAMPOS_COLABORADOR={
  raiz:["resumen","currentStageId","updatedAt"],
  pasos:["value","owner","dueDate","done","doneBy","doneByEmail","doneAt","table","updatedAt","docsListos"]};
function limitarColaborador(docs,remotos,email){
  remotos=remotos||{};email=String(email||"").trim().toLowerCase();
  var out=[];
  (docs||[]).forEach(function(d){
    var m=String(d&&d.path||"").match(/^(licitaciones|proyectos)\/[^/]+(?:\/([^/]+)\/[^/]+)?$/);
    if(!m){if(!/^programas\//.test(d.path))out.push(d);return;}
    var tipo=m[2]||"raiz",rem=remotos[d.path];
    if(tipo==="comentarios"||tipo==="adjuntos"){
      if(rem&&String(rem.authorEmail||"").toLowerCase()!==email)
        out.push(Object.assign({},d,{data:clone(rem)}));
      else if(rem||String(d.data.authorEmail||"").toLowerCase()===email)out.push(d);
      return;
    }
    if(!rem)return; /* no crea etapas, pasos ni raíces */
    var data=clone(rem);
    (CAMPOS_COLABORADOR[tipo]||[]).forEach(function(k){
      if(d.data[k]!==undefined)data[k]=clone(d.data[k]);});
    out.push(Object.assign({},d,{data:data}));
  });
  return out;
}
/* v62: de cada registro que ya existe se manda SOLO lo que cambió contra lo
   último recibido. Mandar el registro completo pisaba lo que otra persona
   guardó en ese mismo instante (o las reglas negaban el lote completo).
   En docsListos se manda cada palomita por separado; las quitadas van en
   op.quitar para borrarlas una por una. */
function soloLoQueCambio(ops,remotos){
  remotos=remotos||{};var out=[];
  (ops||[]).forEach(function(op){
    var rem=op&&remotos[op.path];
    if(!rem||op.type!=="set"||op.merge===false||op.kind==="eliminado"||op.kind==="historial"){out.push(op);return;}
    var data={},quitar=[],n=0;
    Object.keys(op.data).forEach(function(k){
      var a=rem[k],b=op.data[k];if(b===undefined)return;
      if(stableStringify(a===undefined?null:a)===stableStringify(b))return;
      if(k==="docsListos"&&isObj(a)&&isObj(b)){
        var m={};Object.keys(b).forEach(function(x){if(stableStringify(a[x]===undefined?null:a[x])!==stableStringify(b[x]))m[x]=clone(b[x]);});
        Object.keys(a).forEach(function(x){if(!(x in b))quitar.push(x);});
        if(Object.keys(m).length||quitar.length){data[k]=m;n++;}
        return;
      }
      data[k]=clone(b);n++;
    });
    if(n)out.push(Object.assign({},op,{data:data,quitar:quitar,completo:op.data}));
  });
  return out;
}
/* Para reemplazos (actualizar con Excel): campos cambiados + campos que ya
   no van. Los campos cambiados se reemplazan enteros. */
function cambiosDeRegistro(rem,data){
  var campos={},borrar=[];
  Object.keys(data).forEach(function(k){if(data[k]!==undefined&&stableStringify(rem[k]===undefined?null:rem[k])!==stableStringify(data[k]))campos[k]=clone(data[k]);});
  Object.keys(rem).forEach(function(k){if(data[k]===undefined)borrar.push(k);});
  return {data:campos,borrar:borrar};
}
/* v62: llega un cambio de otra persona mientras hay algo mío sin guardar.
   base = lo último que llegó; local = lo que tengo en pantalla; remoto = lo
   que acaba de llegar. Lo que yo cambié (local distinto de base) se queda;
   lo demás toma lo remoto. Antes se reemplazaba todo y mi palomita se perdía. */
function listaConId(a){return Array.isArray(a)&&a.every(function(x){return isObj(x)&&x.id;});}
function fusionarValor(b,l,r,k){
  if(stableStringify(l===undefined?null:l)===stableStringify(b===undefined?null:b))return r;
  if((k==="comments"||k==="docs"||k==="photos")&&listaConId(l||[])&&listaConId(r||[]))
    return fusionarLista(b||[],l||[],r||[],function(bx,lx,rx){return fusionarCampos(bx,lx,rx);});
  if(k==="docsListos"&&isObj(l)){
    var o=clone(isObj(r)?r:{}),bb=isObj(b)?b:{};
    Object.keys(l).forEach(function(x){if(!(x in bb))o[x]=clone(l[x]);});
    Object.keys(bb).forEach(function(x){if(!(x in l))delete o[x];});
    return o;
  }
  return clone(l);
}
function fusionarCampos(b,l,r,omitir){
  var o=clone(r)||{},ks={};
  Object.keys(b||{}).concat(Object.keys(l||{})).forEach(function(k){ks[k]=1;});
  Object.keys(ks).forEach(function(k){
    if(omitir&&omitir.indexOf(k)>=0)return;
    var v=fusionarValor(b&&b[k],l&&l[k],r&&r[k],k);
    if(v===undefined)delete o[k];else o[k]=v;
  });
  return o;
}
function fusionarLista(b,l,r,fn){
  function porId(a){var m={};a.forEach(function(x){m[x.id]=x;});return m;}
  var mb=porId(b),ml=porId(l),mr=porId(r),out=[];
  r.forEach(function(x){
    if(mb[x.id]&&!ml[x.id])return;                 /* yo lo borré */
    out.push(mb[x.id]&&ml[x.id]?fn(mb[x.id],ml[x.id],x):x);
  });
  l.forEach(function(x,i){                          /* yo lo agregué */
    if(mb[x.id]||mr[x.id])return;
    var ant=i>0?l[i-1].id:"",j=-1;
    out.forEach(function(y,n){if(y.id===ant)j=n;});
    out.splice(i===0?0:(j<0?out.length:j+1),0,clone(x));
  });
  return out;
}
/* camposRaiz: los de la raíz que una persona edita. */
function fusionarLocal(base,local,remoto,camposRaiz){
  if(!base||!local)return remoto;
  var o=clone(remoto);
  if(!(base.stages||[]).length||!(local.stages||[]).length){
    /* Todavía no bajaban las etapas: solo existe la ficha. Lo que la persona
       cambió en ella justo al abrir se conserva; un campo que solo se rellenó
       vacío no cuenta como cambio. Etapa actual, fotos y portada: siempre las
       guardadas (sin el detalle no se sabe si están completas). */
    (camposRaiz||[]).forEach(function(k){
      if(["currentStageId","photos","cover","coverUrl","coverAdjunto"].indexOf(k)>=0)return;
      var b=base[k]||"",l=local[k]||"";
      if(JSON.stringify(b)===JSON.stringify(l)||local[k]===undefined)return;
      o[k]=clone(local[k]);});
    return o;
  }
  (camposRaiz||[]).forEach(function(k){o[k]=fusionarValor(base[k],local[k],remoto[k],k);
    if(o[k]===undefined)delete o[k];});
  o.stages=fusionarLista(base.stages||[],local.stages||[],remoto.stages||[],function(bs,ls,rs){
    var st=fusionarCampos(bs,ls,rs,["steps"]);
    st.steps=fusionarLista(bs.steps||[],ls.steps||[],rs.steps||[],function(bp,lp,rp){return fusionarCampos(bp,lp,rp);});
    return st;
  });
  return o;
}
async function writeOpsInBatches(adapter,ops,opts){
  opts=opts||{};var max=Math.min(MAX_BATCH_WRITES,
    Math.max(1,Number(opts.maxBatch)||MAX_BATCH_WRITES));
  if(!adapter||typeof adapter.batchWrite!=="function")
    throw new Error("Falta batchWrite; no se escribió documento por documento.");
  var batches=0,written=0;
  for(var i=0;i<(ops||[]).length;i+=max){
    var chunk=ops.slice(i,i+max);
    await adapter.batchWrite(chunk);batches++;written+=chunk.length;
  }
  return {batches:batches,written:written,individualWrites:0};
}
/* Carga Excel futura: recibe TODOS los documentos ya armados y los
   escribe una sola vez en WriteBatch de <=450. Ojo: el lote reduce
   viajes/atomicidad por chunk, NO el conteo Firestore: cada documento
   del lote cuenta como una escritura. Sin persist por fila. */
async function cargarExcelEnLotes(adapter,docs,opts){
  var ops=(docs||[]).map(function(doc){
    if(!doc||!doc.path||!isObj(doc.data))
      throw new Error("Documento Excel inválido: falta ruta o datos.");
    return {type:"set",path:doc.path,data:clone(doc.data),
      merge:doc.borrar?true:!(opts&&opts.merge===false),borrar:doc.borrar,kind:doc.kind||"excel"};
  });
  var result=await writeOpsInBatches(adapter,ops,opts);
  result.documentos=ops.length;
  result.escriturasFirestore=ops.length;
  return result;
}
function createScopedListenerManager(subscribe){
  var currentKey="",unsubscribers=[];
  function stop(){unsubscribers.forEach(function(u){try{u();}catch(e){}});
    unsubscribers=[];currentKey="";}
  return {
    ensure:function(key,specs){
      if(key===currentKey)return false;
      stop();currentKey=key||"";
      (specs||[]).forEach(function(spec){
        var unsub=subscribe(spec);
        if(typeof unsub==="function")unsubscribers.push(unsub);
      });
      return true;
    },
    stop:stop,
    current:function(){return currentKey;},
    active:function(){return unsubscribers.length;}
  };
}
function planMigration(legacyState,opts){
  opts=opts||{};
  var now=opts.now||new Date().toISOString();
  var actor=opts.actor||"";
  var list=clone((legacyState&&legacyState.licitaciones)||[]);
  var docs=[],ids={licitaciones:{},etapas:{},pasos:{},
    comentarios:{},adjuntos:{}};
  function unique(kind,raw,fallback){
    var base=safeDocId(raw,fallback),id=base,n=2;
    while(ids[kind][id]){id=base+"-"+n;n++;}
    ids[kind][id]=true;return id;
  }
  list.forEach(function(item,li){
    var licId=unique("licitaciones",item.id,"licitacion-"+(li+1));
    var rootData=clone(item);delete rootData.stages;
    rootData.id=licId;rootData.idAnterior=item.id||licId;
    rootData.orden=li;rootData.eliminado=false;
    rootData.resumen=licitacionResumen(item);
    rootData.migracionFase0={origen:"parametros/principales.multiproyectos.licitaciones",
      migradoEn:now,migradoPor:actor};
    docs.push({path:"licitaciones/"+licId,data:rootData,kind:"licitacion"});
    docs.push({path:"preciosLicitaciones/"+licId,data:{
      licitacionId:licId,moneda:"MXN",tasaIva:null,partidas:{},
      creadoEn:now,actualizadoEn:now,actualizadoPor:actor,
      migracionFase0:true},kind:"precios"});
    (item.stages||[]).forEach(function(stage,si){
      var stageId=unique("etapas",stage.id,licId+"-etapa-"+(si+1));
      var stageData=clone(stage);delete stageData.steps;
      stageData.id=stageId;stageData.idAnterior=stage.id||stageId;
      stageData.licitacionId=licId;stageData.orden=si;stageData.eliminado=false;
      docs.push({path:"licitaciones/"+licId+"/etapas/"+stageId,
        data:stageData,kind:"etapa"});
      (stage.steps||[]).forEach(function(step,pi){
        var stepId=unique("pasos",step.id,stageId+"-paso-"+(pi+1));
        var stepData=clone(step);delete stepData.comments;delete stepData.docs;
        stepData.id=stepId;stepData.idAnterior=step.id||stepId;
        stepData.licitacionId=licId;stepData.etapaId=stageId;
        stepData.orden=pi;stepData.eliminado=false;
        docs.push({path:"licitaciones/"+licId+"/pasos/"+stepId,
          data:stepData,kind:"paso"});
        (step.comments||[]).forEach(function(cm,ci){
          var cmId=unique("comentarios",cm.id,stepId+"-comentario-"+(ci+1));
          var cmData=clone(cm);cmData.id=cmId;cmData.idAnterior=cm.id||cmId;
          cmData.licitacionId=licId;cmData.etapaId=stageId;cmData.pasoId=stepId;
          cmData.orden=ci;cmData.eliminado=false;
          docs.push({path:"licitaciones/"+licId+"/comentarios/"+cmId,
            data:cmData,kind:"comentario"});
        });
        (step.docs||[]).forEach(function(doc,di){
          var docId=unique("adjuntos",doc.id,stepId+"-adjunto-"+(di+1));
          var docData=clone(doc);var file=attachmentData(doc);
          docData.id=docId;docData.idAnterior=doc.id||docId;
          docData.licitacionId=licId;docData.etapaId=stageId;docData.pasoId=stepId;
          docData.orden=di;docData.eliminado=false;
          if(file){
            var dataUrl=doc.data||doc.src;
            var contentBytes=byteLength(dataUrl);
            if(contentBytes>MAX_CONTENIDO_FIRESTORE_BYTES)
              throw new Error("Adjunto embebido demasiado grande para Firestore: "+
                (doc.name||doc.title||docId)+" ocupa "+contentBytes+
                " bytes en dataUrl y el límite seguro es "+
                MAX_CONTENIDO_FIRESTORE_BYTES+" bytes (<1 MiB). "+
                "No se migró nada; súbelo a la carpeta de la empresa, "+
                "reemplázalo por liga y vuelve a intentar.");
            var name=safeFileName(doc.name||doc.title||"archivo");
            var storagePath="licitaciones/"+licId+"/adjuntos/"+docId+"/"+name;
            var contenidoRef="licitaciones/"+licId+"/adjuntosContenido/"+docId;
            docData.kind=doc.kind||(file.mime.indexOf("image/")===0?"image":"file");
            docData.name=name;docData.mime=file.mime;
            docData.proveedor="firestore";docData.contenidoRef=contenidoRef;
            docData.contenidoId=docId;
            /* Reservado: al activar Storage se sube a esta misma ruta
               y solo cambia proveedor a "storage". */
            docData.storagePath=storagePath;
            docData.migracionContenido=true;
            docData.origenMigracion="parametros/principales";
            docData.migradoEn=now;docData.migradoPor=actor;
            docData.respaldoId=opts.backupId||"";
            docData.size=Number(doc.size)||Math.floor(file.data.length*3/4);
            delete docData.data;delete docData.src;delete docData.url;
            docs.push({path:contenidoRef,data:{
              id:docId,adjuntoId:docId,licitacionId:licId,etapaId:stageId,
              pasoId:stepId,proveedor:"firestore",dataUrl:dataUrl,
              mime:file.mime,name:name,size:docData.size,
              authorEmail:String(doc.authorEmail||"").toLowerCase(),
              storagePath:storagePath,eliminado:false,
              migracionContenido:true,
              origenMigracion:"parametros/principales",
              respaldoId:opts.backupId||"",
              migradoEn:now,migradoPor:actor},kind:"adjuntoContenido"});
          }else if(doc.contenidoRef||doc.proveedor==="firestore"){
            docData.proveedor="firestore";
            docData.contenidoRef=doc.contenidoRef||
              ("licitaciones/"+licId+"/adjuntosContenido/"+docId);
            docData.contenidoId=doc.contenidoId||docId;
            docData.storagePath=doc.storagePath||
              ("licitaciones/"+licId+"/adjuntos/"+docId+"/"+
               safeFileName(doc.name||doc.title||"archivo"));
            delete docData.data;delete docData.src;delete docData.url;
          }else if(doc.proveedor==="storage"||doc.storagePath){
            docData.proveedor="storage";delete docData.data;delete docData.src;
          }else{
            docData.kind="link";docData.proveedor="liga";
            delete docData.data;delete docData.src;delete docData.contenidoRef;
            delete docData.contenidoId;delete docData.storagePath;
          }
          docs.push({path:"licitaciones/"+licId+"/adjuntos/"+docId,
            data:docData,kind:"adjunto"});
        });
      });
    });
    var histId="migracion-fase0-"+licId;
    docs.push({path:"licitaciones/"+licId+"/historial/"+histId,data:{
      id:histId,licitacionId:licId,tipo:"migracion",
      texto:"Licitación migrada a registros propios (Fase 0).",
      actor:actor,fecha:now,origen:"parametros/principales"},kind:"historial"});
  });
  ((legacyState&&legacyState.activity)||[]).forEach(function(a){
    var item=list.filter(function(x){return x.id===a.projectId;})[0];
    if(!item)return;
    var licId=docs.filter(function(d){return d.kind==="licitacion"&&
      d.data.idAnterior===item.id;})[0].data.id;
    var hid=safeDocId(a.id,"actividad");
    docs.push({path:"licitaciones/"+licId+"/historial/"+hid,data:{
      id:hid,licitacionId:licId,tipo:a.type||"actividad",texto:a.text||"",
      actor:a.by||a.author||"",fecha:a.at||"",origen:"actividad-anterior",
      datos:clone(a)},kind:"historial"});
  });
  docs.push({path:"configuracion/licitaciones",data:defaultConfig(),
    kind:"configuracion"});
  return {docs:docs,counts:countsFromLicitaciones(list),
    licitaciones:list};
}
function reconstruct(records){
  records=records||{};
  function byLic(rows,id){return (rows||[]).filter(function(r){
    return r.licitacionId===id&&!r.eliminado;})
    .sort(function(a,b){return (a.orden||0)-(b.orden||0);});}
  return (records.licitaciones||[]).filter(function(x){return !x.eliminado;})
    .sort(function(a,b){return (a.orden||0)-(b.orden||0);})
    .map(function(root){
      var item=clone(root);delete item.migracionFase0;
      item.id=root.idAnterior||root.id;
      var stages=byLic(records.etapas,root.id);
      item.stages=stages.map(function(stage){
        var st=clone(stage);st.id=stage.idAnterior||stage.id;
        st.steps=byLic(records.pasos,root.id)
          .filter(function(p){return p.etapaId===stage.id;})
          .map(function(step){
            var s=clone(step);s.id=step.idAnterior||step.id;
            s.comments=byLic(records.comentarios,root.id)
              .filter(function(c){return c.pasoId===step.id;})
              .map(function(c){var x=clone(c);x.id=c.idAnterior||c.id;return x;});
            s.docs=byLic(records.adjuntos,root.id)
              .filter(function(d){return d.pasoId===step.id;})
              .map(function(d){var x=clone(d);x.id=d.idAnterior||d.id;return x;});
            return s;
          });
        return st;
      });
      if(root.currentStageId){
        var cur=stages.filter(function(s){return s.id===root.currentStageId;})[0];
        if(cur)item.currentStageId=cur.idAnterior||cur.id;
      }
      return item;
    });
}
async function makeBackup(mainData,opts){
  opts=opts||{};var now=opts.now||new Date().toISOString();
  var payload={tipo:"respaldo-parametros-principales",version:1,
    creadoEn:now,creadoPor:opts.actor||"",documento:"parametros/principales",
    datos:clone(mainData||{})};
  var json=stableStringify(payload);
  var hash=await sha256(json);
  var stamp=now.replace(/[:.]/g,"-");
  var id="respaldo-"+stamp+"-"+hash.slice(0,12);
  var counts=countsFromLicitaciones(
    mainData&&mainData.multiproyectos&&mainData.multiproyectos.licitaciones);
  var manifest={id:id,documento:"parametros/principales",creadoEn:now,
      creadoPor:opts.actor||"",hashSha256:hash,bytes:byteLength(json),
      conteos:counts,desgloseBytes:oldDocumentBreakdown(mainData),
      proveedorRespaldo:"descarga-local",archivoNombre:id+".json",
      storageHabilitado:false};
  if(opts.creadoEnServidor!==undefined)
    manifest.creadoEnServidor=opts.creadoEnServidor;
  if(opts.conteosNuevaFuente!==undefined)
    manifest.conteosNuevaFuente=clone(opts.conteosNuevaFuente);
  return {id:id,json:json,hash:hash,bytes:byteLength(json),counts:counts,
    breakdown:oldDocumentBreakdown(mainData),archivoNombre:id+".json",
    manifest:manifest};
}
/* Adaptador requerido: getDoc, setDoc, listCollection y
   downloadJson(name,json). El JSON se descarga a la computadora;
   en Firestore solo queda manifiesto con hash/conteos. Sin Storage. */
async function createAndStoreBackup(adapter,mainData,opts){
  if(!adapter||typeof adapter.downloadJson!=="function")
    throw new Error("Falta descarga JSON local; no se creó respaldo.");
  var backup=await makeBackup(mainData,opts);
  await adapter.downloadJson(backup.archivoNombre,backup.json);
  await adapter.setDoc("respaldos/"+backup.id,backup.manifest,{merge:false});
  return backup;
}
async function migrate(adapter,legacyState,opts){
  opts=opts||{};
  if(!opts.backup||!opts.backup.id||!opts.backup.hash)
    throw new Error("Primero crea el respaldo completo.");
  var plan=planMigration(legacyState,opts); /* valida tamaños antes de escribir */
  var written=0,skipped=0;
  for(var j=0;j<plan.docs.length;j++){
    var doc=plan.docs[j];
    var existing=await adapter.getDoc(doc.path);
    if(existing&&!opts.force){skipped++;continue;}
    var data=clone(doc.data);
    if(doc.kind==="licitacion"||doc.kind==="configuracion")
      data.respaldoId=opts.backup.id;
    if(doc.kind==="adjuntoContenido"||
        (doc.kind==="adjunto"&&data.proveedor==="firestore")){
      data.migracionContenido=true;
      data.origenMigracion="parametros/principales";
      data.respaldoId=opts.backup.id;
      if(!data.migradoPor)data.migradoPor=opts.actor||"";
      if(!data.migradoEn)data.migradoEn=opts.now||new Date().toISOString();
    }
    await adapter.setDoc(doc.path,data,{merge:false});written++;
  }
  var after=await readCounts(adapter);
  return {plan:plan,before:plan.counts,after:after,
    coinciden:countsEqual(plan.counts,after),written:written,skipped:skipped,
    backup:opts.backup};
}
async function readRecords(adapter){
  var roots=await adapter.listCollection("licitaciones");
  var records={licitaciones:roots.map(function(x){return x.data;}),
    etapas:[],pasos:[],comentarios:[],adjuntos:[],adjuntosContenido:[],
    historial:[]};
  for(var i=0;i<roots.length;i++){
    var id=roots[i].id;
    var kinds=["etapas","pasos","comentarios","adjuntos","adjuntosContenido","historial"];
    for(var k=0;k<kinds.length;k++){
      var rows=await adapter.listCollection("licitaciones/"+id+"/"+kinds[k]);
      records[kinds[k]]=records[kinds[k]].concat(rows.map(function(x){return x.data;}));
    }
  }
  return records;
}
async function readCounts(adapter){
  var records=await readRecords(adapter);
  var counts=countsFromLicitaciones(reconstruct(records));
  /* Cuenta registros de contenido reales, no solo metadata: si falta
     uno o sobra huérfano, no cuadra y activación queda bloqueada. */
  counts.adjuntosContenido=(records.adjuntosContenido||[])
    .filter(function(x){return x&&!x.eliminado;}).length;
  return counts;
}
async function activateNewSource(adapter,result,opts){
  opts=opts||{};
  if(!result||!result.coinciden)
    throw new Error("Los conteos no coinciden; no se activa la lectura nueva.");
  if(!result.backup||!result.backup.id)
    throw new Error("Falta respaldo; no se activa la lectura nueva.");
  var now=opts.now||new Date().toISOString();
  var existing=await adapter.getDoc("configuracion/licitaciones")||{};
  var config=Object.assign(defaultConfig(),existing);
  config.fuenteDatos="nueva";config.activadoEn=now;
  config.activadoPor=opts.actor||"";config.respaldoId=result.backup.id;
  config.conteos=result.after;config.modoArchivos="liga";
  config.storageHabilitado=false;
  if(typeof config.ivaPorDefecto!=="number")config.ivaPorDefecto=0.08;
  /* Indefinido: solo Administrador lo libera manualmente cambiando
     viejoLicitacionesBloqueado=false tras archivar/borrar lo viejo. */
  config.viejoLicitacionesBloqueado=true;
  config.viejoLicitacionesBloqueadoDesde=now;
  config.requiereAutorizacionManualParaLiberar=true;
  delete config.viejoSoloLecturaLicitacionesHasta;
  await adapter.setDoc("configuracion/licitaciones",config,{merge:false});
  return config;
}
return {clone:clone,canonical:canonical,stableStringify:stableStringify,
  byteLength:byteLength,sha256:sha256,safeDocId:safeDocId,
  countsFromLicitaciones:countsFromLicitaciones,countsEqual:countsEqual,
  oldDocumentBreakdown:oldDocumentBreakdown,defaultConfig:defaultConfig,
  limitarColaborador:limitarColaborador,fusionarLocal:fusionarLocal,soloLoQueCambio:soloLoQueCambio,cambiosDeRegistro:cambiosDeRegistro,planMigration:planMigration,reconstruct:reconstruct,makeBackup:makeBackup,
  createAndStoreBackup:createAndStoreBackup,migrate:migrate,
  readRecords:readRecords,readCounts:readCounts,
  activateNewSource:activateNewSource,HOLIDAYS:HOLIDAYS,
  MAX_CONTENIDO_FIRESTORE_BYTES:MAX_CONTENIDO_FIRESTORE_BYTES,
  TEXT_SAVE_DELAY_MS:TEXT_SAVE_DELAY_MS,MAX_BATCH_WRITES:MAX_BATCH_WRITES,
  licitacionResumen:licitacionResumen,createDebouncedSaver:createDebouncedSaver,
  docHash:docHash,diffDocs:diffDocs,writeOpsInBatches:writeOpsInBatches,
  cargarExcelEnLotes:cargarExcelEnLotes,
  createScopedListenerManager:createScopedListenerManager};
});
