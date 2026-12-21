/* Fase 0B Portal en plan gratuito: Proyectos, Programas y Actividad
   salen del documento compartido parametros/principales a registros
   propios de Firestore. Sin Storage/Blaze.

   Colecciones nuevas:
     proyectos/{id}                         raíz con resumen (sin fotos)
     proyectos/{id}/etapas/{id}
     proyectos/{id}/pasos/{id}
     proyectos/{id}/comentarios/{id}
     proyectos/{id}/adjuntos/{id}           SOLO metadata
     proyectos/{id}/adjuntosContenido/{id}  dataUrl aparte (<=900 KiB)
     proyectos/{id}/historial/{id}
     programas/{id}
     actividad/{id}                         sin tope, orden preservado
     configuracion/portal
     alertasUso/{id}                        reservada para el freno de uso;
                                            NO se migra nada a ella.

   Fotos de portada, fotos/archivos de referencia y documentos de paso
   se vuelven adjuntos con uso "portada" | "referencia" | "paso".
   Proveedor por adjunto: "liga" (url externa), "firestore" (contenido
   en adjuntosContenido) o "storage" (futuro). storagePath queda
   reservado en los adjuntos de archivo para activar Storage después
   sin rehacer IDs: solo cambia proveedor a "storage".

   Licitaciones ya viven en su propia estructura (Fase 0). v50:
   usuariosRoles se migra a su documento propio
   configuracion/usuariosRoles (solo Administrador escribe, nadie
   cambia su propio rol); el campo viejo queda congelado.
   v51: actividad append-only (corrección = evento nuevo);
   adjuntosContenido nuevo solo migración admin antes de activar
   (marca + respaldo); vaciado controlado posterior del documento
   anterior a forma mínima exacta, con respaldo <=24 h. */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.PortalFase0b=api;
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
function embeddedData(doc){
  if(!doc||typeof doc!=="object")return null;
  var src=doc.data||doc.src||"";
  var p=dataUrlParts(src);
  return p&&p.base64&&p.data.length>=4?{parts:p,dataUrl:src}:null;
}
var MAX_CONTENIDO_FIRESTORE_BYTES=900*1024;
var MAX_BATCH_WRITES=450;

/* ---------- forma del documento principal ---------- */
function multiOf(mainData){
  if(!isObj(mainData))return {};
  if(isObj(mainData.multiproyectos))return mainData.multiproyectos;
  return mainData;
}
function projectsOf(mainData){
  var m=multiOf(mainData);
  return Array.isArray(m.projects)?m.projects:[];
}
function programsOf(mainData){
  var m=multiOf(mainData);
  if(Array.isArray(m.programasCatalogo))return m.programasCatalogo;
  if(Array.isArray(m.programas))return m.programas;
  return [];
}
function activityOf(mainData){
  var m=multiOf(mainData);
  if(Array.isArray(m.activity))return m.activity;
  if(Array.isArray(m.actividad))return m.actividad;
  return [];
}
function licitacionesOf(mainData){
  var m=multiOf(mainData);
  return Array.isArray(m.licitaciones)?m.licitaciones:null;
}
function usuariosOf(mainData){
  if(!isObj(mainData))return null;
  if(isObj(mainData.usuariosRoles))return mainData.usuariosRoles;
  if(Array.isArray(mainData.usuariosRoles))return mainData.usuariosRoles;
  var m=multiOf(mainData);
  if(isObj(m.usuariosRoles)||Array.isArray(m.usuariosRoles))return m.usuariosRoles;
  return null;
}
function countUsuarios(mainData){
  var u=usuariosOf(mainData);
  if(!u)return 0;
  return Array.isArray(u)?u.length:Object.keys(u).length;
}
var SEED_ADMIN_EMAIL="cervantes.gaeel@gmail.com";
var USUARIOS_ROLES_PATH="configuracion/usuariosRoles";
/* Documento propio de roles: mapa normalizado con la cuenta
   principal siempre Administrador. */
function usuariosRolesDocData(mainData,opts){
  opts=opts||{};
  var raw=usuariosOf(mainData),map={};
  var validRole={admin:1,supervisor:1,colaborador:1};
  function put(email,e){
    email=String(email||"").trim().toLowerCase();
    var role=typeof e==="string"?e:(e&&e.role);
    if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)||!validRole[role])return;
    map[email]={role:role,
      name:e&&typeof e.name==="string"?e.name.trim().slice(0,80):""};
  }
  if(Array.isArray(raw))raw.forEach(function(e){if(e)put(e.email,e);});
  else if(isObj(raw))Object.keys(raw).forEach(function(email){
    put(email,raw[email]);});
  var emails=Object.keys(map);
  if(emails.length>50){
    var keep={};emails.sort(function(a,b){
      var rank=function(e){return e===SEED_ADMIN_EMAIL?0:
        (map[e].role==="admin"?1:2);};
      return rank(a)-rank(b)||(a<b?-1:1);})
      .slice(0,50).forEach(function(e){keep[e]=map[e];});
    map=keep;
  }
  if(!map[SEED_ADMIN_EMAIL]||map[SEED_ADMIN_EMAIL].role!=="admin")
    map[SEED_ADMIN_EMAIL]={role:"admin",
      name:(map[SEED_ADMIN_EMAIL]&&map[SEED_ADMIN_EMAIL].name)||""};
  return {version:1,usuariosRoles:map,
    migradoEn:opts.now||new Date().toISOString(),
    migradoPor:opts.actor||"",
    origen:"parametros/principales.usuariosRoles"};
}

/* Clasifica un adjunto/foto/documento tal como viene en el documento
   viejo (o ya reconstruido): archivo con contenido Firestore, archivo
   en Storage futuro, o liga externa. */
function classifyAttachment(doc){
  if(!doc||typeof doc!=="object")return "liga";
  if(embeddedData(doc))return "firestore";
  if(doc.proveedor==="firestore"||doc.contenidoRef)return "firestore";
  if(doc.proveedor==="storage"||(doc.storagePath&&doc.kind!=="link"))return "storage";
  if(doc.proveedor==="liga"||doc.kind==="link"||doc.url)return "liga";
  return "archivo";
}
function countAttachment(c,doc){
  c.adjuntos++;
  var clase=classifyAttachment(doc);
  if(clase==="liga")c.adjuntosLiga++;
  else{
    c.adjuntosArchivo++;
    if(clase==="firestore")c.adjuntosContenido++;
  }
}
function coverAttachment(project){
  if(!project)return null;
  if(isObj(project.coverAdjunto))return project.coverAdjunto;
  if(typeof project.cover==="string"&&project.cover){
    var p=dataUrlParts(project.cover);
    if(p&&p.base64)return {src:project.cover,kind:"image"};
    return {kind:"link",proveedor:"liga",url:project.cover};
  }
  if(typeof project.coverUrl==="string"&&project.coverUrl)
    return {kind:"link",proveedor:"liga",url:project.coverUrl};
  return null;
}
function countsFromMain(mainData){
  var c={proyectos:0,etapas:0,pasos:0,palomitas:0,comentarios:0,
    adjuntos:0,adjuntosArchivo:0,adjuntosLiga:0,adjuntosContenido:0,
    programas:0,actividad:0,usuarios:0,licitaciones:0};
  projectsOf(mainData).forEach(function(project){
    if(!project)return;c.proyectos++;
    var cover=coverAttachment(project);
    if(cover)countAttachment(c,cover);
    (project.photos||[]).forEach(function(ph){countAttachment(c,ph);});
    (project.stages||[]).forEach(function(stage){
      c.etapas++;
      (stage.steps||[]).forEach(function(step){
        c.pasos++;if(step.done)c.palomitas++;
        c.comentarios+=(step.comments||[]).length;
        (step.docs||[]).forEach(function(doc){countAttachment(c,doc);});
      });
    });
  });
  c.programas=programsOf(mainData).filter(Boolean).length;
  c.actividad=activityOf(mainData).filter(Boolean).length;
  c.usuarios=Object.keys(usuariosRolesDocData(mainData).usuariosRoles).length;
  var lic=licitacionesOf(mainData);
  c.licitaciones=lic?lic.filter(Boolean).length:0;
  return c;
}
var COUNT_KEYS=["proyectos","etapas","pasos","palomitas","comentarios",
  "adjuntos","adjuntosArchivo","adjuntosLiga","adjuntosContenido",
  "programas","actividad","usuarios","licitaciones"];
function countsEqual(a,b){
  return COUNT_KEYS.every(function(k){
    return Number(a&&a[k]||0)===Number(b&&b[k]||0);});
}
function defaultConfig(){
  return {
    version:1,fuenteDatos:"anterior",
    proveedorArchivosPorDefecto:"liga",modoArchivos:"liga",
    storageHabilitado:false,viejoPortalBloqueado:false,
    limitesArchivos:{contenidoFirestoreBytes:MAX_CONTENIDO_FIRESTORE_BYTES,
      pdfBytesFuturoStorage:25*1024*1024,excelBytesFuturoStorage:2*1024*1024,
      imagenBytesFuturoStorage:10*1024*1024},
    frenoUso:{ventanaSegundos:60,escriturasPorMinuto:120,
      lecturasPorMinuto:600,coleccionAlertas:"alertasUso"}
  };
}
function proyectoResumen(project){
  var r={etapas:0,pasos:0,completados:0,palomitas:0,comentarios:0,
    adjuntos:0,adjuntosArchivo:0,adjuntosLiga:0,fotosReferencia:0,
    etapaActual:"",porcentaje:0,fechasPendientes:[]};
  var c={adjuntos:0,adjuntosArchivo:0,adjuntosLiga:0,adjuntosContenido:0};
  var cover=coverAttachment(project);
  if(cover)countAttachment(c,cover);
  r.fotosReferencia=(project&&project.photos||[]).length;
  (project&&project.photos||[]).forEach(function(ph){countAttachment(c,ph);});
  (project&&project.stages||[]).forEach(function(stage){
    r.etapas++;
    var total=(stage.steps||[]).length;
    var done=(stage.steps||[]).filter(function(x){return x.done;}).length;
    r.pasos+=total;r.completados+=done;r.palomitas+=done;
    if(!r.etapaActual&&(!total||done<total))r.etapaActual=stage.name||"";
    (stage.steps||[]).forEach(function(step){
      if(!step.done&&step.dueDate)r.fechasPendientes.push(step.dueDate);
      r.comentarios+=(step.comments||[]).length;
      (step.docs||[]).forEach(function(doc){countAttachment(c,doc);});
    });
  });
  r.adjuntos=c.adjuntos;r.adjuntosArchivo=c.adjuntosArchivo;
  r.adjuntosLiga=c.adjuntosLiga;
  r.porcentaje=r.pasos?Math.round(r.completados*100/r.pasos):0;
  if(!r.etapaActual)
    r.etapaActual=r.pasos?"Todas las etapas completadas":"Sin pasos todavía";
  return r;
}

/* ---------- hash / diff / lotes ---------- */
function hashString(text){
  var h1=0x811c9dc5,h2=0x01000193;
  for(var i=0;i<text.length;i++){var ch=text.charCodeAt(i);
    h1=Math.imul(h1^ch,0x01000193)>>>0;
    h2=Math.imul(h2+ch+i,0x85ebca6b)>>>0;}
  return h1.toString(16).padStart(8,"0")+h2.toString(16).padStart(8,"0");
}
function normalizedForHash(data){
  var copy=clone(data||{});
  delete copy.migracionFase0b;delete copy.respaldoId;
  delete copy.migracionContenido;delete copy.origenMigracion;
  delete copy.migradoEn;delete copy.migradoPor;
  return copy;
}
function docHash(data){return hashString(stableStringify(normalizedForHash(data)));}
function diffDocs(prevHashes,docs,knownPaths,opts){
  if(knownPaths&&!Array.isArray(knownPaths)){opts=knownPaths;knownPaths=null;}
  opts=opts||{};prevHashes=prevHashes||{};
  var present={},ops=[],nextHashes={};
  (docs||[]).forEach(function(doc){
    if(!doc||!doc.path)return;
    present[doc.path]=true;
    var hash=docHash(doc.data);nextHashes[doc.path]=hash;
    /* v51 actividad append-only: un evento ya conocido nunca se
       reescribe (ni para corregirlo: eso es un evento nuevo). */
    if(/^actividad\//.test(doc.path)&&prevHashes[doc.path])return;
    if(prevHashes[doc.path]!==hash)
      ops.push({type:"set",path:doc.path,data:clone(doc.data),
        merge:opts.merge!==false,kind:doc.kind||""});
  });
  (knownPaths||Object.keys(prevHashes)).forEach(function(path){
    if(present[path])return;
    if(/^actividad\//.test(path))return; /* append-only: no borrar */
    if(/\/adjuntosContenido\//.test(path))
      ops.push({type:"delete",path:path,kind:"adjuntoContenido"});
    else ops.push({type:"set",path:path,merge:true,kind:"eliminado",
      data:{eliminado:true,actualizadoEn:opts.now||new Date().toISOString()}});
  });
  return {ops:ops,present:present,nextHashes:nextHashes};
}
async function writeOpsInBatches(adapter,ops,opts){
  opts=opts||{};
  var max=Math.min(MAX_BATCH_WRITES,
    Math.max(1,Number(opts.maxBatch)||MAX_BATCH_WRITES));
  if(!adapter||typeof adapter.batchWrite!=="function")
    throw new Error("Falta batchWrite; no se escribió documento por documento.");
  ops=ops||[];
  ops.forEach(function(op){
    if(!op||!op.path||(op.type!=="delete"&&!isObj(op.data)))
      throw new Error("Operación inválida: falta ruta o datos.");
  });
  var guard=opts.guard||opts.usageGuard||null;
  if(guard&&ops.length){
    var decision=guard.record({writes:ops.length,reads:Number(opts.reads)||0,
      bypass:!!(opts.bypass||opts.bypassAutorizado),
      authorized:!!(opts.authorized||opts.autorizado||opts.bypassAutorizado),
      operationId:opts.operationId||opts.operacionId,now:opts.now});
    if(decision&&decision.allowed===false)
      throw new Error("Freno de uso activo: no se escribió el lote ("+
        (decision.reason||decision.motivo||"límite de uso")+").");
  }
  var batches=0,written=0,sizes=[];
  for(var i=0;i<ops.length;i+=max){
    var chunk=ops.slice(i,i+max);
    await adapter.batchWrite(chunk);
    batches++;written+=chunk.length;sizes.push(chunk.length);
  }
  return {batches:batches,written:written,individualWrites:0,sizes:sizes};
}

/* ---------- plan de migración ---------- */
function validLinkUrl(url){
  if(typeof url!=="string")return false;
  try{var u=new URL(url);
    return (u.protocol==="http:"||u.protocol==="https:")&&!u.username&&!u.password;
  }catch(e){return /^https?:\/\/[^\s]+$/.test(url);}
}
function planMigration(mainData,opts){
  opts=opts||{};
  var now=opts.now||new Date().toISOString();
  var actor=opts.actor||"";
  var projects=clone(projectsOf(mainData));
  var programs=clone(programsOf(mainData));
  var activity=clone(activityOf(mainData));
  var docs=[];
  var projectIdByAnterior={};

  function uniqueFactory(){
    var seen={};
    return function(raw,fallback){
      var base=safeDocId(raw,fallback),id=base,n=2;
      while(seen[id]){id=base+"-"+n;n++;}
      seen[id]=true;return id;
    };
  }
  var uniqueProject=uniqueFactory();
  var uniqueProgram=uniqueFactory();
  var uniqueActivity=uniqueFactory();

  /* Arma metadata + contenido de un adjunto. Lanza ANTES de que
     migrate escriba nada si el dataUrl pasa de 900 KiB. */
  function attachmentDocs(ctx,raw,uso,orden){
    var doc=isObj(raw)?clone(raw):{};
    var adjId=ctx.uniqueAdjunto(doc.id,ctx.fallbackId);
    var file=embeddedData(doc);
    var clase=classifyAttachment(doc);
    var name=safeFileName(doc.name||doc.title||doc.caption||
      (uso==="portada"?"portada.jpg":"archivo"));
    var meta=clone(doc);
    delete meta.data;delete meta.src;
    meta.id=adjId;meta.idAnterior=doc.id||adjId;
    meta.proyectoId=ctx.proyectoId;
    if(ctx.etapaId)meta.etapaId=ctx.etapaId;
    if(ctx.pasoId)meta.pasoId=ctx.pasoId;
    meta.uso=uso;meta.orden=orden;meta.eliminado=false;
    meta.authorEmail=String(doc.authorEmail||doc.addedByEmail||"").toLowerCase();
    var storagePath="proyectos/"+ctx.proyectoId+"/adjuntos/"+adjId+"/"+name;
    if(file){
      var contentBytes=byteLength(file.dataUrl);
      if(contentBytes>MAX_CONTENIDO_FIRESTORE_BYTES)
        throw new Error("Adjunto embebido demasiado grande para Firestore: "+
          name+" ("+uso+") ocupa "+contentBytes+" bytes en dataUrl y el "+
          "límite seguro es "+MAX_CONTENIDO_FIRESTORE_BYTES+" bytes "+
          "(900 KiB, <1 MiB). No se migró nada; súbelo a la carpeta de "+
          "la empresa, reemplázalo por liga y vuelve a intentar.");
      var contenidoRef="proyectos/"+ctx.proyectoId+
        "/adjuntosContenido/"+adjId;
      meta.kind=doc.kind||(file.parts.mime.indexOf("image/")===0?"image":"file");
      meta.name=name;meta.mime=file.parts.mime;
      meta.proveedor="firestore";meta.contenidoRef=contenidoRef;
      meta.contenidoId=adjId;meta.storagePath=storagePath;
      /* v51 marca de migración: las reglas solo crean contenido
         nuevo con esta marca + respaldo, admin y antes de activar. */
      meta.migracionContenido=true;
      meta.origenMigracion="parametros/principales";
      meta.migradoEn=now;meta.migradoPor=actor;
      meta.respaldoId=opts.backupId||"";
      meta.size=Number(doc.size)||Math.floor(file.parts.data.length*3/4);
      delete meta.url;
      docs.push({path:contenidoRef,kind:"adjuntoContenido",data:{
        id:adjId,adjuntoId:adjId,proyectoId:ctx.proyectoId,
        etapaId:ctx.etapaId||"",pasoId:ctx.pasoId||"",uso:uso,
        proveedor:"firestore",dataUrl:file.dataUrl,mime:file.parts.mime,
        name:name,size:meta.size,
        authorEmail:String(doc.authorEmail||doc.addedByEmail||"").toLowerCase(),
        storagePath:storagePath,eliminado:false,
        migracionContenido:true,
        origenMigracion:"parametros/principales",
        respaldoId:opts.backupId||"",
        migradoEn:now,migradoPor:actor}});
    }else if(clase==="firestore"){
      meta.proveedor="firestore";
      meta.contenidoRef=doc.contenidoRef||
        ("proyectos/"+ctx.proyectoId+"/adjuntosContenido/"+adjId);
      meta.contenidoId=doc.contenidoId||adjId;
      meta.storagePath=doc.storagePath||storagePath;
      meta.name=name;delete meta.url;
    }else if(clase==="storage"){
      meta.proveedor="storage";
      meta.storagePath=doc.storagePath||storagePath;
      meta.name=name;
      delete meta.contenidoRef;delete meta.contenidoId;
    }else{
      var url=doc.url||"";
      if(url&&!validLinkUrl(url))
        throw new Error("Liga inválida en adjunto "+name+
          ": solo se aceptan enlaces http/https sin credenciales. "+
          "No se migró nada.");
      meta.kind="link";meta.proveedor="liga";meta.url=url;
      delete meta.contenidoRef;delete meta.contenidoId;delete meta.storagePath;
    }
    docs.push({path:"proyectos/"+ctx.proyectoId+"/adjuntos/"+adjId,
      data:meta,kind:"adjunto"});
    return meta;
  }

  projects.forEach(function(project,pi){
    if(!isObj(project))return;
    var proyectoId=uniqueProject(project.id,"proyecto-"+(pi+1));
    projectIdByAnterior[project.id||proyectoId]=proyectoId;
    var uniqueEtapa=uniqueFactory(),uniquePaso=uniqueFactory(),
        uniqueComentario=uniqueFactory(),uniqueAdjunto=uniqueFactory(),
        uniqueHistorial=uniqueFactory();
    var coverMeta=null;
    var cover=coverAttachment(project);
    if(cover){
      coverMeta=attachmentDocs(
        {proyectoId:proyectoId,uniqueAdjunto:uniqueAdjunto,
         fallbackId:proyectoId+"-portada"},cover,"portada",-1);
    }
    (project.photos||[]).forEach(function(ph,fi){
      attachmentDocs({proyectoId:proyectoId,uniqueAdjunto:uniqueAdjunto,
        fallbackId:proyectoId+"-referencia-"+(fi+1)},ph,"referencia",fi);
    });
    (project.stages||[]).forEach(function(stage,si){
      var etapaId=uniqueEtapa(stage.id,proyectoId+"-etapa-"+(si+1));
      var stageData=clone(stage);delete stageData.steps;
      stageData.id=etapaId;stageData.idAnterior=stage.id||etapaId;
      stageData.proyectoId=proyectoId;stageData.orden=si;
      stageData.eliminado=false;
      docs.push({path:"proyectos/"+proyectoId+"/etapas/"+etapaId,
        data:stageData,kind:"etapa"});
      (stage.steps||[]).forEach(function(step,qi){
        var pasoId=uniquePaso(step.id,etapaId+"-paso-"+(qi+1));
        var stepData=clone(step);
        delete stepData.comments;delete stepData.docs;
        stepData.id=pasoId;stepData.idAnterior=step.id||pasoId;
        stepData.proyectoId=proyectoId;stepData.etapaId=etapaId;
        stepData.orden=qi;stepData.eliminado=false;
        docs.push({path:"proyectos/"+proyectoId+"/pasos/"+pasoId,
          data:stepData,kind:"paso"});
        (step.comments||[]).forEach(function(cm,ci){
          var cmId=uniqueComentario(cm.id,pasoId+"-comentario-"+(ci+1));
          var cmData=clone(cm);
          cmData.id=cmId;cmData.idAnterior=cm.id||cmId;
          cmData.proyectoId=proyectoId;cmData.etapaId=etapaId;
          cmData.pasoId=pasoId;cmData.orden=ci;cmData.eliminado=false;
          docs.push({path:"proyectos/"+proyectoId+"/comentarios/"+cmId,
            data:cmData,kind:"comentario"});
        });
        (step.docs||[]).forEach(function(doc,di){
          attachmentDocs({proyectoId:proyectoId,etapaId:etapaId,
            pasoId:pasoId,uniqueAdjunto:uniqueAdjunto,
            fallbackId:pasoId+"-adjunto-"+(di+1)},doc,"paso",di);
        });
      });
    });
    var rootData=clone(project);
    delete rootData.stages;delete rootData.photos;delete rootData.cover;
    delete rootData.coverAdjunto;delete rootData.coverUrl;
    rootData.id=proyectoId;rootData.idAnterior=project.id||proyectoId;
    rootData.orden=pi;rootData.eliminado=false;
    rootData.resumen=proyectoResumen(project);
    if(coverMeta){
      rootData.coverAdjuntoId=coverMeta.id;
      rootData.coverProveedor=coverMeta.proveedor;
      if(coverMeta.contenidoRef)rootData.coverContenidoRef=coverMeta.contenidoRef;
      if(coverMeta.storagePath)rootData.coverStoragePath=coverMeta.storagePath;
      if(coverMeta.url)rootData.coverUrl=coverMeta.url;
    }
    rootData.migracionFase0b={origen:"parametros/principales.multiproyectos.projects",
      migradoEn:now,migradoPor:actor};
    docs.push({path:"proyectos/"+proyectoId,data:rootData,kind:"proyecto"});
    var histId=uniqueHistorial("migracion-fase0b-"+proyectoId);
    docs.push({path:"proyectos/"+proyectoId+"/historial/"+histId,
      kind:"historial",data:{id:histId,proyectoId:proyectoId,
        tipo:"migracion",
        texto:"Proyecto migrado a registros propios (Fase 0B).",
        actor:actor,fecha:now,origen:"parametros/principales"}});
    project._uniqueHistorial=uniqueHistorial;
    project._proyectoId=proyectoId;
  });

  var rolesMap=usuariosRolesDocData(mainData).usuariosRoles;
  programs.forEach(function(program,gi){
    if(!isObj(program))return;
    var programaId=uniqueProgram(program.id,"programa-"+(gi+1));
    var data=clone(program);
    data.id=programaId;data.idAnterior=program.id||programaId;
    data.orden=gi;data.eliminado=false;
    /* audienceEmails: correos que pueden verlo (admin siempre).
       Permite consulta array-contains demostrable en reglas, cosa
       que role() leído de otro documento no puede demostrar. */
    var visibles=Array.isArray(data.roles)?data.roles:[];
    data.audienceEmails=Object.keys(rolesMap).filter(function(email){
      return rolesMap[email].role==="admin"||
        visibles.indexOf(rolesMap[email].role)>=0;}).sort();
    docs.push({path:"programas/"+programaId,data:data,kind:"programa"});
  });

  /* Actividad completa, sin tope de 200, en el orden que trae. */
  activity.forEach(function(a,ai){
    if(!isObj(a))return;
    var actividadId=uniqueActivity(a.id,"actividad-"+(ai+1));
    var data=clone(a);
    data.id=actividadId;data.idAnterior=a.id||actividadId;
    data.orden=ai;data.eliminado=false;
    /* Autor verificable para reglas (esPropio) sin suplantar: el
       correo que ya trae el evento; si no trae, queda vacío y solo
       Supervisor/Admin puede crear ese evento histórico. */
    var autor=String(a.authorEmail||a.email||a.actorEmail||"")
      .trim().toLowerCase();
    if(autor){data.authorEmail=autor;data.email=autor;}
    else{delete data.authorEmail;delete data.email;}
    if(a.projectId&&projectIdByAnterior[a.projectId]){
      data.proyectoId=projectIdByAnterior[a.projectId];
      data.proyectoIdAnterior=a.projectId;
      data.projectId=projectIdByAnterior[a.projectId];
    }
    docs.push({path:"actividad/"+actividadId,data:data,kind:"actividad"});
    var project=projects.filter(function(p){
      return p&&p._proyectoId===data.proyectoId;})[0];
    if(project){
      var hid=project._uniqueHistorial(a.id,"actividad-"+(ai+1));
      docs.push({path:"proyectos/"+data.proyectoId+"/historial/"+hid,
        kind:"historial",data:{id:hid,proyectoId:data.proyectoId,
          tipo:a.type||"actividad",texto:a.text||"",
          actor:a.actor||a.by||a.author||"",fecha:a.at||"",
          origen:"actividad-anterior",actividadId:actividadId,
          datos:clone(a)}});
    }
  });
  projects.forEach(function(p){delete p._uniqueHistorial;delete p._proyectoId;});

  docs.push({path:USUARIOS_ROLES_PATH,
    data:usuariosRolesDocData(mainData,{now:now,actor:actor}),
    kind:"usuariosRoles"});
  var config=defaultConfig();
  config.migracionFase0b={migradoEn:now,migradoPor:actor};
  config.usuariosRolesDoc=USUARIOS_ROLES_PATH;
  docs.push({path:"configuracion/portal",data:config,kind:"configuracion"});

  return {docs:docs,counts:countsFromMain(mainData),
    proyectos:projects,programas:programs,actividad:activity,
    configuracion:config,
    colecciones:["proyectos","programas","actividad","configuracion",
      "alertasUso"],
    alertasUso:[], /* reservada: no se migra nada a alertasUso */
    noMigradas:["alertasUso","licitaciones"]};
}

/* ---------- reconstrucción ---------- */
function byOrden(rows){
  return (rows||[]).filter(function(r){return r&&!r.eliminado;})
    .sort(function(a,b){return (a.orden||0)-(b.orden||0);});
}
function reconstruct(records){
  records=records||{};
  var contenidos={};
  (records.adjuntosContenido||[]).forEach(function(c){
    if(c&&!c.eliminado)contenidos[c.id]=c;});
  function restoreAttachment(meta){
    var x=clone(meta);
    var contenido=contenidos[meta.contenidoId||meta.id];
    x.id=meta.idAnterior||meta.id;
    if(contenido&&contenido.dataUrl){
      if(x.kind==="image"||x.uso==="portada"||x.uso==="referencia")
        x.src=contenido.dataUrl;
      if(x.kind!=="image")x.data=contenido.dataUrl;
      if(x.uso==="referencia"&&x.kind==="file"){delete x.src;x.data=contenido.dataUrl;}
    }
    return x;
  }
  function forProject(rows,proyectoId){
    return byOrden((rows||[]).filter(function(r){
      return r.proyectoId===proyectoId;}));
  }
  var projects=byOrden(records.proyectos).map(function(root){
    var project=clone(root);
    delete project.migracionFase0b;delete project.respaldoId;
    delete project.resumen;delete project.orden;delete project.eliminado;
    project.id=root.idAnterior||root.id;
    var adjuntos=forProject(records.adjuntos,root.id);
    var coverMeta=adjuntos.filter(function(a){return a.uso==="portada";})[0];
    delete project.coverAdjuntoId;delete project.coverProveedor;
    delete project.coverContenidoRef;delete project.coverStoragePath;
    var coverUrl=project.coverUrl;delete project.coverUrl;
    if(coverMeta){
      var cover=restoreAttachment(coverMeta);
      project.coverAdjunto=cover;
      project.cover=cover.src||cover.data||cover.url||coverUrl||"";
    }else project.cover=coverUrl||"";
    project.photos=adjuntos.filter(function(a){return a.uso==="referencia";})
      .map(restoreAttachment);
    var pasos=forProject(records.pasos,root.id);
    var comentarios=forProject(records.comentarios,root.id);
    project.stages=forProject(records.etapas,root.id).map(function(stage){
      var st=clone(stage);
      delete st.proyectoId;delete st.orden;delete st.eliminado;
      st.id=stage.idAnterior||stage.id;delete st.idAnterior;
      st.steps=pasos.filter(function(p){return p.etapaId===stage.id;})
        .map(function(step){
          var s=clone(step);
          delete s.proyectoId;delete s.etapaId;delete s.orden;
          delete s.eliminado;
          s.id=step.idAnterior||step.id;delete s.idAnterior;
          s.comments=comentarios.filter(function(c){return c.pasoId===step.id;})
            .map(function(c){
              var x=clone(c);
              delete x.proyectoId;delete x.etapaId;delete x.pasoId;
              delete x.orden;delete x.eliminado;
              x.id=c.idAnterior||c.id;delete x.idAnterior;return x;});
          s.docs=adjuntos.filter(function(d){
            return d.uso==="paso"&&d.pasoId===step.id;}).map(restoreAttachment);
          return s;
        });
      return st;
    });
    delete project.idAnterior;
    return project;
  });
  var programas=byOrden(records.programas).map(function(p){
    var x=clone(p);delete x.orden;delete x.eliminado;delete x.audienceEmails;
    x.id=p.idAnterior||p.id;delete x.idAnterior;return x;});
  var actividad=byOrden(records.actividad).map(function(a){
    var x=clone(a);delete x.orden;delete x.eliminado;
    x.id=a.idAnterior||a.id;delete x.idAnterior;
    if(a.proyectoIdAnterior)x.projectId=a.proyectoIdAnterior;
    delete x.proyectoId;delete x.proyectoIdAnterior;return x;});
  var multi={projects:projects,programasCatalogo:programas,
    activity:actividad,
    licitaciones:clone(records.licitaciones||[])};
  return {multiproyectos:multi,projects:projects,
    programasCatalogo:programas,programas:programas,
    activity:actividad,actividad:actividad,
    usuariosRoles:clone(records.usuariosRoles||{}),
    configuracionPortal:clone(records.configuracion||null)};
}

/* ---------- respaldo ---------- */
async function makeBackup(mainData,opts){
  opts=opts||{};
  var now=opts.now||new Date().toISOString();
  var payload={tipo:"respaldo-portal-fase0b",version:1,creadoEn:now,
    creadoPor:opts.actor||"",documento:"parametros/principales",
    datos:clone(mainData||{})};
  if(opts.estructuraNueva===true){
    try{
      var plan=planMigration(mainData,opts);
      payload.estructuraNueva={docs:plan.docs,conteos:plan.counts,
        colecciones:plan.colecciones};
    }catch(e){
      payload.estructuraNueva={error:String(e&&e.message||e)};
    }
  }else if(opts.estructuraNueva!==undefined&&opts.estructuraNueva!==false){
    payload.estructuraNueva=clone(opts.estructuraNueva);
  }
  var json=stableStringify(payload);
  var hash=await sha256(json);
  var stamp=now.replace(/[:.]/g,"-");
  var id="respaldo-portal-"+stamp+"-"+hash.slice(0,12);
  var counts=countsFromMain(mainData);
  var manifest={id:id,documento:"parametros/principales",creadoEn:now,
      creadoPor:opts.actor||"",hashSha256:hash,bytes:byteLength(json),
      conteos:counts,proveedorRespaldo:"descarga-local",
      archivoNombre:id+".json",storageHabilitado:false,
      incluyeEstructuraNueva:payload.estructuraNueva!==undefined};
  /* v51: timestamp de SERVIDOR (sentinel que pasa el cliente) para
     que las reglas verifiquen respaldo <=24 h al vaciar. Sin este
     campo el respaldo no sirve para vaciar: hay que crear uno nuevo. */
  if(opts.creadoEnServidor!==undefined)
    manifest.creadoEnServidor=opts.creadoEnServidor;
  if(opts.conteosNuevaFuente!==undefined)
    manifest.conteosNuevaFuente=clone(opts.conteosNuevaFuente);
  return {id:id,json:json,hash:hash,bytes:byteLength(json),counts:counts,
    archivoNombre:id+".json",manifest:manifest};
}
async function createAndStoreBackup(adapter,mainData,opts){
  if(!adapter||typeof adapter.downloadJson!=="function")
    throw new Error("Falta descarga JSON local; no se creó respaldo.");
  var backup=await makeBackup(mainData,opts);
  await adapter.downloadJson(backup.archivoNombre,backup.json);
  await adapter.setDoc("respaldos/"+backup.id,backup.manifest,{merge:false});
  return backup;
}

/* ---------- lectura / conteos reales / migración ---------- */
/* v53: actividad/alertasUso exigen limit<=100 en reglas; listar sin
   limit da permission-denied (request.query.limit es null). Se pagina
   de 100 en 100 con cursor por id hasta agotar la colección. */
async function listAllPages(adapter,path){
  var out=[],startAfterId=null;
  for(var page=0;page<10000;page++){
    var rows=await adapter.listCollection(path,
      {limit:100,startAfterId:startAfterId});
    out=out.concat(rows);
    if(rows.length<100)break;
    startAfterId=rows[rows.length-1].id;
  }
  return out;
}
async function readRecords(adapter,opts){
  opts=opts||{};
  var roots=await adapter.listCollection("proyectos");
  var records={proyectos:roots.map(function(x){return x.data;}),
    etapas:[],pasos:[],comentarios:[],adjuntos:[],adjuntosContenido:[],
    historial:[],programas:[],actividad:[],configuracion:null};
  var kinds=["etapas","pasos","comentarios","adjuntos",
    "adjuntosContenido","historial"];
  for(var i=0;i<roots.length;i++){
    for(var k=0;k<kinds.length;k++){
      var rows=await adapter.listCollection(
        "proyectos/"+roots[i].id+"/"+kinds[k]);
      records[kinds[k]]=records[kinds[k]].concat(
        rows.map(function(x){return x.data;}));
    }
  }
  records.programas=(await adapter.listCollection("programas"))
    .map(function(x){return x.data;});
  records.actividad=(await listAllPages(adapter,"actividad"))
    .map(function(x){return x.data;});
  if(typeof adapter.getDoc==="function"){
    records.configuracion=await adapter.getDoc("configuracion/portal");
    records.usuariosRolesDoc=await adapter.getDoc(USUARIOS_ROLES_PATH);
    if(records.usuariosRolesDoc&&records.usuariosRolesDoc.usuariosRoles)
      records.usuariosRoles=records.usuariosRolesDoc.usuariosRoles;
  }
  if(opts.incluirAlertasUso)
    records.alertasUso=(await listAllPages(adapter,"alertasUso"))
      .map(function(x){return x.data;});
  return records;
}
async function readCounts(adapter,opts){
  opts=opts||{};
  var records=await readRecords(adapter,opts);
  var counts=countsFromMain(reconstruct(records));
  /* Contenidos REALES, no solo metadata: si falta uno o sobra un
     huérfano, no cuadra y la activación queda bloqueada. */
  counts.adjuntosContenido=(records.adjuntosContenido||[])
    .filter(function(x){return x&&!x.eliminado;}).length;
  counts.historial=(records.historial||[])
    .filter(function(x){return x&&!x.eliminado;}).length;
  /* Usuarios vive en configuracion/usuariosRoles (v50); licitaciones
     en su colección Fase 0: se cuentan donde viven de verdad. */
  counts.usuarios=0;
  try{
    if(records.usuariosRoles)
      counts.usuarios=Object.keys(records.usuariosRoles).length;
    else{
      var main=await adapter.getDoc("parametros/principales");
      if(main)counts.usuarios=countUsuarios(main);
    }
  }catch(e){counts.usuarios=0;}
  counts.licitaciones=0;
  try{
    var lic=await adapter.listCollection("licitaciones");
    counts.licitaciones=lic.filter(function(x){
      return x&&x.data&&!x.data.eliminado;}).length;
  }catch(e){counts.licitaciones=0;}
  return counts;
}
async function migrate(adapter,mainData,opts){
  opts=opts||{};
  if(!opts.backup||!opts.backup.id||!opts.backup.hash)
    throw new Error("Primero crea el respaldo completo.");
  var plan=planMigration(mainData,opts); /* valida tamaños antes de escribir */
  var ops=[],skipped=0;
  for(var j=0;j<plan.docs.length;j++){
    var doc=plan.docs[j];
    var existing=await adapter.getDoc(doc.path);
    if(existing){skipped++;continue;} /* idempotente: nunca sobrescribe */
    var data=clone(doc.data);
    if(doc.kind==="proyecto"||doc.kind==="configuracion")
      data.respaldoId=opts.backup.id;
    if(doc.kind==="adjuntoContenido"||
        (doc.kind==="adjunto"&&data.proveedor==="firestore")){
      data.migracionContenido=true;
      data.origenMigracion="parametros/principales";
      data.respaldoId=opts.backup.id;
      if(!data.migradoPor)data.migradoPor=opts.actor||"";
      if(!data.migradoEn)data.migradoEn=opts.now||new Date().toISOString();
    }
    ops.push({type:"set",path:doc.path,data:data,merge:false,kind:doc.kind});
  }
  var written=0,batches=0;
  if(ops.length){
    if(typeof adapter.batchWrite==="function"){
      var res=await writeOpsInBatches(adapter,ops,opts);
      written=res.written;batches=res.batches;
    }else{
      var guard=opts.guard||opts.usageGuard||null;
      if(guard){
        var decision=guard.record({writes:ops.length,
          reads:plan.docs.length,
          bypass:!!(opts.bypass||opts.bypassAutorizado),
          authorized:!!(opts.authorized||opts.autorizado||opts.bypassAutorizado),
          operationId:opts.operationId||opts.operacionId,now:opts.now});
        if(decision&&decision.allowed===false)
          throw new Error("Freno de uso activo: no se migró ("+
            (decision.reason||decision.motivo||"límite de uso")+").");
      }
      for(var i=0;i<ops.length;i++){
        await adapter.setDoc(ops[i].path,ops[i].data,{merge:false});
        written++;
      }
    }
  }
  var after=await readCounts(adapter,opts);
  /* No basta contar usuarios: el mapa migrado debe ser idéntico. */
  var rolesEsperados=stableStringify(
    usuariosRolesDocData(mainData).usuariosRoles);
  var rolesReales=null;
  try{
    var rdoc=await adapter.getDoc(USUARIOS_ROLES_PATH);
    if(rdoc&&rdoc.usuariosRoles)
      rolesReales=stableStringify(
        usuariosRolesDocData({usuariosRoles:rdoc.usuariosRoles}).usuariosRoles);
  }catch(e){}
  after.usuariosRolesCoinciden=rolesReales===rolesEsperados;
  return {plan:plan,before:plan.counts,after:after,
    coinciden:countsEqual(plan.counts,after)&&after.usuariosRolesCoinciden,
    written:written,skipped:skipped,batches:batches,backup:opts.backup};
}
async function activateNewSource(adapter,result,opts){
  opts=opts||{};
  if(!result||!result.coinciden||
      (result.before&&result.after&&!countsEqual(result.before,result.after)))
    throw new Error("Los conteos no coinciden; no se activa la lectura nueva.");
  if(!result.backup||!result.backup.id)
    throw new Error("Falta respaldo; no se activa la lectura nueva.");
  var now=opts.now||new Date().toISOString();
  var existing=await adapter.getDoc("configuracion/portal")||{};
  var config=Object.assign(defaultConfig(),existing);
  config.fuenteDatos="nueva";config.activadoEn=now;
  config.activadoPor=opts.actor||"";config.respaldoId=result.backup.id;
  config.conteos=result.after;
  config.proveedorArchivosPorDefecto="liga";config.modoArchivos="liga";
  config.storageHabilitado=false;
  config.usuariosRolesDoc=USUARIOS_ROLES_PATH;
  /* Indefinido: solo Administrador lo libera manualmente cambiando
     viejoPortalBloqueado=false tras archivar/borrar lo viejo. */
  config.viejoPortalBloqueado=true;
  config.viejoPortalBloqueadoDesde=now;
  config.requiereAutorizacionManualParaLiberar=true;
  await adapter.setDoc("configuracion/portal",config,{merge:false});
  return config;
}

/* ---------- v51 vaciado controlado del documento anterior ---------- */
/* Paso posterior a activar AMBAS fuentes. Deja parametros/principales
   en la forma mínima exacta de compatibilidad (sin borrar el doc):
   los clientes v50+ leen roles de configuracion/usuariosRoles y, con
   fuente nueva, ignoran multiproyectos; las listas vacías evitan que
   un cliente viejo sin fuente nueva reviva datos. Exige respaldo
   reciente (<=24 h, timestamp de servidor en el manifiesto),
   posterior a ambas activaciones, conteos que cuadran contra la
   fuente nueva y confirmación exacta. Idempotente. */
var VACIADO_CONFIRMACION="VACIAR DOCUMENTO ANTERIOR";
var VACIADO_CAMPOS=["version","fuenteDatos","documentoVaciado",
  "vaciadoEn","vaciadoPor","respaldoId","respaldoCreadoEn",
  "multiproyectos","updatedAt"];
function formaMinimaVaciado(opts){
  opts=opts||{};
  var now=opts.now||new Date().toISOString();
  return {version:1,fuenteDatos:"nueva",documentoVaciado:true,
    vaciadoEn:now,vaciadoPor:opts.actor||"",
    respaldoId:opts.respaldoId||"",
    respaldoCreadoEn:opts.respaldoCreadoEn||"",
    multiproyectos:{version:2,projects:[],programasCatalogo:[],
      licitaciones:[],activity:[],updatedAt:now},
    updatedAt:now};
}
function esFormaMinimaVaciado(data){
  if(!isObj(data)||data.documentoVaciado!==true)return false;
  var keys=Object.keys(data).sort();
  if(stableStringify(keys)!==stableStringify(VACIADO_CAMPOS.slice().sort()))
    return false;
  var m=data.multiproyectos;
  return data.version===1&&data.fuenteDatos==="nueva"&&isObj(m)&&
    m.version===2&&Array.isArray(m.projects)&&!m.projects.length&&
    Array.isArray(m.programasCatalogo)&&!m.programasCatalogo.length&&
    Array.isArray(m.licitaciones)&&!m.licitaciones.length&&
    Array.isArray(m.activity)&&!m.activity.length;
}
/* Revisa si un manifiesto sirve para vaciar. creadoEnServidorMs es
   el timestamp de servidor ya leído (ms) o null si no es verificable.
   conteosActuales/conteosRespaldo: objetos comparables (portal+lic). */
function revisarRespaldoVaciado(input){
  input=input||{};
  var motivos=[];
  var man=input.manifiesto||null;
  var nowMs=input.nowMs!=null?input.nowMs:Date.now();
  if(!man||!man.id)motivos.push("no hay respaldo registrado");
  else{
    if(man.documento!=="parametros/principales")
      motivos.push("el respaldo no es de parametros/principales");
    if(input.actor&&man.creadoPor!==input.actor)
      motivos.push("el respaldo lo creó otra cuenta; crea uno nuevo tú");
    var creadoMs=Date.parse(man.creadoEn||"");
    if(isNaN(creadoMs))motivos.push("el respaldo no tiene fecha válida");
    else{
      if(nowMs-creadoMs>24*60*60*1000||creadoMs>nowMs+5*60*1000)
        motivos.push("el respaldo tiene más de 24 h");
      ["portal","licitaciones"].forEach(function(k){
        var act=input.activadoEn&&input.activadoEn[k];
        if(!act)motivos.push("falta fecha de activación de "+k);
        else if(!(String(man.creadoEn)>String(act)))
          motivos.push("el respaldo no es posterior a la activación de "+k);
      });
    }
    var servidorMs=input.creadoEnServidorMs;
    if(servidorMs==null||isNaN(servidorMs))
      motivos.push("el respaldo no tiene timestamp de servidor verificable");
    else if(nowMs-servidorMs>24*60*60*1000||servidorMs>nowMs+5*60*1000)
      motivos.push("el timestamp de servidor del respaldo pasa de 24 h");
    if(!man.conteosNuevaFuente)
      motivos.push("el respaldo no trae conteos de la fuente nueva");
    else if(input.conteosActuales&&
        stableStringify(man.conteosNuevaFuente)!==
          stableStringify(input.conteosActuales))
      motivos.push("los conteos de la fuente nueva no cuadran con el respaldo");
  }
  return {ok:!motivos.length,motivos:motivos,
    requiereRespaldoNuevo:motivos.length>0};
}
function planVaciado(mainData,opts){
  opts=opts||{};
  var minimo=formaMinimaVaciado(opts);
  var bytesAntes=byteLength(mainData||{});
  var bytesDespues=byteLength(minimo);
  return {minimo:minimo,bytesAntes:bytesAntes,
    bytesDespues:bytesDespues,
    bytesLiberados:Math.max(0,bytesAntes-bytesDespues),
    camposQuedan:VACIADO_CAMPOS.slice(),
    yaVaciado:esFormaMinimaVaciado(mainData)};
}
async function vaciarDocumentoAnterior(adapter,input){
  input=input||{};
  if(input.confirmacion!==VACIADO_CONFIRMACION)
    throw new Error("Confirmación exacta requerida: escribe \""+
      VACIADO_CONFIRMACION+"\". No se vació nada.");
  if(!input.fuenteNuevaPortal||!input.fuenteNuevaLicitaciones)
    throw new Error("Ambas fuentes nuevas deben estar activas antes de vaciar.");
  var revision=revisarRespaldoVaciado(input);
  if(!revision.ok)
    throw new Error("Respaldo no válido para vaciar: "+
      revision.motivos.join("; ")+". Crea y descarga un respaldo nuevo primero.");
  var now=input.now||new Date().toISOString();
  var actor=input.actor||"";
  var main=await adapter.getDoc("parametros/principales");
  if(!main)throw new Error("No existe parametros/principales.");
  var plan=planVaciado(main,{now:now,actor:actor,
    respaldoId:input.manifiesto.id,
    respaldoCreadoEn:input.manifiesto.creadoEn});
  var yaVaciado=plan.yaVaciado;
  if(!yaVaciado)
    await adapter.setDoc("parametros/principales",plan.minimo,{merge:false});
  /* Actividad append-only + alerta admin, ids deterministas:
     repetir no duplica ni reescribe. */
  var sufijo=hashString(input.manifiesto.id).slice(0,12);
  var actId="vaciado-documento-anterior-"+sufijo;
  var texto="Documento anterior vaciado a forma mínima tras activar "+
    "la fuente nueva. Respaldo "+input.manifiesto.id+". Bytes "+
    plan.bytesAntes+" → "+plan.bytesDespues+" (liberados "+
    plan.bytesLiberados+").";
  if(!(await adapter.getDoc("actividad/"+actId)))
    await adapter.setDoc("actividad/"+actId,{id:actId,at:now,
      type:"vaciado-documento-anterior",text:texto,texto:texto,
      actor:actor,actorEmail:actor,authorEmail:actor,email:actor,
      projectId:"",projectName:"",respaldoId:input.manifiesto.id,
      bytesAntes:plan.bytesAntes,bytesDespues:plan.bytesDespues,
      bytesLiberados:plan.bytesLiberados,eliminado:false},{merge:false});
  var alertaId="vaciado-documento-anterior-"+sufijo;
  if(!(await adapter.getDoc("alertasUso/"+alertaId)))
    await adapter.setDoc("alertasUso/"+alertaId,{id:alertaId,
      tipo:"vaciado-documento-anterior",fecha:now,motivo:texto,
      email:actor,authorEmail:actor,respaldoId:input.manifiesto.id,
      bytesAntes:plan.bytesAntes,bytesDespues:plan.bytesDespues,
      bytesLiberados:plan.bytesLiberados,revisada:false,
      eliminado:false},{merge:false});
  return {yaVaciado:yaVaciado,plan:plan,actividadId:actId,
    alertaId:alertaId,respaldoId:input.manifiesto.id};
}

/* ---------- freno de uso (ventana móvil) ---------- */
/* Ventana móvil de 60 s. Umbrales por defecto: 120 escrituras/min y
   600 lecturas/min. "Sostenido" configurable: el exceso debe mantenerse
   sostenidoMs antes de frenar (0 = frena al cruzar). Al frenar conserva
   el estado (no se libera solo porque la ventana se mueva) y avisa una
   sola vez por episodio con onTrip; la alerta queda lista para guardar
   en alertasUso, pero el freno no escribe nada por su cuenta.
   Operaciones autorizadas (migración, carga Excel) usan bypass: se
   cuentan aparte y tienen tope absoluto por operación (por defecto
   5000 escrituras / 20000 lecturas). Liberación: enfriamiento +
   reset manual (o autoResetAfterCooldown). */
function createUsageGuard(opts){
  opts=opts||{};
  var windowMs=Number(opts.windowMs||opts.ventanaMs)||60000;
  var maxWrites=Number(opts.maxWritesPerMinute||opts.escriturasPorMinuto||
    opts.maxWrites)||120;
  var maxReads=Number(opts.maxReadsPerMinute||opts.lecturasPorMinuto||
    opts.maxReads)||600;
  var sustainedMs=Number(opts.sostenidoMs!=null?opts.sostenidoMs:
    (opts.sustainedMs!=null?opts.sustainedMs:
    (opts.sostenido!=null?opts.sostenido:0)))||0;
  var cooldownMs=Number(opts.enfriamientoMs!=null?opts.enfriamientoMs:
    (opts.cooldownMs!=null?opts.cooldownMs:60000));
  var bypassMaxWrites=Number(opts.bypassMaxWrites||
    opts.topeAbsolutoEscrituras||opts.absoluteMaxWritesPerOperation)||5000;
  var bypassMaxReads=Number(opts.bypassMaxReads||
    opts.topeAbsolutoLecturas||opts.absoluteMaxReadsPerOperation)||20000;
  var onTrip=typeof opts.onTrip==="function"?opts.onTrip:null;
  var autoReset=!!opts.autoResetAfterCooldown;
  var events=[],bypassOps={},bypassSeq=0;
  var bypassTotals={reads:0,writes:0,operaciones:0};
  var blocked={reads:0,writes:0,operaciones:0};
  var tripped=false,tripInfo=null,alert=null,overSince=null,overReason="";

  function nowMs(v){
    if(v!=null){
      if(typeof v==="number")return v;
      if(v instanceof Date)return v.getTime();
      var parsed=Date.parse(v);if(!isNaN(parsed))return parsed;
    }
    if(typeof opts.now==="function")return opts.now();
    if(typeof opts.now==="number")return opts.now;
    return Date.now();
  }
  function prune(now){
    var floor=now-windowMs;
    events=events.filter(function(e){return e.at>floor;});
  }
  function sums(){
    var s={reads:0,writes:0};
    events.forEach(function(e){s.reads+=e.reads;s.writes+=e.writes;});
    return s;
  }
  function snapshot(now){
    var s=sums();
    return {tripped:tripped,frenado:tripped,
      counts:s,conteos:clone(s),
      thresholds:{writesPerMinute:maxWrites,readsPerMinute:maxReads,
        windowMs:windowMs,sustainedMs:sustainedMs,cooldownMs:cooldownMs},
      umbrales:{escriturasPorMinuto:maxWrites,lecturasPorMinuto:maxReads,
        ventanaMs:windowMs,sostenidoMs:sustainedMs,
        enfriamientoMs:cooldownMs},
      overSince:overSince,sobreUmbralDesde:overSince,
      trip:clone(tripInfo),alert:clone(alert),alerta:clone(alert),
      bypass:{totals:clone(bypassTotals),totales:clone(bypassTotals),
        maxWritesPerOperation:bypassMaxWrites,
        maxReadsPerOperation:bypassMaxReads,
        operaciones:clone(bypassOps)},
      blocked:clone(blocked),bloqueadas:clone(blocked),
      cooldownUntil:tripInfo?tripInfo.cooldownUntil:null,
      retryAfterMs:tripped&&tripInfo?
        Math.max(0,tripInfo.cooldownUntil-now):0,
      now:now};
  }
  function doTrip(now,reason,projected){
    if(tripped)return false;
    tripped=true;
    tripInfo={at:now,fecha:new Date(now).toISOString(),reason:reason,
      motivo:reason,counts:clone(projected),
      thresholds:{writesPerMinute:maxWrites,readsPerMinute:maxReads},
      cooldownUntil:now+cooldownMs};
    alert={coleccion:"alertasUso",
      id:"uso-"+now+"-"+hashString(reason+now).slice(0,8),
      data:{tipo:"freno-uso",fecha:tripInfo.fecha,motivo:reason,
        conteos:clone(projected),
        umbrales:{escriturasPorMinuto:maxWrites,
          lecturasPorMinuto:maxReads,ventanaMs:windowMs,
          sostenidoMs:sustainedMs},
        enfriamientoHasta:new Date(now+cooldownMs).toISOString(),
        eliminado:false}};
    if(onTrip){
      try{onTrip(clone(alert),snapshot(now));}
      catch(e){tripInfo.onTripError=String(e&&e.message||e);}
    }
    return true;
  }
  function maybeAutoReset(now){
    if(tripped&&autoReset&&tripInfo&&now>=tripInfo.cooldownUntil)
      resetInternal(now);
  }
  function resetInternal(now){
    events=[];tripped=false;tripInfo=null;alert=null;
    overSince=null;overReason="";
    return snapshot(now);
  }
  function overReasonFor(projected){
    if(projected.writes>maxWrites)
      return "escrituras "+projected.writes+"/"+maxWrites+" por minuto";
    if(projected.reads>maxReads)
      return "lecturas "+projected.reads+"/"+maxReads+" por minuto";
    return "";
  }
  function evaluateSustained(now){
    prune(now);
    var s=sums(),reason=overReasonFor(s);
    if(!reason){overSince=null;overReason="";return s;}
    if(overSince==null){overSince=now;overReason=reason;}
    if(now-overSince>=sustainedMs)doTrip(now,overReason||reason,s);
    return s;
  }
  function record(input){
    var op=isObj(input)?input:{writes:Number(input)||0};
    var now=nowMs(op.now);
    var reads=Math.max(0,Number(op.reads||op.lecturas)||0);
    var writes=Math.max(0,Number(op.writes||op.escrituras)||0);
    maybeAutoReset(now);
    if(op.bypass){
      if(!(op.authorized||op.autorizado)){
        blocked.reads+=reads;blocked.writes+=writes;blocked.operaciones++;
        var denied=snapshot(now);
        denied.allowed=false;denied.permitido=false;
        denied.reason="bypass sin autorización";
        denied.motivo=denied.reason;return denied;
      }
      var opId=String(op.operationId||op.operacionId||
        ("operacion-"+(++bypassSeq)));
      var current=bypassOps[opId]||{reads:0,writes:0};
      if(current.writes+writes>bypassMaxWrites||
         current.reads+reads>bypassMaxReads){
        blocked.reads+=reads;blocked.writes+=writes;blocked.operaciones++;
        var capped=snapshot(now);
        capped.allowed=false;capped.permitido=false;capped.bypass=true;
        capped.operationId=opId;
        capped.reason="tope absoluto por operación ("+bypassMaxWrites+
          " escrituras / "+bypassMaxReads+" lecturas)";
        capped.motivo=capped.reason;return capped;
      }
      current.reads+=reads;current.writes+=writes;
      bypassOps[opId]=current;
      bypassTotals.reads+=reads;bypassTotals.writes+=writes;
      bypassTotals.operaciones++;
      var okBypass=snapshot(now);
      okBypass.allowed=true;okBypass.permitido=true;okBypass.bypass=true;
      okBypass.operationId=opId;okBypass.operationTotals=clone(current);
      return okBypass;
    }
    prune(now);
    if(tripped){
      blocked.reads+=reads;blocked.writes+=writes;blocked.operaciones++;
      var stopped=snapshot(now);
      stopped.allowed=false;stopped.permitido=false;
      stopped.reason=tripInfo?tripInfo.reason:"freno de uso activo";
      stopped.motivo=stopped.reason;return stopped;
    }
    var s=sums();
    var projected={reads:s.reads+reads,writes:s.writes+writes};
    var reason=overReasonFor(projected);
    if(reason){
      if(overSince==null){overSince=now;overReason=reason;}
      if(now-overSince>=sustainedMs){
        doTrip(now,overReason||reason,projected);
        blocked.reads+=reads;blocked.writes+=writes;blocked.operaciones++;
        var trippedNow=snapshot(now);
        trippedNow.allowed=false;trippedNow.permitido=false;
        trippedNow.reason=overReason||reason;
        trippedNow.motivo=trippedNow.reason;return trippedNow;
      }
      events.push({at:now,reads:reads,writes:writes});
      var warning=snapshot(now);
      warning.allowed=true;warning.permitido=true;
      warning.sobreUmbral=true;warning.warning=reason;
      warning.reason=reason;warning.motivo=reason;return warning;
    }
    overSince=null;overReason="";
    events.push({at:now,reads:reads,writes:writes});
    var ok=snapshot(now);
    ok.allowed=true;ok.permitido=true;return ok;
  }
  function check(input){
    var op=isObj(input)?input:{};
    var now=nowMs(op.now);
    maybeAutoReset(now);
    if(!tripped)evaluateSustained(now);
    var result=snapshot(now);
    var reads=Math.max(0,Number(op.reads||op.lecturas)||0);
    var writes=Math.max(0,Number(op.writes||op.escrituras)||0);
    var projected={reads:result.counts.reads+reads,
      writes:result.counts.writes+writes};
    var reason=overReasonFor(projected);
    result.allowed=!tripped&&(!reason||sustainedMs>0&&
      (overSince==null||now-overSince<sustainedMs));
    result.permitido=result.allowed;
    result.projected=projected;
    if(reason){result.reason=reason;result.motivo=reason;}
    return result;
  }
  function state(nowInput){
    var now=nowMs(isObj(nowInput)?nowInput.now:nowInput);
    maybeAutoReset(now);
    if(!tripped)evaluateSustained(now);
    return snapshot(now);
  }
  function reset(input){
    var op=isObj(input)?input:{now:input};
    var now=nowMs(op.now);
    if(tripped&&tripInfo&&now<tripInfo.cooldownUntil&&
       !(op.force&&(op.authorized||op.autorizado))){
      var waiting=snapshot(now);
      waiting.reset=false;waiting.allowed=false;waiting.permitido=false;
      waiting.reason="enfriamiento: espera "+waiting.retryAfterMs+" ms";
      waiting.motivo=waiting.reason;return waiting;
    }
    var done=resetInternal(now);
    done.reset=true;done.allowed=true;done.permitido=true;return done;
  }
  return {record:record,consume:record,registrar:record,
    check:check,verificar:check,state:state,estado:state,
    reset:reset,reiniciar:reset,
    isTripped:function(now){return state(now).tripped;},
    trip:function(reason,nowInput){
      var now=nowMs(isObj(nowInput)?nowInput.now:nowInput);
      prune(now);doTrip(now,String(reason||"freno manual"),sums());
      return snapshot(now);}};
}

/* ---------- adaptador de archivos por proveedor ---------- */
/* providers: {liga:{guardar,leer,borrar,listar},
               firestore:{guardar|setDoc,getDoc,deleteDoc,listar},
               storage:{guardar|upload,leer|download,borrar|delete,listar}}
   Sin proveedor Storage, guardar con proveedor "storage" falla claro
   (futuro) pero preparar() deja la metadata con storagePath reservado.
   Sin proveedor Firestore, guardar devuelve metadata + contenido para
   que el llamador lo escriba en su lote. Liga exige https. */
function createFileAdapter(providers,opts){
  providers=providers||{};opts=opts||{};
  var maxFirestore=Number(opts.maxFirestoreBytes)||
    MAX_CONTENIDO_FIRESTORE_BYTES;
  var maxStorage=Number(opts.maxStorageBytes)||25*1024*1024;
  var registry={};

  function inferProvider(file){
    if(file.proveedor)return file.proveedor;
    if(file.provider)return file.provider;
    if(embeddedData(file))return "firestore";
    if(file.storagePath)return "storage";
    if(file.url)return "liga";
    return "liga";
  }
  function preparar(file){
    if(!isObj(file))throw new Error("Archivo inválido.");
    var proveedor=inferProvider(file);
    if(["liga","firestore","storage"].indexOf(proveedor)<0)
      throw new Error("Proveedor de archivo no válido: "+proveedor);
    var name=safeFileName(file.name||file.title||file.caption||"archivo");
    var id=safeDocId(file.id,"adjunto-"+hashString(
      name+"|"+(file.url||file.storagePath||file.contenidoRef||"")+"|"+
      (file.size||"")).slice(0,12));
    var storagePath=file.storagePath||
      ((file.proyectoId?"proyectos/"+safeDocId(file.proyectoId)+"/adjuntos/"
        :"portal/adjuntos/")+id+"/"+name);
    var contenidoRef=file.contenidoRef||
      ((file.proyectoId?"proyectos/"+safeDocId(file.proyectoId)+
        "/adjuntosContenido/":"adjuntosContenido/")+id);
    var meta={id:id,name:name,title:file.title||name,
      mime:file.mime||"",size:Math.max(0,Number(file.size)||0),
      kind:file.kind||"",proveedor:proveedor,uso:file.uso||"paso",
      proyectoId:file.proyectoId||"",etapaId:file.etapaId||"",
      pasoId:file.pasoId||"",
      authorEmail:String(file.authorEmail||"").toLowerCase(),
      eliminado:false};
    var contenido=null;
    if(proveedor==="liga"){
      var url=String(file.url||"").trim();
      var parsed=null;
      try{parsed=new URL(url);}catch(e){}
      if(!parsed||parsed.protocol!=="https:"||parsed.username||parsed.password)
        throw new Error("Liga inválida: debe ser una URL https sin "+
          "credenciales.");
      meta.kind="link";meta.url=url;
      /* Sin storagePath/contenidoRef: el archivo vive fuera. */
    }else if(proveedor==="firestore"){
      var embedded=embeddedData(file);
      if(!embedded&&!file.contenidoRef)
        throw new Error("Falta el contenido (dataUrl) para guardar en Firestore.");
      meta.storagePath=storagePath;meta.contenidoRef=contenidoRef;
      meta.contenidoId=id;
      if(embedded){
        var bytes=byteLength(embedded.dataUrl);
        if(bytes>maxFirestore)
          throw new Error("Archivo demasiado grande para Firestore: "+name+
            " ocupa "+bytes+" bytes en dataUrl y el límite seguro es "+
            maxFirestore+" bytes (900 KiB). Súbelo a la carpeta de la "+
            "empresa y pega la liga.");
        meta.mime=file.mime||embedded.parts.mime;
        if(file.mime&&file.mime!==embedded.parts.mime)
          throw new Error("El mime no coincide con el contenido: "+name);
        meta.size=meta.size||Math.floor(embedded.parts.data.length*3/4);
        meta.kind=meta.kind||(meta.mime.indexOf("image/")===0?"image":"file");
        contenido={id:id,adjuntoId:id,proyectoId:meta.proyectoId,
          etapaId:meta.etapaId,pasoId:meta.pasoId,uso:meta.uso,
          proveedor:"firestore",dataUrl:embedded.dataUrl,mime:meta.mime,
          name:name,size:meta.size,authorEmail:meta.authorEmail,
          storagePath:storagePath,eliminado:false};
      }
    }else{ /* storage futuro */
      if(meta.size>maxStorage)
        throw new Error("Archivo demasiado grande para Storage: "+name+
          " pesa "+meta.size+" bytes y el límite es "+maxStorage+".");
      var emb=embeddedData(file);
      if(emb){
        meta.mime=file.mime||emb.parts.mime;
        meta.size=meta.size||Math.floor(emb.parts.data.length*3/4);
        if(meta.size>maxStorage)
          throw new Error("Archivo demasiado grande para Storage: "+name+".");
      }
      meta.kind=meta.kind||(meta.mime.indexOf("image/")===0?"image":"file");
      meta.storagePath=storagePath;
    }
    return {metadata:meta,contenido:contenido};
  }
  function handlerFor(proveedor,methods){
    var p=providers[proveedor];
    if(!p)return null;
    if(typeof p==="function")return p;
    for(var i=0;i<methods.length;i++)
      if(typeof p[methods[i]]==="function")return p[methods[i]].bind(p);
    return null;
  }
  async function guardar(file){
    var prepared=preparar(file);
    var meta=prepared.metadata;
    /* v51: contenido Firestore nuevo solo en migración autorizada
       (antes de activar). En uso normal, archivos nuevos por liga. */
    if(meta.proveedor==="firestore"&&
        !(opts.migracionAutorizada||opts.allowFirestoreContenido))
      throw new Error("Archivos nuevos solo por liga: el contenido "+
        "Firestore nuevo solo se crea en la migración autorizada, "+
        "antes de activar la fuente nueva. Sube el archivo a la "+
        "carpeta de la empresa y pega la liga.");
    if(meta.proveedor==="storage"){
      var upload=handlerFor("storage",["guardar","save","upload","put"]);
      if(!upload)
        throw new Error("Storage aún no está habilitado (plan gratuito). "+
          "La ruta quedó reservada en "+meta.storagePath+"; por ahora "+
          "sube el archivo a la carpeta de la empresa y pega la liga.");
      var uploaded=await upload({metadata:clone(meta),file:clone(file)});
      if(isObj(uploaded))Object.assign(meta,uploaded);
      meta.proveedor="storage";
    }else if(meta.proveedor==="firestore"&&prepared.contenido){
      var save=handlerFor("firestore",["guardar","save","put","upload"]);
      var p=providers.firestore;
      if(save)await save({metadata:clone(meta),
        contenido:clone(prepared.contenido),file:clone(file)});
      else if(p&&typeof p.setDoc==="function")
        await p.setDoc(meta.contenidoRef,clone(prepared.contenido),
          {merge:false});
    }else if(meta.proveedor==="liga"){
      var saveLink=handlerFor("liga",["guardar","save","put"]);
      if(saveLink)await saveLink({metadata:clone(meta),file:clone(file)});
    }
    registry[meta.id]={metadata:clone(meta),
      contenido:clone(prepared.contenido)};
    return {metadata:clone(meta),contenido:clone(prepared.contenido)};
  }
  async function leer(ref){
    var meta=isObj(ref)?clone(ref):{id:String(ref||"")};
    var known=registry[meta.id];
    if(known&&!meta.proveedor)meta=clone(known.metadata);
    var proveedor=meta.proveedor||inferProvider(meta);
    if(proveedor==="liga"){
      if(!meta.url)throw new Error("Liga sin URL.");
      return {metadata:meta,url:meta.url,proveedor:"liga"};
    }
    if(proveedor==="firestore"){
      var read=handlerFor("firestore",["leer","read","get","download"]);
      var p=providers.firestore,contenido=null;
      if(read)contenido=await read(clone(meta));
      else if(p&&typeof p.getDoc==="function"&&meta.contenidoRef)
        contenido=await p.getDoc(meta.contenidoRef);
      else if(known)contenido=clone(known.contenido);
      return {metadata:meta,contenido:contenido||null,
        dataUrl:contenido?contenido.dataUrl||null:null,
        pendiente:!contenido,proveedor:"firestore"};
    }
    var download=handlerFor("storage",["leer","read","get","download"]);
    if(!download)
      throw new Error("Storage aún no está habilitado; no se puede leer "+
        (meta.storagePath||meta.id)+".");
    var result=await download(clone(meta));
    return {metadata:meta,contenido:result||null,proveedor:"storage",
      storagePath:meta.storagePath};
  }
  async function borrar(ref){
    var meta=isObj(ref)?clone(ref):{id:String(ref||"")};
    var known=registry[meta.id];
    if(known&&!meta.proveedor)meta=clone(known.metadata);
    var proveedor=meta.proveedor||inferProvider(meta);
    if(proveedor==="liga"){
      delete registry[meta.id];
      return {borrado:true,externo:true,proveedor:"liga",
        nota:"Solo se quitó la liga del portal; el archivo externo no se tocó."};
    }
    if(proveedor==="firestore"){
      var del=handlerFor("firestore",["borrar","delete","remove"]);
      var p=providers.firestore;
      if(del)await del(clone(meta));
      else if(p&&typeof p.deleteDoc==="function"&&meta.contenidoRef)
        await p.deleteDoc(meta.contenidoRef);
      delete registry[meta.id];
      return {borrado:true,proveedor:"firestore",
        contenidoRef:meta.contenidoRef||null};
    }
    var remove=handlerFor("storage",["borrar","delete","remove"]);
    if(!remove)
      throw new Error("Storage aún no está habilitado; no se puede borrar "+
        (meta.storagePath||meta.id)+".");
    await remove(clone(meta));
    delete registry[meta.id];
    return {borrado:true,proveedor:"storage",storagePath:meta.storagePath};
  }
  async function listar(filter){
    filter=filter||{};
    if(filter.proveedor){
      var list=handlerFor(filter.proveedor,["listar","list"]);
      if(list){
        var rows=await list(clone(filter));
        return Array.isArray(rows)?rows:[];
      }
    }
    return Object.keys(registry).map(function(id){
      return clone(registry[id].metadata);})
      .filter(function(meta){
        if(filter.proveedor&&meta.proveedor!==filter.proveedor)return false;
        if(filter.proyectoId&&meta.proyectoId!==filter.proyectoId)return false;
        if(filter.pasoId&&meta.pasoId!==filter.pasoId)return false;
        if(filter.uso&&meta.uso!==filter.uso)return false;
        return true;});
  }
  return {guardar:guardar,save:guardar,leer:leer,read:leer,
    borrar:borrar,delete:borrar,listar:listar,list:listar,
    preparar:preparar,prepare:preparar,
    MAX_CONTENIDO_FIRESTORE_BYTES:maxFirestore};
}

return {clone:clone,canonical:canonical,stableStringify:stableStringify,
  byteLength:byteLength,sha256:sha256,safeDocId:safeDocId,
  countsFromMain:countsFromMain,countsEqual:countsEqual,
  usuariosRolesDocData:usuariosRolesDocData,USUARIOS_ROLES_PATH:USUARIOS_ROLES_PATH,
  defaultConfig:defaultConfig,proyectoResumen:proyectoResumen,
  planMigration:planMigration,reconstruct:reconstruct,
  makeBackup:makeBackup,createAndStoreBackup:createAndStoreBackup,
  migrate:migrate,readRecords:readRecords,readCounts:readCounts,
  activateNewSource:activateNewSource,
  VACIADO_CONFIRMACION:VACIADO_CONFIRMACION,
  VACIADO_CAMPOS:VACIADO_CAMPOS,
  formaMinimaVaciado:formaMinimaVaciado,
  esFormaMinimaVaciado:esFormaMinimaVaciado,
  revisarRespaldoVaciado:revisarRespaldoVaciado,
  planVaciado:planVaciado,
  vaciarDocumentoAnterior:vaciarDocumentoAnterior,
  createUsageGuard:createUsageGuard,createFileAdapter:createFileAdapter,
  docHash:docHash,diffDocs:diffDocs,writeOpsInBatches:writeOpsInBatches,
  MAX_CONTENIDO_FIRESTORE_BYTES:MAX_CONTENIDO_FIRESTORE_BYTES,
  MAX_BATCH_WRITES:MAX_BATCH_WRITES};
});
