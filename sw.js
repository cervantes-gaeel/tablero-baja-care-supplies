/* v63 (Claude, rama fase-6b-resultado-contratos): Fase 6b — Resultado, contratos, puntos de cuidado, documentos publicados e historial; Ganada sigue activa hasta cerrarla; montos nuestros del fallo solo en preciosLicitaciones; licitaciones-consulta.js en caché. v62 (Claude, rama fase-6a-actualizar-excel): Fase 6a — actualizar una licitación con un Excel nuevo ("Qué cambia"): se actualiza lo del Excel y no se toca lo del equipo; lo que ya no viene queda en gris; historial de fechas movidas; licitaciones-actualizar.js en caché. Correcciones: el Colaborador puede seguir palomeando aunque se haya borrado un paso (Licitaciones y Proyectos), quitar una palomita de documento se guarda, y dos personas guardando en el mismo instante no se pisan (cada quien manda solo los campos que cambió). v61 (Claude, rama fase-5-correccion-cargando-partidas): corrección — Partidas se quedaba en "Cargando partidas…" al abrirla tocando su título; ahora la sección se pinta en su lugar. v60 (Claude, rama fase-5-precios-carga-masiva): Fase 5 — sección Partidas (todo el equipo, sin precios) y precios con IVA + archivo de carga masiva de Compras MX (solo Supervisor/Administrador); licitaciones-precios.js en caché. v59 (Claude, rama fase-4-apartados-comprasmx): Fase 4 — etapa 4 agrupada como la proposición de Compras MX (Legal-administrativo, Técnico, Económico, Extra obligatorio, Sin apartado), palomita por documento compartida entre apartados, apartado listo con documentos + liga del PDF, nombre de archivo ≤15 caracteres, Lista para subir; licitaciones-apartados.js en caché. v58 (Claude, rama fase-3-inicio-licitaciones): Fase 3 — inicio de Licitaciones (Hoy, Esta semana, tarjetas, Calendario general, Terminadas) y Configuración (días inhábiles, zona, IVA). v57 (Claude, rama fase-2-hoy-linea-calendario): Fase 2 — tarjeta de Hoy, línea de tiempo y calendario de la licitación; vencimientos calculados con días hábiles; fecha simulada por equipo. v56 (Claude, rama fase-1-colaborador-licitaciones): fallos de Licitaciones visibles con Reintentar, escuchas que se reabren al cambiar el rol, palomita del Colaborador sí se guarda, la copia local ya no se descarta al recargar; cambiar de cuenta en la misma pestaña ya no marca licitaciones/proyectos como borrados (solo borrados explícitos); el Administrador recupera licitaciones borradas. v55 (Fase 1, rama fase-1-cargar-excel): Cargar Excel de la IA (plantilla 1.3) con "Revisa antes de guardar"; licitaciones-excel.js en caché; lector de Excel /vendor/exceljs-4.4.0.min.js se carga solo al abrir el asistente. v53: paginación actividad/alertasUso limit100 en conteos migración + adaptador bypass freno. v52: corrección startSync (rolesRef no se anula antes de onSnapshot). v51: actividad append-only, contenido solo migración admin pre-activación, vaciado controlado documento anterior. v50: usuariosRoles en documento propio configuracion/usuariosRoles, reglas probadas en emulador. v49: Fase 0b local Proyectos/Programas/Actividad separados, freno uso, archivos solo liga. v48: eficiencia Firestore: texto tras pausa 2.8s/blur, listeners Licitaciones por pantalla y sync diff en lotes. v47: Fase 0 Licitaciones plan gratuito, sin Storage; adjuntos nuevos solo liga y embebidos previos en registros Firestore separados. */
/* v45: Licitaciones como Proyectos: lista en filas compactas, detalle #/licitacion/id con etapas/pasos, checklist T-129, comentarios/documentos y fusión jerárquica; la licitación existente migra conservando campos y etapa según estado. v44: Programas pasa a la columna derecha de Inicio con clasificación libre (sugerencias), filtro por clasificación, buscador por nombre/descripción y filtro de sesión; Servicios/Tus proyectos quedan a la izquierda. v43: Licitaciones como servicio real (state.licitaciones, CRUD admin/supervisor, colaborador solo ve, filtros y resumen en Inicio). v42: se revierte v41 a Baja Care Supplies (titulo/header/login/privacidad/iconos/manifest) y se quita Actividad reciente de Inicio dejando la columna libre; ruta Actividad intacta, datos intactos. */
/* v40: catálogo de Programas en Inicio (enlace https, visibilidad por rol, admin agrega/edita/borra/reordena, fusión por ID). v39: Inicio útil con resumen, proyectos y actividad. v38: inicio de sesión explícito aterriza en Inicio (#/); recargar con sesión activa conserva la vista; salir deja ruta limpia. */
/* v36: Política de privacidad en #/privacidad, accesible sin sesión desde login, pie de Inicio y menú de cuenta. */
/* v34: bolita de iniciales con menú de cuenta, logo PNG transparente (favicon/PWA), Inicio sin sección Sistema.
   Service worker: Proyectos Baja Care Supplies (multiproyectos v2).
   v31 (17 dic 2026): auditoría P0/P1 concurrencia (base persistida, primer snapshot 3 vías, cola al ejecutar, dirty por campo, acceso retirado en vivo), visual/celular y UX claros; solo local, sin desplegar en esta pasada.
   Sube CACHE_NAME cuando cambien los archivos de la app.
   v28 (17 dic 2026): usuarios sin guardado innecesario por orden de llaves, reintento separado y tabla opcional por paso con tamaños 3x5/5x10/8x15/personalizado, totales y fusión por celda; v27: estado dos filas, detalle lectura y comentario visible; v26 (17 dic 2026): login no se cuelga si IndexedDB/setPersistence o getRedirectResult no responden (tiempos limite, popup inmediato en el clic, vigilancia de arranque si el SDK no carga); v25: diálogo propio sin prompt/confirm/alert nativos, Reordenar compacto en encabezado de etapa, adjuntos reales foto/PDF/Excel y captura pegada con límites Firestore; v24: etapas como tarjetas-botón claras; v23: edición simultánea 2-3 socios con transacción Firestore y fusión 3 vías por ID/campo, conflictos con aviso en Actividad; v22: pestañas de etapas en cuadrícula pareja, nombres largos en 2 líneas con ellipsis sin encimarse y estado visible; v21: segunda auditoría código+UX (fecha local, cola de escrituras, deshacer completado, borradores que sobreviven render remoto, foco/teclado, caché local se limpia al salir); v20: auditoría de bugs (actividad sin duplicar, estado corrupto/IDs, Excel sin fórmulas, renombrar/borrar proyecto, fusión remota sin perder comentarios); v19: comentarios por paso, actividad reciente, documentos por paso, exportar Excel/PDF, renombrar/reordenar/borrar etapas y archivar proyectos; v18: modo Reordenar pasos (asitas ⋮⋮ ocultas hasta activar "Reordenar pasos", arrastrar dentro de la etapa, Subir/Bajar y Mover a etapa en la ruedita, solo Administrador/Supervisor); v17 (17 dic 2026): editar pasos sin saltar arriba (scroll, etapas abiertas, editor y foco se conservan; snapshot remoto se difiere y fusiona) y vista móvil completa sin scroll horizontal; v16: video del login siempre se reproduce (sin bloqueo por animaciones desactivadas, play forzado por JS, cache-bust ?v=16); v15 video del logo en el login en vez de foto de fachada; v14 editar nombre de usuarios existentes; v13 nombre corto en Estado, login con foto de fachada, usuarios y roles (Administrador/Supervisor/Colaborador); v12 pasos en lista con ruedita de opciones y botones simplificados; v11 foto de portada y fotos de referencia por proyecto, borrar paso con confirmación; v10 rediseño sobrio sin look de IA; v9 alineación de campos; v8 pasos editables; v7 rediseño premium; v6 login nuevo; no cachear navegación ni respuestas
   con parámetros, para no atrapar el regreso de Google (auth) ni
   servir una versión vieja del HTML. */
var CACHE_NAME = "bcs-proyectos-v63";
var SHELL = ["/","/index.html","/manifest.json","/licitaciones-fase0.js","/portal-fase0b.js","/licitaciones-consulta.js","/licitaciones-excel.js","/licitaciones-fechas.js","/licitaciones-apartados.js","/licitaciones-precios.js","/licitaciones-actualizar.js","/logo.png","/icon-192.png","/icon-512.png","/icon-maskable-512.png","/apple-touch-icon.png","/favicon-64.png","/fachada-ensenada.jpg","/login-video-poster.jpg"];
self.addEventListener("install",function(e){e.waitUntil(caches.open(CACHE_NAME).then(function(c){
  /* Un asset faltante no debe tumbar todo el service worker. */
  return Promise.all(SHELL.map(function(u){return c.add(u).catch(function(){});}));
}).then(function(){return self.skipWaiting();}));});
self.addEventListener("activate",function(e){e.waitUntil(caches.keys().then(function(keys){return Promise.all(keys.filter(function(k){return k!==CACHE_NAME;}).map(function(k){return caches.delete(k);}));}).then(function(){return self.clients.claim();}));});
self.addEventListener("fetch",function(e){
  if(e.request.method!=="GET")return;
  var url=new URL(e.request.url);
  /* Solo mismo origen: Firebase/Google auth y Firestore van directo
     a la red, nunca por caché. */
  if(url.origin!==self.location.origin)return;
  if(/\.mp4$/i.test(url.pathname))return;
  /* Navegación (incluye el regreso del redirect de Google, que puede
     traer parámetros): siempre red, sin guardar la respuesta. Solo
     si no hay red se sirve el HTML cacheado como respaldo. */
  if(e.request.mode==="navigate"||url.pathname==="/"||url.pathname==="/index.html"){
    e.respondWith(fetch(e.request).catch(function(){
      return caches.match("/index.html").then(function(hit){return hit||caches.match("/");});
    }));
    return;
  }
  /* Cualquier URL con parámetros no se cachea, salvo assets del
     shell con cache-bust (poster del login): red y respaldo cache. */
  if(url.search){
    if(SHELL.indexOf(url.pathname)>=0){
      e.respondWith(fetch(e.request).catch(function(){return caches.match(url.pathname);}));
    }
    return;
  }
  /* Estáticos del shell: red primero y se refresca la copia. */
  e.respondWith(fetch(e.request).then(function(res){
    if(res&&res.ok&&SHELL.indexOf(url.pathname)>=0){
      var copy=res.clone();
      caches.open(CACHE_NAME).then(function(c){c.put(e.request,copy);});
    }
    return res;
  }).catch(function(){return caches.match(e.request);}));
});
