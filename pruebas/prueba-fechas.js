/* Pruebas Fase 2: fechas clave, vencimientos, Hoy, línea de tiempo y calendario. */
"use strict";
var path=require("path"),fs=require("fs"),assert=require("assert");
var ExcelJS=require("exceljs");
var LX=require("../licitaciones-excel.js"),LF=require("../licitaciones-fechas.js");
function etapasBase(){
  var html=fs.readFileSync(path.join(__dirname,"..","index.html"),"utf8");
  var ini=html.indexOf("var LICITACION_DEFAULT_STAGES=");
  return new Function(html.slice(ini,html.indexOf("];",ini)+2).replace("var LICITACION_DEFAULT_STAGES=","return "))();
}
var ETAPAS=etapasBase(),pasadas=0,fallas=0,cola=[];
function prueba(n,f){cola.push([n,f]);}
async function leer(nombre){
  var wb=new ExcelJS.Workbook();await wb.xlsx.readFile(path.join(__dirname,"datos",nombre));
  var l=LX.leerPlantilla(LX.normalizarLibro(wb));
  var c=LX.armarCarga(l.datos,{etapasBase:ETAPAS,actor:"p@bajacs.com",now:"2026-12-22T18:00:00.000Z",
    ahoraLocal:"2026-12-22T10:00",archivoBase64:"QQ==",archivo:{nombre:nombre}});
  return {datos:l.datos,item:c.item};
}
function preparar(r,hoy){
  var cal=LF.crearCalendario([]);
  var eventos=LF.resolverEventos(r.datos.fechas,{calendario:cal});
  var ctx=LF.contexto(eventos,{calendario:cal});
  return {eventos:eventos,ctx:ctx,ag:LF.agenda(r.item,eventos,ctx,hoy)};
}
function ev(eventos,c){return eventos.filter(function(e){return e.codigo===c;})[0];}
function pasoPorRef(item,ref){var x=null;item.stages.forEach(function(s,i){s.steps.forEach(function(p){
  if(p.origenRef===ref||p.id.endsWith("-"+ref))x={paso:p,etapa:s,i:i};});});return x;}

prueba("Días inhábiles de ley 2026 y 2027 (lunes cívicos calculados)",function(){
  assert.deepStrictEqual(LF.diasInhabilesLey(2026),["2026-01-01","2026-02-02","2026-03-16","2026-05-01","2026-09-16","2026-11-16","2026-12-25"]);
  assert.deepStrictEqual(LF.diasInhabilesLey(2027),["2027-01-01","2027-02-01","2027-03-15","2027-05-01","2027-09-16","2027-11-15","2027-12-25"]);
  assert.ok(LF.diasInhabilesLey(2030).indexOf("2030-10-01")>=0);
  var cal=LF.crearCalendario(["2026-12-24"]);
  assert.strictEqual(cal.esHabil("2026-12-25"),false);assert.strictEqual(cal.esHabil("2026-12-24"),false);
  assert.strictEqual(cal.esHabil("2026-12-26"),false);assert.strictEqual(cal.esHabil("2026-12-28"),true);
  /* 3 hábiles antes del lunes 9 nov 2026 = miércoles 4 nov. */
  assert.strictEqual(LF.crearCalendario().sumarHabiles("2026-11-09",-3),"2026-11-04");
  /* Cruza el lunes 16 nov (inhábil). */
  assert.strictEqual(LF.crearCalendario().sumarHabiles("2026-11-13",1),"2026-11-17");
});

prueba("T-129: fechas clave (vigente > original > relativa encadenada)",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),p=preparar(r,"2026-12-22T10:00"),e=p.eventos;
  assert.strictEqual(ev(e,"APERTURA").fecha,"2026-11-09T09:30");
  assert.strictEqual(ev(e,"APERTURA").original,"2026-08-24T10:00");
  assert.strictEqual(ev(e,"OSD").movimientos,5,"17/11 → 25/11 → 30/11 → 04/12 → 07/12 10:00 → 07/12 12:00");
  assert.strictEqual(ev(e,"ENTREGA_BIENES").fecha,"2026-11-30");
  assert.strictEqual(ev(e,"FIRMA_CONTRATO").fecha,"2026-12-30");
  assert.strictEqual(ev(e,"FIRMA_CONTRATO").aproximada,true);
  var g=ev(e,"ENTREGA_GARANTIA");
  assert.strictEqual(g.fecha,"2027-01-09");assert.strictEqual(g.calculada,true);assert.strictEqual(g.aproximada,true);
  assert.strictEqual(ev(e,"PUBLICACION").fecha,"");
  assert.strictEqual(ev(e,"JUNTA_ACLARACIONES_2").nombre,"Junta de aclaraciones (2ª)");
});

prueba("T-130: relativas encadenadas y Por definir",async function(){
  var r=await leer("T-130_plantilla_1.3.xlsx"),e=preparar(r,"2026-12-22T10:00").eventos;
  assert.strictEqual(ev(e,"PLANO_AREA").fecha,"2026-10-20","5 hábiles tras el fallo 13 oct");
  assert.strictEqual(ev(e,"GUIAS_MECANICAS").fecha,"2026-11-03","10 hábiles tras el plano 20 oct");
  assert.strictEqual(ev(e,"ENTREGA_BIENES").fecha,"2026-11-30","90 naturales tras la orden 1 sep");
  /* Sin la fecha del fallo, la firma queda Por definir. */
  var filas=r.datos.fechas.map(function(f){return Object.assign({},f);})
    .filter(function(f){return f.Evento!=="FALLO"&&f.Evento!=="FIRMA_CONTRATO";});
  filas.push({Evento:"FIRMA_CONTRATO",relativa:{n:15,tipo:"habiles",ancla:"FALLO",texto:"15 días hábiles tras el fallo"}});
  var e2=LF.resolverEventos(filas,{});
  assert.strictEqual(ev(e2,"FIRMA_CONTRATO").porDefinir,"Por definir: 15 días hábiles después del fallo");
  assert.strictEqual(ev(e2,"FIRMA_CONTRATO").fecha,"");
});

prueba("Vencimientos de pasos según las reglas",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),p=preparar(r,"2026-12-22T10:00"),ctx=p.ctx;
  /* Sin LIMITE_PREGUNTAS: 2 hábiles antes de la 1ª junta (mié 23 sep) = lun 21 sep. */
  assert.deepStrictEqual(ctx.limite,{fecha:"2026-09-21",regla:"2 días hábiles antes de la primera junta"});
  function v(ref){var x=pasoPorRef(r.item,ref);return LF.fechaDePaso(x.paso,x.etapa,x.i,ctx);}
  assert.strictEqual(v("registrar").fecha,"2026-09-21");
  assert.strictEqual(v("R-001")&&v("R-001").fecha,"2026-09-21");
  assert.strictEqual(v("TE-03").fecha,"2026-11-04");
  assert.strictEqual(v("TE-03").regla,"3 días hábiles antes de la apertura");
  assert.strictEqual(v("entregar").fecha,"2026-11-06");
  assert.strictEqual(v("JUNTA_ACLARACIONES").fecha,"2026-09-24","acta: 1 hábil después de la junta");
  assert.strictEqual(v("CIERRE_JUNTA_2").fecha,"2026-11-04");
  assert.strictEqual(v("acta").fecha,"2026-11-04","1 hábil después de la última junta (3 nov)");
  assert.strictEqual(v("asistir-junta").fecha,"2026-09-23");
  assert.strictEqual(v("folio").fecha,"2026-11-09");
  assert.strictEqual(v("fallo").fecha,"2026-12-08");
  assert.strictEqual(v("contrato").fecha,"2026-12-30");
  /* La fecha que el portal copió al crear (día de la apertura) no cuenta como manual. */
  var x=pasoPorRef(r.item,"partidas");x.paso.dueDate="2026-11-09";
  assert.strictEqual(LF.fechaDePaso(x.paso,x.etapa,x.i,ctx).fecha,"2026-11-04");
  /* Una fecha compromiso puesta a mano sí manda. */
  x.paso.dueDate="2026-11-02";
  var m=LF.fechaDePaso(x.paso,x.etapa,x.i,ctx);
  assert.strictEqual(m.fecha,"2026-11-02");assert.strictEqual(m.manual,true);
  assert.strictEqual(m.calculada.fecha,"2026-11-04");
});

prueba("Fecha simulada 5/11/2026: apertura 'Vence en 4 días' (ámbar), hoy marcado en el calendario",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),hoy="2026-11-05T09:00",p=preparar(r,hoy);
  var ap=p.ag.items.filter(function(it){return it.tipo==="evento"&&it.evento.codigo==="APERTURA";})[0];
  assert.deepStrictEqual([ap.estado.clase,ap.estado.texto],["semana","Vence en 4 días"]);
  var m=LF.mes(2026,11,p.ag,hoy),cinco=null;
  m.semanas.forEach(function(s){s.forEach(function(d){if(d.hoy)cinco=d.dia;});});
  assert.strictEqual(cinco,"2026-11-05");
  assert.strictEqual(m.semanas[0][0].dia,"2026-10-26","empieza en lunes");
  var s=LF.loQueSigue(p.ag,3);
  assert.strictEqual(s.mostrar[0].estado.clase,"atrasado","lo atrasado va primero");
  assert.ok(s.mostrar.every(function(it,i,a){return i===0||a[i-1].estado.clase==="atrasado"||it.estado.clase!=="atrasado";}));
  /* Los 40 apartados vencen juntos el 4 nov: un solo renglón agrupado. */
  var grupo=p.ag.items.filter(function(it){return it.tipo==="pasos"&&it.fecha==="2026-11-04"&&it.etapaIndice===3&&!it.listo;})[0];
  assert.ok(grupo.pasos.length>=40,"agrupados: "+grupo.pasos.length);
  assert.ok(/^\d+ pasos de Preparación de propuesta$/.test(grupo.titulo),grupo.titulo);
  assert.strictEqual(grupo.estado.texto,"Atrasado 1 día");
});

prueba("Estados con su palabra",function(){
  var h="2026-11-05T09:00";
  assert.strictEqual(LF.estadoFecha("2026-11-02",h).texto,"Atrasado 3 días");
  assert.strictEqual(LF.estadoFecha("2026-11-05",h).texto,"Vence hoy");
  assert.strictEqual(LF.estadoFecha("2026-11-06",h).texto,"Vence mañana");
  assert.strictEqual(LF.estadoFecha("2026-11-08",h).clase,"pronto");
  assert.strictEqual(LF.estadoFecha("2026-11-12",h).clase,"semana");
  assert.strictEqual(LF.estadoFecha("2026-11-13",h).texto,"Faltan 8 días");
  assert.strictEqual(LF.estadoFecha("2026-11-13",h,{aproximada:true}).texto,"Faltan 8 días · Aproximada");
  assert.strictEqual(LF.estadoFecha("2026-11-02",h,{listo:true}).texto,"Listo");
  assert.strictEqual(LF.estadoFecha("2026-11-05T08:00",h,{evento:true}).texto,"Ya pasó");
  assert.strictEqual(LF.estadoFecha("2026-11-05T10:00",h,{evento:true}).texto,"Es hoy");
  assert.strictEqual(LF.estadoFecha("",h,{porDefinir:true}).texto,"Por definir");
  assert.strictEqual(LF.textoHoy("2026-12-18"),"Hoy es viernes 18 de diciembre de 2026");
});

prueba("Línea de tiempo: 6 tramos proporcionales, puntos en orden y hoy",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),p=preparar(r,"2026-11-05T09:00");
  var lt=LF.lineaDeTiempo(r.item,p.eventos,p.ctx,"2026-11-05T09:00");
  assert.strictEqual(lt.tramos.length,6);
  var suma=lt.tramos.reduce(function(s,t){return s+t.ancho;},0);
  assert.ok(Math.abs(suma-100)<0.01);
  assert.ok(lt.tramos.every(function(t){return t.ancho>=5;}),"ningún tramo desaparece");
  for(var i=1;i<lt.puntos.length;i++)assert.ok(lt.puntos[i].pct>=lt.puntos[i-1].pct);
  assert.ok(lt.hoyPct>0&&lt.hoyPct<100);
  assert.strictEqual(lt.tramos[3].estado,"actual","5 nov está en Preparación de propuesta");
  var ap=lt.puntos.filter(function(x){return x.evento.codigo==="APERTURA";})[0];
  var b4=lt.tramos.slice(0,4).reduce(function(s,t){return s+t.ancho;},0);
  assert.ok(Math.abs(ap.pct-b4)<0.01,"la apertura cierra la etapa 4");
  /* Sin fechas: tramos iguales. */
  var lt2=LF.lineaDeTiempo(r.item,[],LF.contexto([],{}),"2026-11-05");
  assert.strictEqual(lt2.proporcional,false);
  assert.ok(lt2.tramos.every(function(t){return Math.abs(t.ancho-100/6)<0.01;}));
});

prueba("Licitación sin Excel: usa junta y apertura del encabezado",function(){
  var e=LF.eventosDeEncabezado({juntaAt:"2027-01-12T10:00",aperturaAt:"2027-01-26T09:00"});
  var ctx=LF.contexto(e,{});
  assert.strictEqual(ctx.limite.fecha,"2027-01-08");
  assert.strictEqual(ctx.apertura.fecha,"2027-01-26T09:00");
});

prueba("Fase 3: resumen de agenda chico, estable y con los documentos que faltan",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),p=preparar(r,"2026-11-05T09:00");
  var res=LF.resumenAgenda(r.item,p.ag);
  assert.strictEqual(res.docsTotal,42,"40 apartados + 2 sin apartado");
  assert.strictEqual(res.docsFaltan,42);assert.strictEqual(res.deExcel,true);
  assert.ok(JSON.stringify(res).length<20000,"tamaño "+JSON.stringify(res).length);
  assert.ok(res.items.every(function(x){return x.t==="e"||x.n>=1;}));
  /* No depende de "hoy": el mismo resumen con otro día. */
  var p2=preparar(r,"2026-12-22T09:00");
  assert.strictEqual(JSON.stringify(LF.resumenAgenda(r.item,p2.ag)),JSON.stringify(res));
  /* Al marcar un apartado, falta uno menos. */
  r.item.stages[3].steps.filter(function(x){return x.origenRef==="TE-03";})[0].done=true;
  assert.strictEqual(LF.resumenAgenda(r.item,preparar(r,"2026-11-05T09:00").ag).docsFaltan,41);
});

prueba("Fase 3: Esta semana con fecha 5/11/2026 y próxima fecha clave",async function(){
  var r=await leer("T-129_plantilla_1.3.xlsx"),hoy="2026-11-05T09:00",p=preparar(r,hoy);
  var ag=LF.agendaDeResumen(LF.resumenAgenda(r.item,p.ag),hoy,{licId:"lic-x"});
  assert.ok(ag.items.every(function(x){return x.licId==="lic-x";}));
  var sem=LF.estaSemana(ag.items,hoy);
  assert.strictEqual(sem[0].estado.clase,"atrasado");
  var titulos=sem.map(function(x){return x.titulo;});
  assert.ok(titulos.indexOf("Apertura de proposiciones")>=0,"apertura (9 nov) dentro de 7 días");
  assert.ok(titulos.indexOf("Subir o entregar la propuesta en tiempo")>=0);
  assert.ok(titulos.indexOf("Ronda de descuentos (OSD)")<0,"OSD (7 dic) fuera");
  var ia=sem.findIndex(function(x){return x.estado.clase!=="atrasado";});
  assert.ok(sem.slice(ia).every(function(x){return x.estado.clase!=="atrasado";}),"atrasado primero");
  var px=LF.proximaFecha(ag.items);
  assert.strictEqual(px.evento.codigo,"APERTURA");assert.strictEqual(px.estado.texto,"Vence en 4 días");
  assert.strictEqual(LF.numeroCorto("LA-50-GYR-050GYR003-T-129-2026"),"T-129");
});

(async function(){
  for(var i=0;i<cola.length;i++){
    try{await cola[i][1]();pasadas++;console.log("  ✓ "+cola[i][0]);}
    catch(e){fallas++;console.log("  ✗ "+cola[i][0]+"\n      "+(e&&e.stack||e).split("\n").slice(0,3).join("\n      "));}
  }
  console.log("\n"+pasadas+" pasaron, "+fallas+" fallaron");process.exit(fallas?1:0);
})();
