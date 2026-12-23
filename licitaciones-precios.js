/* Fase 5 Licitaciones: partidas, precios con IVA y archivo de carga masiva.
   Módulo sin DOM ni Firestore (probado en pruebas/prueba-precios.js).
   - Las partidas salen de datosExcel (hoja "partidas", un renglón por
     sede, SIN precios). Aquí se juntan por partida y se suma la cantidad.
   - Los precios viven en preciosLicitaciones/{id} (solo Supervisor y
     Administrador): {tasaIva, partidas:{"12":{precioUnitario,...}}}.
   - llenarCargaMasiva es la misma lógica de codigo/cargaMasiva.ts (ya
     probada con la T-129), en JavaScript para el navegador; recibe
     ExcelJS como parámetro (en el navegador es window.ExcelJS). */
(function(root,factory){
  var api=factory();
  if(typeof module!=="undefined"&&module.exports)module.exports=api;
  root.LicitacionesPrecios=api;
})(typeof window!=="undefined"?window:globalThis,function(){
"use strict";

var DECIMALES_PU=6;          /* Compras MX acepta hasta 6 decimales */
var MAX_TOTAL=1e12;          /* 14 posiciones con 2 decimales */

function r2(x){return Math.round((x+Number.EPSILON)*100)/100;}
function rPU(x){return Math.round(x*1e6)/1e6;}
function num(v){
  if(typeof v==="number")return isFinite(v)?v:NaN;
  if(v==null||v==="")return NaN;
  var s=String(v).trim().replace(/\s|\$|MXN/gi,"");
  if(!s)return NaN;
  /* "1,234.56" (México) y "1234.56"; una sola coma sin punto con 1-2
     decimales ("1234,5") también se acepta como decimal. */
  if(/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s))s=s.replace(/,/g,"");
  else if(/^-?\d+,\d{1,2}$/.test(s))s=s.replace(",",".");
  if(!/^-?\d+(\.\d+)?$/.test(s))return NaN;
  return Number(s);
}
/* Precio capturado: número > 0 con hasta 6 decimales. "" = sin precio. */
function leerPrecio(texto){
  var s=String(texto==null?"":texto).trim();
  if(!s)return {vacio:true,valor:null,error:""};
  var n=num(s);
  if(!isFinite(n))return {vacio:false,valor:null,error:"Escribe solo el número, por ejemplo 237500 o 237,500.00"};
  if(n<=0)return {vacio:false,valor:null,error:"El precio debe ser mayor que cero"};
  var dec=(String(s).split(".")[1]||"").replace(/[^0-9]/g,"");
  if(dec.length>DECIMALES_PU)return {vacio:false,valor:null,error:"Compras MX acepta máximo 6 decimales"};
  return {vacio:false,valor:rPU(n),error:""};
}
/* Tasa en % ("8", "16", "8%") -> 0.08. */
function leerTasa(texto){
  var s=String(texto==null?"":texto).replace("%","").trim();
  var n=num(s);
  if(!isFinite(n)||n<0||n>50)return null;
  return Math.round(n*10000)/1000000;
}
function tasaEnPorcentaje(t){
  if(typeof t!=="number"||!isFinite(t))return "";
  return String(Math.round(t*1000000)/10000);
}

function cantidadRenglon(f){
  var v=[f.Cant_fija,f.Cant_max,f.Cant_min].filter(function(x){return typeof x==="number"&&isFinite(x);})[0];
  return v==null?0:v;
}
/* Renglones por sede -> una partida con su cantidad total. */
function partidasDeFilas(filas){
  var por={},orden=[];
  (filas||[]).forEach(function(f){
    if(f==null||f.Partida==null||f.Partida==="")return;
    var n=Number(f.Partida);if(!isFinite(n))return;
    var k=String(n);
    if(!por[k]){
      por[k]={partida:n,nombre:String(f.Nombre_partida||"").trim(),descripcion:String(f.Descripcion||"").trim(),
        unidad:String(f.Unidad||"").trim(),cucop:String(f.Clave_CUCoP||"").trim(),
        cuadroBasico:String(f.Clave_cuadro_basico||"").trim(),participamos:false,
        requiereInstalacion:false,registroSanitario:String(f.Registro_sanitario||"").trim(),
        sedes:[],cantidad:0};
      orden.push(k);
    }
    var p=por[k],c=cantidadRenglon(f);
    p.sedes.push({renglon:f.Renglon==null?"":f.Renglon,sede:String(f.Sede||"").trim(),cantidad:c});
    p.cantidad=Math.round((p.cantidad+c)*1e6)/1e6;
    if(f.Participamos===true)p.participamos=true;
    if(f.Requiere_instalacion===true)p.requiereInstalacion=true;
    if(!p.nombre&&f.Nombre_partida)p.nombre=String(f.Nombre_partida).trim();
  });
  return orden.map(function(k){return por[k];}).sort(function(a,b){return a.partida-b.partida;});
}
function resumenPartidas(lista){
  var renglones=0,part=0;
  lista.forEach(function(p){renglones+=p.sedes.length;if(p.participamos)part++;});
  return {partidas:lista.length,renglones:renglones,participamos:part};
}

/* Mismo cálculo que la carga masiva. */
function calcular(precioUnitario,cantidad,tasaIva,otrosTasa){
  var pu=rPU(precioUnitario),subtotal=r2(pu*cantidad),iva=r2(subtotal*(tasaIva||0)),
    otros=r2(subtotal*(otrosTasa||0));
  return {precioUnitario:pu,subtotal:subtotal,iva:iva,otros:otros,total:r2(subtotal+iva+otros)};
}
/* Precio guardado de una partida (o null). */
function precioDe(precios,partida){
  var m=precios&&precios.partidas,e=m&&m[String(partida)];
  var v=e&&typeof e.precioUnitario==="number"?e.precioUnitario:null;
  return v!=null&&v>0?v:null;
}
/* Filas para la tabla y totales. precioDeFn(partida) -> número o null. */
function tabla(lista,precioDeFn,tasaIva){
  var filas=[],tot={subtotal:0,iva:0,total:0,conPrecio:0,participamos:0,participamosConPrecio:0,
    fueraDeParticipamos:0};
  lista.forEach(function(p){
    var pu=precioDeFn(p.partida),c=pu!=null?calcular(pu,p.cantidad,tasaIva):null;
    if(p.participamos)tot.participamos++;
    if(c){
      tot.conPrecio++;if(p.participamos)tot.participamosConPrecio++;else tot.fueraDeParticipamos++;
      tot.subtotal=r2(tot.subtotal+c.subtotal);tot.iva=r2(tot.iva+c.iva);tot.total=r2(tot.total+c.total);
      if(c.total>=MAX_TOTAL)c.excede=true;
    }
    filas.push({partida:p,calculo:c});
  });
  return {filas:filas,totales:tot};
}
/* Ofertas para la carga masiva: partidas con precio. */
function ofertas(lista,precioDeFn){
  var r=[];
  lista.forEach(function(p){var pu=precioDeFn(p.partida);if(pu!=null)r.push({partida:p.partida,precioUnitario:pu});});
  return r;
}
/* Nuevo mapa de partidas para guardar: aplica cambios sobre lo guardado.
   cambios = {"12": 237500 | null}. null quita el precio. */
function aplicarCambios(guardado,cambios,actor,ahora){
  var m={};
  Object.keys(guardado||{}).forEach(function(k){m[k]=Object.assign({},guardado[k]);});
  var n=0;
  Object.keys(cambios||{}).forEach(function(k){
    var v=cambios[k],antes=m[k]&&typeof m[k].precioUnitario==="number"?m[k].precioUnitario:null;
    if(v==null){if(m[k]){delete m[k];n++;}return;}
    if(antes===v)return;
    m[k]={precioUnitario:v,origen:"portal",actualizadoEn:ahora||"",actualizadoPor:String(actor||"")};
    n++;
  });
  return {partidas:m,cambiadas:n};
}

function dinero(n){
  if(typeof n!=="number"||!isFinite(n))return "";
  var neg=n<0;n=Math.abs(n);
  var s=n.toFixed(2).split("."),ent=s[0].replace(/\B(?=(\d{3})+(?!\d))/g,",");
  return (neg?"-":"")+"$"+ent+"."+s[1];
}
function precioTexto(n){
  if(typeof n!=="number"||!isFinite(n))return "";
  var s=String(rPU(n)),p=s.split("."),ent=p[0].replace(/\B(?=(\d{3})+(?!\d))/g,",");
  var dec=(p[1]||"");if(dec.length<2)dec=(dec+"00").slice(0,2);
  return ent+"."+dec;
}
function cantidadTexto(n){
  if(typeof n!=="number"||!isFinite(n))return "";
  return String(n).replace(/\B(?=(\d{3})+(?!\d))/g,",");
}

/* ---------- Carga masiva de Compras MX (port de cargaMasiva.ts) ---------- */
var COLS={numero:"NUMERO",cucop:"CLAVE CUCOP",cantidad:"CANTIDAD",
  precio:"PRECIO UNITARIO SIN IMPUESTOS",subtotal:"SUBTOTAL",iva:"IVA",
  otros:"OTROS IMPUESTOS",total:"MONTO TOTAL DE LA OFERTA"};
function norm(v){
  return String(v==null?"":v).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/\s+/g," ").trim().toUpperCase();
}
function valor(cell){
  var v=cell.value;
  if(v&&typeof v==="object"&&"result" in v)return v.result;
  if(v&&typeof v==="object"&&Array.isArray(v.richText))return v.richText.map(function(t){return t.text;}).join("");
  return v;
}
async function llenarCargaMasiva(ExcelJS,archivo,listaOfertas,opc){
  var wb=new ExcelJS.Workbook();
  await wb.xlsx.load(archivo);
  var ws=null,filaHdr=0,col={};
  for(var si=0;si<wb.worksheets.length&&!ws;si++){
    var s=wb.worksheets[si];
    for(var r=1;r<=Math.min(40,s.rowCount);r++){
      var vals=s.getRow(r).values,textos=[];
      for(var i=0;i<vals.length;i++)textos[i]=norm(vals[i]);
      if(textos.indexOf(COLS.precio)>=0){
        ws=s;filaHdr=r;
        Object.keys(COLS).forEach(function(k){
          var j=textos.indexOf(COLS[k]);
          if(j<1)throw new Error("No encontré la columna “"+COLS[k]+"” en la hoja “"+s.name+"”.");
          col[k]=j;
        });
        break;
      }
    }
  }
  if(!ws)throw new Error("Este archivo no parece la carga masiva de Compras MX (no tiene la columna “PRECIO UNITARIO SIN IMPUESTOS”). Descárgalo de Compras MX, en la parte económica de la proposición.");
  var porPartida={};(listaOfertas||[]).forEach(function(o){porPartida[o.partida]=o;});
  var portal={};((opc&&opc.partidasPortal)||[]).forEach(function(p){portal[p.partida]=p;});
  var tasa=opc&&typeof opc.tasaIva==="number"?opc.tasaIva:0;
  var otrosTasa=opc&&opc.otrosImpuestos||0;
  var rep={hoja:ws.name,partidasEnArchivo:0,llenadas:[],ofertasNoEncontradas:[],avisos:[],
    totalSinIva:0,totalIva:0,totalConIva:0};
  var vistas={};
  for(var rr=filaHdr+1;rr<=ws.rowCount;rr++){
    var row=ws.getRow(rr);
    var n=Number(valor(row.getCell(col.numero)));
    if(!isFinite(n)||n<=0)continue;
    rep.partidasEnArchivo++;vistas[n]=true;
    var cantidad=Number(valor(row.getCell(col.cantidad)));
    var cucop=String(valor(row.getCell(col.cucop))==null?"":valor(row.getCell(col.cucop))).trim();
    var cols5=[col.precio,col.subtotal,col.iva,col.otros,col.total];
    var o=porPartida[n];
    if(!o){cols5.forEach(function(c){row.getCell(c).value=null;});continue;}
    var p=portal[n];
    if(p&&p.cantidad!==cantidad)
      rep.avisos.push("La partida "+n+" dice cantidad "+cantidadTexto(cantidad)+" en Compras MX y "
        +cantidadTexto(p.cantidad)+" en el portal. Los montos se calcularon con la de Compras MX.");
    if(p&&p.claveCucop&&p.claveCucop!==cucop)
      rep.avisos.push("La partida "+n+" tiene clave CUCoP "+cucop+" en Compras MX y "+p.claveCucop+" en el portal.");
    if(!(o.precioUnitario>0))rep.avisos.push("La partida "+n+" no tiene precio.");
    var c=calcular(o.precioUnitario,cantidad,tasa,otrosTasa);
    if(c.total>=MAX_TOTAL)rep.avisos.push("La partida "+n+": el total pasa de 14 posiciones; Compras MX no lo acepta.");
    [c.precioUnitario,c.subtotal,c.iva,c.otros,c.total].forEach(function(v,i){
      var cell=row.getCell(cols5[i]);cell.value=v;cell.numFmt="0.00####";
    });
    rep.llenadas.push({partida:n,cantidad:cantidad,precioUnitario:c.precioUnitario,subtotal:c.subtotal,
      iva:c.iva,total:c.total});
    rep.totalSinIva=r2(rep.totalSinIva+c.subtotal);rep.totalIva=r2(rep.totalIva+c.iva);
    rep.totalConIva=r2(rep.totalConIva+c.total);
  }
  rep.ofertasNoEncontradas=(listaOfertas||[]).map(function(o){return o.partida;})
    .filter(function(x){return !vistas[x];});
  if(rep.ofertasNoEncontradas.length)
    rep.avisos.push(rep.ofertasNoEncontradas.length===1
      ?"La partida "+rep.ofertasNoEncontradas[0]+" no está en el archivo de Compras MX; no se llenó."
      :"Las partidas "+rep.ofertasNoEncontradas.join(", ")+" no están en el archivo de Compras MX; no se llenaron.");
  var buffer=await wb.xlsx.writeBuffer();
  return {buffer:buffer,reporte:rep};
}
function nombreArchivoSalida(numeroCorto){
  var base=String(numeroCorto||"").replace(/[^A-Za-z0-9-]/g,"");
  return "Carga_masiva"+(base?"_"+base:"")+".xlsx";
}

return {DECIMALES_PU:DECIMALES_PU,r2:r2,num:num,leerPrecio:leerPrecio,leerTasa:leerTasa,
  tasaEnPorcentaje:tasaEnPorcentaje,cantidadRenglon:cantidadRenglon,partidasDeFilas:partidasDeFilas,
  resumenPartidas:resumenPartidas,calcular:calcular,precioDe:precioDe,tabla:tabla,ofertas:ofertas,
  aplicarCambios:aplicarCambios,dinero:dinero,precioTexto:precioTexto,cantidadTexto:cantidadTexto,
  llenarCargaMasiva:llenarCargaMasiva,nombreArchivoSalida:nombreArchivoSalida};
});
