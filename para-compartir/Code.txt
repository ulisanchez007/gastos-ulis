// Code.gs - Mis Gastos v4 (Coches + roles + fotos a Drive)
// Reemplaza al Code.gs v3 en el mismo proyecto de Apps Script (misma hoja,
// misma clave, mismo despliegue: crear una versión nueva del despliegue).
const CLAVE = "CAMBIA_ESTA_CLAVE"; // MISMA que en gastos-v4-live.html

function doPost(e){
  try{
    const data = JSON.parse(e.postData.contents);
    if(data.clave !== CLAVE) return json({ok:false, error:"clave incorrecta"});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if(data.accion === "subir") return subir(ss, data);
    if(data.accion === "bajar") return bajar(ss);
    if(data.accion === "foto") return subirFoto(ss, data);
    return json({ok:false, error:"accion desconocida"});
  }catch(err){ return json({ok:false, error: err.toString()}); }
}
function doGet(){ return ContentService.createTextOutput("Mis Gastos API OK"); }

function json(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function getOrCreate(name, headers){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); sh.appendRow(headers); }
  return sh;
}
function upsertRows(sh, headers, rows, toFila){
  const vals = sh.getDataRange().getValues();
  const idxById = {};
  for(let i=1;i<vals.length;i++){ idxById[String(vals[i][0])] = i+1; }
  rows.forEach(r=>{
    const fila = toFila(r);
    const key = String(r.id);
    if(idxById[key]){
      const f = idxById[key];
      const actExistente = Number(sh.getRange(f, headers.length).getValue()||0);
      if(Number(r.actualizado||0) >= actExistente) sh.getRange(f,1,1,headers.length).setValues([fila]);
    } else {
      sh.appendRow(fila);
      idxById[key] = sh.getLastRow();
    }
  });
  return idxById;
}
function subir(ss, data){
  // --- GASTOS ---
  const shG = getOrCreate("Gastos", ["id","fecha","tipo","sub","monto","pago","banco","desc","quien","desc2","actualizado"]);
  const idxById = upsertRows(shG, ["id","fecha","tipo","sub","monto","pago","banco","desc","quien","desc2","actualizado"], (data.gastos||[]), g=>[
    g.id, "'" + (g.fecha||""), g.tipo||"", g.sub||"", Number(g.monto||0), g.pago||"", g.banco||"", g.desc||"", g.quien||"", g.desc2||"", Number(g.actualizado||0)
  ]);
  // --- BORRADOS (gastos eliminados en la app, no deben revivir al bajar) ---
  const aBorrar=(data.borrados||[]).map(id=>idxById[String(id)]).filter(Boolean).sort((a,b)=>b-a);
  aBorrar.forEach(f=>shG.deleteRow(f));
  // --- COCHES ---
  const shCo = getOrCreate("Coches", ["id","apodo","modelo","anio","kmActual","avisoKm","actualizado"]);
  upsertRows(shCo, ["id","apodo","modelo","anio","kmActual","avisoKm","actualizado"], (data.coches||[]), c=>[
    c.id, c.apodo||"", c.modelo||"", c.anio||"", Number(c.kmActual||0), Number(c.avisoKm||1000), Number(c.actualizado||0)
  ]);
  // --- CARGAS ---
  const shCa = getOrCreate("Cargas", ["id","cocheId","fecha","litros","precioL","total","km","tipo","pago","banco","fotoUrl","fotoNombre","gastoId","actualizado"]);
  const idxCa = upsertRows(shCa, ["id","cocheId","fecha","litros","precioL","total","km","tipo","pago","banco","fotoUrl","fotoNombre","gastoId","actualizado"], (data.cargas||[]), c=>[
    c.id, c.cocheId||"", "'" + (c.fecha||""), Number(c.litros||0), Number(c.precioL||0), Number(c.total||0), Number(c.km||0), c.tipo||"", c.pago||"", c.banco||"", c.fotoUrl||"", c.foto||"", c.gastoId||"", Number(c.actualizado||0)
  ]);
  const aBorrarCa=(data.borradosCargas||[]).map(id=>idxCa[String(id)]).filter(Boolean).sort((a,b)=>b-a);
  aBorrarCa.forEach(f=>shCa.deleteRow(f));
  // --- MANT (plan de mantenimiento) ---
  const shM = getOrCreate("Mant", ["id","cocheId","item","ultimoFecha","ultimoKm","intervaloKm","actualizado"]);
  const idxM = upsertRows(shM, ["id","cocheId","item","ultimoFecha","ultimoKm","intervaloKm","actualizado"], (data.mant||[]), m=>[
    m.id, m.cocheId||"", m.item||"", "'" + (m.ultimoFecha||""), (m.ultimoKm===""||m.ultimoKm==null?"":Number(m.ultimoKm)), (m.intervaloKm===""||m.intervaloKm==null?"":Number(m.intervaloKm)), Number(m.actualizado||0)
  ]);
  const aBorrarM=(data.borradosMant||[]).map(id=>idxM[String(id)]).filter(Boolean).sort((a,b)=>b-a);
  aBorrarM.forEach(f=>shM.deleteRow(f));
  // --- PROGRAMADOS ---
  const shP = getOrCreate("Programados", ["id","fecha","descripcion","monto","tipo","sub","pago","banco","frecuencia","estado","actualizado","diaSemana","diaMes"]);
  const idxP = upsertRows(shP, ["id","fecha","descripcion","monto","tipo","sub","pago","banco","frecuencia","estado","actualizado","diaSemana","diaMes"], (data.programados||[]), p=>[
    p.id, "'" + (p.fecha||""), p.descripcion||"", Number(p.monto||0), p.tipo||"", p.sub||"", p.pago||"", p.banco||"", p.frecuencia||"", p.estado||"pendiente", Number(p.actualizado||0), (p.diaSemana==null?"":p.diaSemana), (p.diaMes==null?"":p.diaMes)
  ]);
  const aBorrarP=(data.borradosProg||[]).map(id=>idxP[String(id)]).filter(Boolean).sort((a,b)=>b-a);
  aBorrarP.forEach(f=>shP.deleteRow(f));
  // --- BORRADOS (registro de ids eliminados, para que no revivan en otros equipos) ---
  const shB = getOrCreate("Borrados", ["id","tipo","fecha"]);
  const valsB = shB.getDataRange().getValues();
  const yaB = {};
  for(let i=1;i<valsB.length;i++){ yaB[String(valsB[i][0])+"|"+valsB[i][1]] = true; }
  const hoyB = new Date();
  const fechaB = hoyB.getFullYear()+"-"+String(hoyB.getMonth()+1).padStart(2,"0")+"-"+String(hoyB.getDate()).padStart(2,"0");
  const regBorrado=(id,tipo)=>{ const k=String(id)+"|"+tipo; if(!yaB[k]){ shB.appendRow([String(id),tipo,fechaB]); yaB[k]=true; } };
  (data.borrados||[]).forEach(id=>regBorrado(id,"gasto"));
  (data.borradosProg||[]).forEach(id=>regBorrado(id,"programado"));
  (data.borradosCargas||[]).forEach(id=>regBorrado(id,"carga"));
  (data.borradosMant||[]).forEach(id=>regBorrado(id,"mant"));
  // --- CARTERA (una sola fila de datos, fila 2) ---
  const shC = getOrCreate("Cartera", ["efectivo","tarjetas","debitos","actualizado"]);
  const c = data.cartera||{};
  const filaC = [Number(c.efectivo||0), JSON.stringify(c.tarjetas||[]), JSON.stringify(c.debitos||[]), Number(c.actualizado||Date.now())];
  if(shC.getLastRow() < 2) shC.appendRow(filaC);
  else {
    const actExistente = Number(shC.getRange(2,4).getValue()||0);
    if(filaC[3] >= actExistente) shC.getRange(2,1,1,4).setValues([filaC]);
  }
  return json({ok:true});
}
function fmtFecha(v){ if(v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); return String(v||'').slice(0,10); }
function leerTabla(nombre, headers){
  const sh = getOrCreate(nombre, headers);
  const vals = sh.getDataRange().getValues();
  const out = [];
  const vistos = {};
  for(let i=1;i<vals.length;i++){
    const r = vals[i];
    if(!r[0]) continue;
    if(vistos[String(r[0])]) continue;
    vistos[String(r[0])] = true;
    out.push(r);
  }
  return out;
}
function bajar(ss){
  const gastos = leerTabla("Gastos", ["id","fecha","tipo","sub","monto","pago","banco","desc","quien","desc2","actualizado"])
    .filter(r=>r[0]||r[4])
    .map(r=>({id:r[0], fecha:fmtFecha(r[1]), tipo:r[2], sub:r[3], monto:Number(r[4]||0), pago:r[5], banco:r[6], desc:r[7], quien:r[8], desc2:r[9], actualizado:Number(r[10]||0)}));
  const coches = leerTabla("Coches", ["id","apodo","modelo","anio","kmActual","avisoKm","actualizado"])
    .map(r=>({id:r[0], apodo:r[1], modelo:r[2], anio:r[3], kmActual:Number(r[4]||0), avisoKm:Number(r[5]||1000), actualizado:Number(r[6]||0)}));
  const cargas = leerTabla("Cargas", ["id","cocheId","fecha","litros","precioL","total","km","tipo","pago","banco","fotoUrl","fotoNombre","gastoId","actualizado"])
    .map(r=>({id:r[0], cocheId:r[1], fecha:fmtFecha(r[2]), litros:Number(r[3]||0), precioL:Number(r[4]||0), total:Number(r[5]||0), km:Number(r[6]||0), tipo:r[7], pago:r[8], banco:r[9], fotoUrl:r[10], foto:r[11], gastoId:r[12], fotoPendiente:false, actualizado:Number(r[13]||0)}));
  const mant = leerTabla("Mant", ["id","cocheId","item","ultimoFecha","ultimoKm","intervaloKm","actualizado"])
    .map(r=>({id:r[0], cocheId:r[1], item:r[2], ultimoFecha:fmtFecha(r[3]), ultimoKm:(r[4]===""||r[4]==null?"":Number(r[4])), intervaloKm:(r[5]===""||r[5]==null?"":Number(r[5])), actualizado:Number(r[6]||0)}));
  const programados = leerTabla("Programados", ["id","fecha","descripcion","monto","tipo","sub","pago","banco","frecuencia","estado","actualizado","diaSemana","diaMes"])
    .map(r=>({id:r[0], fecha:fmtFecha(r[1]), descripcion:r[2], monto:Number(r[3]||0), tipo:r[4], sub:r[5], pago:r[6], banco:r[7], frecuencia:r[8], estado:r[9], actualizado:Number(r[10]||0), diaSemana:r[11], diaMes:r[12]}));
  const borr = leerTabla("Borrados", ["id","tipo","fecha"]);
  const borrados = [], borradosProg = [], borradosCargas = [], borradosMant = [];
  borr.forEach(r=>{
    if(r[1]==="programado") borradosProg.push(String(r[0]));
    else if(r[1]==="carga") borradosCargas.push(String(r[0]));
    else if(r[1]==="mant") borradosMant.push(String(r[0]));
    else borrados.push(String(r[0]));
  });
  const shC = getOrCreate("Cartera", ["efectivo","tarjetas","debitos","actualizado"]);
  let cartera = {efectivo:0, tarjetas:[], debitos:[], actualizado:0};
  if(shC.getLastRow() >= 2){
    const r = shC.getRange(2,1,1,4).getValues()[0];
    try{ cartera = {efectivo:Number(r[0]||0), tarjetas:JSON.parse(r[1]||"[]"), debitos:JSON.parse(r[2]||"[]"), actualizado:Number(r[3]||0)}; }catch(e){}
  }
  return json({ok:true, gastos, coches, cargas, mant, cartera, programados, borrados, borradosProg, borradosCargas, borradosMant});
}
function subirFoto(ss, data){
  // data: {clave, nombre, tipo, base64} -> guarda en Drive y devuelve la URL.
  // La carpeta "Mis Gastos - Fotos" vive en el Drive del dueño de la hoja.
  // El archivo queda compartido con enlace (cualquiera con el enlace puede verlo)
  // para que Lu pueda abrirlo y leer el ticket.
  if(!data.base64) return json({ok:false, error:"sin foto"});
  const blob = Utilities.newBlob(Utilities.base64Decode(data.base64), data.tipo||"image/jpeg", data.nombre||"foto.jpg");
  const folders = DriveApp.getFoldersByName("Mis Gastos - Fotos");
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder("Mis Gastos - Fotos");
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return json({ok:true, url:file.getUrl(), id:file.getId()});
}
