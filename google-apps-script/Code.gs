/*************************************************************************
 *  LEIDY MADRID STUDIO — Conector para Google Sheets + Google Calendar
 *  Pega TODO este código en: Google Sheet → Extensiones → Apps Script.
 *  Luego: Implementar → Nueva implementación → "Aplicación web".
 *  Guía completa en CONEXION-GOOGLE.txt
 *************************************************************************/

var MESES = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO',
             'JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'];

/* Texto del abono para la descripción del evento: monto, método y fecha en que abonó. */
function abonoTexto(a){
  if(!a.abono) return 'NO HA ABONADO';
  var t = '' + (a.abonoValor||0);
  if(a.abonoTipo)  t += ' (' + a.abonoTipo + ')';
  if(a.abonoFecha) t += ' · abonó el ' + a.abonoFecha;
  return t;
}

/* ---- Entrada de datos (envíos desde el programa) ---- */
function doPost(e){
  var cb = e && e.parameter && e.parameter.callback;
  try{
    var data = JSON.parse(e.postData.contents);
    var res;
    if(data.action === 'service')             res = guardarServicio(data.record);
    else if(data.action === 'appointment')    res = crearCita(data.record);
    else if(data.action === 'updateAppointment') res = actualizarCita(data.record);
    else if(data.action === 'deleteAppointment') res = borrarCita(data.record);
    else if(data.action === 'batch')          res = guardarLote(data.records);
    else if(data.action === 'rebuild')        res = reconstruir(data.records, data.gastos);
    else if(data.action === 'gastosSync')     res = guardarGastos(data.gastos);
    else                                      res = {ok:false, error:'accion desconocida'};
    return responder(res, cb);
  }catch(err){
    return responder({ok:false, error:String(err)}, cb);
  }
}

/* ---- Lectura: prueba de conexión y traer datos (JSONP) ---- */
function doGet(e){
  var cb = e && e.parameter && e.parameter.callback;
  var action = e && e.parameter && e.parameter.action;
  if(action === 'pull') return responder(leerServicios(), cb);
  if(action === 'calendar') return responder(leerCitas(), cb);
  if(action === 'gastos') return responder(leerGastos(), cb);
  if(action === 'diag') return responder({ok:true, diag: PropertiesService.getScriptProperties().getProperty('lastRebuild')||'(sin datos)', diagGastos: PropertiesService.getScriptProperties().getProperty('lastGastos')||'(sin datos)'}, cb);
  return responder({ok:true, service:'Leidy Madrid Studio', version:'gastos-bloques-v5', time:new Date().toISOString(), pong:true}, cb);
}

/* Lee las citas (eventos) ya existentes en el Google Calendar, para no perderlas.
   Desde 90 días atrás hasta ~1.5 años adelante. */
function leerCitas(){
  var cal = CalendarApp.getDefaultCalendar();
  var hoy = new Date();
  var desde = new Date(hoy.getTime() - 90*86400000);
  var hasta = new Date(hoy.getTime() + 540*86400000);
  var evs = cal.getEvents(desde, hasta);
  var tz = Session.getScriptTimeZone();
  var out = [];
  for(var i=0;i<evs.length;i++){
    var ev = evs[i];
    if(ev.isAllDayEvent()) continue;
    var ini = ev.getStartTime();
    var titulo = ev.getTitle() || '';
    var desc = ev.getDescription() || '';
    var nombre = titulo, servicio = '';
    var g = titulo.indexOf(' — '); if(g < 0) g = titulo.indexOf(' - ');
    if(g >= 0){ nombre = titulo.substring(0,g).trim(); servicio = titulo.substring(g+3).trim(); }
    var mTel = desc.match(/Tel:\s*([^\n\r]*)/i);
    var mTra = desc.match(/Trabajadora:\s*([^\n\r]*)/i);
    var mNota = desc.match(/Nota:\s*([^\n\r]*)/i);
    var colorId = '';
    try { colorId = ev.getColor(); } catch(err) {}
    out.push({
      id: 'gcal-' + ev.getId(),
      nombre: nombre,
      telefono: (mTel && mTel[1] ? mTel[1].trim() : ''),
      fecha: Utilities.formatDate(ini, tz, 'yyyy-MM-dd'),
      hora: Utilities.formatDate(ini, tz, 'HH:mm'),
      servicio: servicio,
      trabajadora: (mTra && mTra[1] ? mTra[1].trim() : ''),
      nota: (mNota && mNota[1] ? mNota[1].trim() : ''),
      colorId: colorId
    });
  }
  return {ok:true, citas: out};
}

/* Devuelve TODO el histórico de servicios de las hojas de los meses.
   - Arrastra la fecha hacia abajo (en el Excel la fecha solo está en la 1ª fila del día).
   - Da un id estable por posición a las filas antiguas (sin id en la columna A),
     para no perder servicios repetidos al importar. */
function leerServicios(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var out = [];
  MESES.forEach(function(m){
    var sh = ss.getSheetByName(m); if(!sh) return;
    var max = sh.getMaxRows(); if(max < 8) return;
    var vals = sh.getRange(8,1,max-7,13).getValues(); // A..M desde la fila 8
    var lastDate = '';
    for(var i=0;i<vals.length;i++){
      var r = vals[i];
      var d = fmtFecha(r[2]); if(d) lastDate = d;
      var cliente = r[4];
      if(cliente === '' || cliente == null) continue; // fila sin cliente
      var id = (r[0] !== '' && r[0] != null) ? String(r[0]) : ('x-' + m + '-' + (8 + i));
      out.push({
        id: id,
        date: lastDate,
        cedula: (r[3]==null?'':r[3]), cliente: cliente, celular: (r[5]==null?'':r[5]),
        servicio: (r[6]==null?'':String(r[6]).trim()), tipo: (r[7]==null?'':String(r[7]).trim()),
        valor: Number(r[8])||0, abono: Number(r[9])||0, aCobrar: Number(r[10])||0,
        quienRealiza: (r[11]==null?'':String(r[11]).trim())
      });
    }
  });
  return {ok:true, servicios: out};
}
function fmtFecha(v){
  if(v == null || v === '') return '';
  // Objeto fecha (duck typing: robusto en cualquier runtime de Apps Script)
  if(typeof v === 'object' && typeof v.getFullYear === 'function'){
    try { return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd'); } catch(e){}
  }
  var s = String(v).trim();
  var m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);   // 2025-04-01 / 2025/4/1
  if(m) return m[1] + '-' + ('0'+m[2]).slice(-2) + '-' + ('0'+m[3]).slice(-2);
  m = s.match(/(\d{1,2})[\/](\d{1,2})[\/](\d{4})/);         // 01/04/2025 (dd/mm/aaaa)
  if(m) return m[3] + '-' + ('0'+m[2]).slice(-2) + '-' + ('0'+m[1]).slice(-2);
  return '';
}

/* Lee los gastos de los bloques de cada mes (FIJOS: Q/S/T · VARIABLES: V/X/Y · filas 8-36). */
function leerGastos(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var out = [];
  MESES.forEach(function(mn){
    var sh = ss.getSheetByName(mn); if(!sh) return;
    var vals = sh.getRange(8, 1, 29, 25).getValues(); // filas 8-36, columnas A-Y
    for(var i=0;i<vals.length;i++){
      var fN = vals[i][16], fV = vals[i][18], fF = vals[i][19]; // Q(17), S(19), T(20)
      if(fN !== '' && fN != null) out.push({ fecha:(fmtFecha(fF)||''), nombre:String(fN), valor:Number(fV)||0, metodo:'', tipo:'fijo', nota:'' });
      var vN = vals[i][21], vV = vals[i][23], vF = vals[i][24]; // V(22), X(24), Y(25)
      if(vN !== '' && vN != null) out.push({ fecha:(fmtFecha(vF)||''), nombre:String(vN), valor:Number(vV)||0, metodo:'', tipo:'variable', nota:'' });
    }
  });
  return {ok:true, gastos: out};
}

function responder(obj, cb){
  var json = JSON.stringify(obj);
  if(cb) return ContentService.createTextOutput(cb + '(' + json + ')')
                              .setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ---- Hoja del mes según la fecha (YYYY-MM-DD) ---- */
function hojaDelMes(fechaISO){
  var d = new Date(fechaISO + 'T00:00:00');
  var nombre = MESES[d.getMonth()];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(nombre);
  if(!sh){ sh = ss.insertSheet(nombre); encabezado(sh); }
  return sh;
}

/* Crea los encabezados si la hoja es nueva (coincide con tu formato) */
function encabezado(sh){
  sh.getRange('C6').setValue('PAGOS CLIENTE');
  var h = ['FECHA','CEDULA','CLIENTE','CELULAR','SERVICIO','TIPO TRANSFERENCIA',
           'VALOR X SERVICIO','VALOR ABONO','VALOR A COBRAR A CLIENTE',
           'QUIEN REALIZA EL SERVICIO','VALOR CORRESPONDIENTE  (50%)'];
  sh.getRange(7,3,1,h.length).setValues([h]);
}

/* Primera fila libre dentro de la tabla (mira la columna E = CLIENTE) */
function filaLibre(sh){
  var max = sh.getMaxRows();
  if(max < 8) return 8;
  var col = sh.getRange(8,5,max-7,1).getValues(); // E8:E(max)
  var ultima = 7;
  for(var i=0;i<col.length;i++){ if(col[i][0] !== '' && col[i][0] !== null) ultima = 8+i; }
  return ultima + 1;
}

/* Evita duplicados: guardamos el id en la columna A de esa hoja */
function yaExiste(sh, id){
  var max = sh.getMaxRows();
  if(max < 8) return false;
  var col = sh.getRange(8,1,max-7,1).getValues(); // A8:A(max)
  for(var i=0;i<col.length;i++){ if(col[i][0] === id) return true; }
  return false;
}

function guardarServicio(r){
  var sh = hojaDelMes(r.date);
  if(yaExiste(sh, r.id)) return {ok:true, dup:true};
  var fila = filaLibre(sh);
  sh.getRange(fila,1).setValue(r.id);                 // A = id (control interno)
  sh.getRange(fila,3,1,11).setValues([[
    r.date, r.cedula||'', r.cliente||'', r.celular||'', r.servicio||'',
    r.tipo||'', Number(r.valor)||0, Number(r.abono)||0, Number(r.aCobrar)||0,
    r.quienRealiza||'', Number(r.valorCorresp)||0
  ]]);
  return {ok:true, fila:fila};
}

/* Crea el evento en Google Calendar con su color:
   7 = Peacock (azul, sin abono) · 4 = Flamingo (Leidy) · 3 = Grape (Valentina) */
function crearCita(a){
  var cal = CalendarApp.getDefaultCalendar();
  var ini = new Date(a.fecha + 'T' + (a.hora || '09:00') + ':00');
  var fin = a.horaFin ? new Date(a.fecha + 'T' + a.horaFin + ':00') : new Date(ini.getTime() + 60*60*1000);
  if(fin <= ini) fin = new Date(ini.getTime() + 60*60*1000); // 1 hora
  var titulo = (a.nombre||'Cita') + ' — ' + (a.servicio||'');
  var desc = 'Tel: ' + (a.telefono||'') +
             '\nTrabajadora: ' + (a.trabajadora||'') +
             '\nAbono: ' + abonoTexto(a) +
             (a.nota ? '\nNota: ' + a.nota : '') +
             '\nAgendado en Leidy Madrid Studio';
  var ev = cal.createEvent(titulo, ini, fin, {description: desc});
  var color = a.colorId ? String(a.colorId)
            : (a.color === 'flamingo') ? '4'
            : (a.color === 'grape')    ? '3'
            : '7'; // peacock / sin abono
  ev.setColor(color);
  // Marca el evento con el ID de la cita para poder encontrarlo luego al editar/borrar (emparejamiento exacto).
  if(a.id){ try{ ev.setTag('lmsId', String(a.id)); }catch(e){} }
  return {ok:true, eventId: ev.getId()};
}

/* Busca el evento de una cita en el Calendar. Prioridad:
   1) eventId exacto (citas traídas de Google).
   2) Tag 'lmsId' (ID de la cita) alrededor de la fecha/hora de búsqueda.
   3) Nombre anterior alrededor de la fecha/hora de búsqueda.
   searchFecha/searchHora deben ser la fecha/hora ANTERIOR al editar, para encontrar
   el evento aunque se haya movido de día. */
function buscarEventoCita(a, searchFecha, searchHora){
  var cal = CalendarApp.getDefaultCalendar();
  var eid = a.eventId || '';
  if(eid){ try{ var one = cal.getEventById(eid); if(one) return one; }catch(err){} }
  if(!searchFecha) return null;
  var ini = new Date(searchFecha + 'T' + (searchHora || '09:00') + ':00');
  if(isNaN(ini.getTime())) return null;
  var w0 = new Date(ini.getTime() - 180*60000);
  var w1 = new Date(ini.getTime() + 180*60000);
  var cand = cal.getEvents(w0, w1);
  var lmsId = a.lmsId || a.id || '';
  if(lmsId){
    for(var i=0;i<cand.length;i++){
      try{ if(String(cand[i].getTag('lmsId')) === String(lmsId)) return cand[i]; }catch(e){}
    }
  }
  var match = (a.oldNombre || a.nombre || '').trim().toLowerCase();
  if(match){
    for(var k=0;k<cand.length;k++){
      var t = (cand[k].getTitle()||'').toLowerCase();
      if(t.indexOf(match) === 0) return cand[k];
    }
  }
  return null;
}

/* Actualiza un evento YA creado en el Calendar (no crea uno nuevo): mueve fecha/hora,
   cambia título, descripción y color. Busca el evento por su ID alrededor de la
   fecha ANTERIOR (a.oldFecha/a.oldHora), así funciona aunque se cambie el día. */
function actualizarCita(a){
  var ev = buscarEventoCita(a, a.oldFecha || a.fecha, a.oldHora || a.hora);
  if(!ev) return {ok:true, updated:0};
  // Mover fecha/hora al nuevo valor
  if(a.fecha){
    try{
      var ini = new Date(a.fecha + 'T' + (a.hora || '09:00') + ':00');
      var fin = a.horaFin ? new Date(a.fecha + 'T' + a.horaFin + ':00') : new Date(ini.getTime() + 60*60*1000);
      if(fin <= ini) fin = new Date(ini.getTime() + 60*60*1000);
      if(!isNaN(ini.getTime())) ev.setTime(ini, fin);
    }catch(e){}
  }
  ev.setTitle((a.nombre||'Cita') + ' — ' + (a.servicio||''));
  var desc = 'Tel: ' + (a.telefono||'') +
             '\nTrabajadora: ' + (a.trabajadora||'') +
             '\nAbono: ' + abonoTexto(a) +
             (a.nota ? '\nNota: ' + a.nota : '') +
             '\nAgendado en Leidy Madrid Studio';
  ev.setDescription(desc);
  var color = a.colorId ? String(a.colorId)
            : (a.color === 'flamingo') ? '4'
            : (a.color === 'grape')    ? '3'
            : '7';
  try{ ev.setColor(color); }catch(e){}
  var lmsId = a.lmsId || a.id || '';
  if(lmsId){ try{ ev.setTag('lmsId', String(lmsId)); }catch(e){} }
  return {ok:true, updated:1};
}

/* Borra el evento del Calendar cuando se elimina la cita en la app. */
function borrarCita(a){
  var ev = buscarEventoCita(a, a.fecha, a.hora);
  if(!ev) return {ok:true, deleted:0};
  try{ ev.deleteEvent(); }catch(e){ return {ok:false, error:String(e)}; }
  return {ok:true, deleted:1};
}

/* Reconstruye por completo las hojas de los meses desde los datos del programa:
   borra el área de datos (fila 8 en adelante) y reescribe TODO ordenado por fecha.
   Así la hoja refleja ediciones y eliminaciones, y queda limpia y ordenada.
   El programa es la fuente de verdad (tiene todo el histórico que se trajo de aquí). */
function reconstruir(records, gastos){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // Diagnóstico: guarda cuántos servicios y gastos llegaron en esta subida.
  try{ PropertiesService.getScriptProperties().setProperty('lastRebuild', JSON.stringify({
    t:new Date().toISOString(), records:(records||[]).length, gastos:(gastos||[]).length
  })); }catch(e){}
  var byMonth = {};
  (records||[]).forEach(function(r){
    if(!r.date) return;
    var d = new Date(r.date + 'T00:00:00'); if(isNaN(d.getTime())) return;
    var mn = MESES[d.getMonth()];
    (byMonth[mn] = byMonth[mn] || []).push(r);
  });
  var meses = Object.keys(byMonth), total = 0;
  for(var i=0;i<meses.length;i++){
    var mn = meses[i];
    var rows = byMonth[mn].sort(function(a,b){
      var c = String(a.date).localeCompare(String(b.date));
      return c !== 0 ? c : String(a.id||'').localeCompare(String(b.id||''));
    });
    var sh = ss.getSheetByName(mn);
    if(!sh){ sh = ss.insertSheet(mn); encabezado(sh); }
    var max = sh.getMaxRows();
    if(max >= 8) sh.getRange(8,1,max-7,13).clearContent();
    var out = rows.map(function(r){
      return [ r.id||'', '', r.date, r.cedula||'', r.cliente||'', r.celular||'', r.servicio||'',
               r.tipo||'', Number(r.valor)||0, Number(r.abono)||0, Number(r.aCobrar)||0,
               r.quienRealiza||'', Number(r.valorCorresp)||0 ];
    });
    if(out.length){ sh.getRange(8,1,out.length,13).setValues(out); total += out.length; }
  }
  if(gastos) guardarGastos(gastos);  // escribe los gastos en los bloques del mes
  // Limpieza: elimina la pestaña suelta "GASTOS" de versiones anteriores (si existe).
  var oldG = ss.getSheetByName('GASTOS'); if(oldG) ss.deleteSheet(oldG);
  return {ok:true, meses:meses.length, total:total};
}
/* Escribe SOLO los gastos en los bloques de cada mes (FIJOS: Q/S/T · VARIABLES: V/X/Y · filas 8-36).
   No toca la fila 37 (TOTAL) ni la VISTA GENERAL. Se usa con action 'gastosSync' (envío pequeño). */
function guardarGastos(gastos){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  try{ PropertiesService.getScriptProperties().setProperty('lastGastos', JSON.stringify({ t:new Date().toISOString(), recibidos:(gastos||[]).length })); }catch(e){}
  if(!gastos) return {ok:true, escritos:0};
  var gMes = {};
  gastos.forEach(function(g){
    if(!g.fecha) return;
    var gd = new Date(g.fecha + 'T00:00:00'); if(isNaN(gd.getTime())) return;
    var gm = MESES[gd.getMonth()];
    var tp = (g.tipo === 'fijo') ? 'fijo' : 'variable';
    gMes[gm] = gMes[gm] || {fijo:[], variable:[]};
    gMes[gm][tp].push(g);
  });
  var n = 0, ms = Object.keys(gMes);
  ms.forEach(function(gm){
    var gsh = ss.getSheetByName(gm);
    if(!gsh){ gsh = ss.insertSheet(gm); encabezado(gsh); }
    escribirBloqueGasto(gsh, gMes[gm].fijo,     17, 19, 20); // Q,S,T
    escribirBloqueGasto(gsh, gMes[gm].variable, 22, 24, 25); // V,X,Y
    n += gMes[gm].fijo.length + gMes[gm].variable.length;
  });
  try{ PropertiesService.getScriptProperties().setProperty('lastGastos', JSON.stringify({ t:new Date().toISOString(), recibidos:(gastos||[]).length, escritos:n, meses:ms })); }catch(e){}
  return {ok:true, escritos:n, meses:ms};
}
/* Escribe un bloque de gastos (filas 8-36) en las columnas dadas, limpiando antes esas celdas.
   No toca la fila 37 (TOTAL) ni otras columnas. */
function escribirBloqueGasto(sh, items, cNombre, cValor, cFecha){
  var FIRST = 8, N = 29; // filas 8..36 (la 37 es TOTAL, no se toca)
  var val = [], fec = [];
  for(var i=0;i<N;i++){
    var g = items[i];
    // NOMBRE está en celda combinada (Q:R / V:W) -> se escribe celda por celda en la esquina (permitido)
    sh.getRange(FIRST+i, cNombre).setValue(g ? (g.nombre||'') : '');
    val.push([ g ? (Number(g.valor)||0) : '' ]);
    fec.push([ (g && g.fecha) ? g.fecha : '' ]);
  }
  // VALOR y FECHA no están combinadas -> se escriben en bloque
  sh.getRange(FIRST, cValor, N, 1).setValues(val);
  sh.getRange(FIRST, cFecha, N, 1).setValues(fec);
}

function guardarLote(items){
  var n = 0;
  (items||[]).forEach(function(it){
    try{
      if(it.action === 'service')          guardarServicio(it.record);
      else if(it.action === 'appointment') crearCita(it.record);
      n++;
    }catch(err){}
  });
  return {ok:true, procesados:n};
}
