/**
 * PANEL PALADINO · script de Google (proyecto independiente en tu Drive)
 *
 * Hace cuatro cosas, siempre como Diego (dueño de los archivos):
 *  1. Sincroniza el espacio DP (app /dp/) con este Sheet, legible: una pestaña por tema.
 *  2. Lee y guarda las tareas de "Agenda Paladino — Datos" (la misma planilla de la app Agenda).
 *  3. Lee las obras y tareas del Sheet de Nuvó (solo lectura) y tu Google Calendar.
 *  4. Backup semanal (domingo a la noche) de los 4 Sheets en BACKUPS PALADINO/AAAA-MM-DD,
 *     conservando las últimas 8 semanas.
 *
 * Instalación (una sola vez):
 *  - script.new → pegar este archivo completo → Guardar (nombre: Panel Paladino).
 *  - Ejecutar  configurar   (acepta los permisos que pide Google).
 *  - Implementar → Nueva implementación → Tipo: Aplicación web
 *      Ejecutar como: Yo · Quién tiene acceso: Cualquier persona → Implementar.
 *  - Ejecutar  linkDeConfiguracion  y abrir en el celular el link que aparece en el registro.
 */

var IDS = {
  DP:       '1oVy9SYI3F4wxnLMmDhnUDXDCEx-OKwKmrQK55n-g7i8', // DP · Panel Paladino (carpeta PANEL PALADINO)
  NUVO:     '1WGktEvHvjO5fClyWrXDIMaGuT85FIRWCEl9FhfRGVhI', // OBRAS NUVÓ · Respaldo y sincronización (solo lectura)
  AGENDA:   '1_sXA8z9BJZW0egtXzVEutk2_WO3q_nLAEcO4JcWtDBY', // Agenda Paladino — Datos
  FINANZAS: '1zWoJ_Z6E6mzyN7OQE64gQKvFKL1YbbOsM_e_5V_4PVo', // Finanzas Paladino — Datos
  BACKUPS:  '1bHX32x58OgtkwKtfOPS_J0k5DvFJZtsu'             // carpeta BACKUPS PALADINO
};
var PANEL_URL = 'https://sdpala-lgtm.github.io/panel-paladino/';
var SEMANAS_BACKUP = 8;

/* ====================== Instalación ====================== */
function configurar() {
  var P = PropertiesService.getScriptProperties();
  if (!P.getProperty('TOKEN')) P.setProperty('TOKEN', Utilities.getUuid().replace(/-/g, ''));
  if (!P.getProperty('ROOT_DP')) {
    var ss = SpreadsheetApp.openById(IDS.DP);
    var padre = DriveApp.getFileById(ss.getId()).getParents();
    var base = padre.hasNext() ? padre.next() : DriveApp.getRootFolder();
    P.setProperty('ROOT_DP', sub_(base, 'DP · Comprobantes').getId());
  }
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupSemanal') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(23).create();
  // toca cada servicio una vez para que Google pida todos los permisos juntos
  SpreadsheetApp.openById(IDS.NUVO).getName();
  SpreadsheetApp.openById(IDS.AGENDA).getName();
  CalendarApp.getDefaultCalendar().getName();
  DriveApp.getFolderById(IDS.BACKUPS).getName();
  Logger.log('Listo. Ahora: Implementar → Nueva implementación (Aplicación web) y después ejecutá linkDeConfiguracion.');
}

function linkDeConfiguracion() {
  // getUrl() devuelve la dirección de prueba (/dev) cuando se ejecuta desde el editor: usar la de la implementación (/exec)
  var url = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
  if (!url) { Logger.log('Primero implementá el script como Aplicación web.'); return; }
  if (/\/dev$/.test(url)) Logger.log('Atención: esta es la dirección de prueba (/dev). Para conectar otro dispositivo usá Panel → ⚙ Ajustes → "Mostrar código QR".');
  var tok = PropertiesService.getScriptProperties().getProperty('TOKEN');
  var cfg = Utilities.base64EncodeWebSafe(JSON.stringify({ url: url, token: tok }));
  Logger.log('Abrí este link en cada dispositivo (una sola vez):\n' + PANEL_URL + '#cfg=' + cfg);
}

/* ====================== Entrada web ====================== */
function doGet() { return out_({ ok: true, msg: 'Panel Paladino activo' }); }

function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    if (b.app === 'panel' && b.action === 'pair') return out_(emparejar_(String(b.code || '')));
    var tok = PropertiesService.getScriptProperties().getProperty('TOKEN');
    if (!tok || b.token !== tok) return out_({ error: 'no autorizado' });
    if (b.app === 'panel' && b.action === 'pairStart') return out_(codigoNuevo_());
    if (b.upload) return out_(subirComprobante_(b.upload));
    if (b.ping) return out_({ ok: true, pres: [] });
    if (b.app === 'panel') {
      if (b.action === 'home') return out_(home_(b));
      if (b.action === 'agenda') return out_(guardarAgenda_(b.items || []));
      return out_({ error: 'acción desconocida' });
    }
    return out_(syncDP_(b));
  } catch (err) {
    return out_({ error: String(err && err.message || err) });
  }
}

/* ====================== Conectar un dispositivo con un código de 6 dígitos ====================== */
// La PC (ya conectada) pide un código; el celular lo escribe y recibe la clave. Vale 10 minutos y 5 intentos.
function codigoNuevo_() {
  var P = PropertiesService.getScriptProperties();
  var code = String(Math.floor(100000 + Math.random() * 900000));
  P.setProperties({ PAIR_CODE: code, PAIR_EXP: String(Date.now() + 10 * 6e4), PAIR_FAILS: '0' });
  return { ok: true, code: code };
}
function emparejar_(code) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var P = PropertiesService.getScriptProperties();
    var c = P.getProperty('PAIR_CODE'), exp = Number(P.getProperty('PAIR_EXP') || 0);
    if (!c || Date.now() > exp) return { error: 'código vencido: generá uno nuevo en la PC' };
    if (code !== c) {
      var f = Number(P.getProperty('PAIR_FAILS') || 0) + 1;
      if (f >= 5) { P.deleteProperty('PAIR_CODE'); return { error: 'demasiados intentos: generá un código nuevo' }; }
      P.setProperty('PAIR_FAILS', String(f));
      return { error: 'código incorrecto' };
    }
    P.deleteProperty('PAIR_CODE');
    return { ok: true, token: P.getProperty('TOKEN') };
  } finally { lock.releaseLock(); }
}

/* ====================== 1. Sincronización DP ====================== */
// Mismo formato que el Sheet de Nuvó: id | upd | sv | json | columnas legibles…
function syncDP_(b) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.openById(IDS.DP);
    var cols = b.cols || {};
    var since = Number(b.since) || 0;
    var sv = Date.now();
    var tabs = {};
    var tab = function (c) {
      if (!tabs[c]) tabs[c] = abrirTab_(ss, c, cols[c] || []);
      return tabs[c];
    };
    (b.changes || []).forEach(function (ch) {
      var t = tab(ch.c), i = t.idx[ch.id];
      if (i != null && Number(t.rows[i][1]) > Number(ch.upd)) return; // lo del servidor es más nuevo
      var fila = [ch.id, ch.upd, sv, ch.data == null ? '' : JSON.stringify(ch.data)];
      t.head.slice(4).forEach(function (h) {
        var v = ch.data == null ? (h === 'Eliminado' ? 'sí' : '') : (ch.flat || {})[h];
        fila.push(v == null ? '' : v);
      });
      if (i == null) { t.idx[ch.id] = t.rows.length; t.rows.push(fila); } else t.rows[i] = fila;
      t.dirty = true;
    });
    // pestañas existentes que no vinieron en este pedido: también hay que leerlas para devolver cambios
    ss.getSheets().forEach(function (sh) {
      var n = sh.getName();
      if (/^[a-z]+$/.test(n)) tab(n);
    });
    var recs = [];
    Object.keys(tabs).forEach(function (c) {
      var t = tabs[c];
      if (t.dirty) escribirTab_(t);
      t.rows.forEach(function (r) {
        if (Number(r[2]) > since) recs.push({ c: c, id: String(r[0]), upd: Number(r[1]), data: r[3] ? JSON.parse(r[3]) : null });
      });
    });
    return { ok: true, sv: sv, records: recs };
  } finally { lock.releaseLock(); }
}

function abrirTab_(ss, c, cols) {
  var sh = ss.getSheetByName(c) || ss.insertSheet(c);
  var head = ['id', 'upd', 'sv', 'json'].concat(cols);
  var vals = sh.getLastRow() ? sh.getDataRange().getValues() : [];
  if (vals.length) {
    var old = vals[0].map(String);
    cols.forEach(function (h) { if (old.indexOf(h) < 0) old.push(h); }); // columnas nuevas al final
    head = old;
  }
  var rows = vals.slice(1).map(function (r) {
    var o = head.map(function (_, j) { return r[j] == null ? '' : r[j]; });
    return o;
  });
  var idx = {};
  rows.forEach(function (r, i) { idx[String(r[0])] = i; });
  return { sh: sh, head: head, rows: rows, idx: idx, dirty: !vals.length };
}

function escribirTab_(t) {
  var all = [t.head].concat(t.rows.map(function (r) {
    while (r.length < t.head.length) r.push('');
    return r.slice(0, t.head.length);
  }));
  t.sh.clearContents();
  t.sh.getRange(1, 1, all.length, t.head.length).setValues(all);
  t.sh.getRange(1, 1, 1, t.head.length).setFontWeight('bold');
  t.sh.setFrozenRows(1);
  try { t.sh.hideColumns(1, 4); } catch (e) {}
}

/* ====================== 2 y 3. Inicio del panel ====================== */
function home_(b) {
  var res = { ok: true, ts: Date.now() };
  try { res.agenda = leerAgenda_(); } catch (e) { res.agendaErr = String(e); }
  try { res.nuvo = leerObras_(SpreadsheetApp.openById(IDS.NUVO)); } catch (e) { res.nuvoErr = String(e); }
  try { res.dp = leerObras_(SpreadsheetApp.openById(IDS.DP)); } catch (e) { res.dpErr = String(e); }
  try { res.cal = leerCalendario_(Number(b.dias) || 21); } catch (e) { res.calErr = String(e); }
  return res;
}

var AG_COLS = ['ID', 'Creada', 'Área', 'Carpeta', 'Tarea', 'Fecha', 'Hora', 'Estado', 'Hecha el', 'Nota', 'Aviso (min antes)', 'ID evento Calendar'];
var AG_KEYS = ['id', 'creada', 'area', 'carpeta', 'tarea', 'fecha', 'hora', 'estado', 'hecha', 'nota', 'aviso', 'evento'];

function hojaAgenda_() { return SpreadsheetApp.openById(IDS.AGENDA).getSheetByName('Tareas'); }

function leerAgenda_() {
  var sh = hojaAgenda_(), tz = Session.getScriptTimeZone();
  var v = sh.getDataRange().getValues(), head = v[0].map(String);
  var lim = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), tz, 'yyyy-MM-dd');
  var tareas = [];
  v.slice(1).forEach(function (r) {
    if (!r[0]) return;
    var o = {};
    AG_COLS.forEach(function (c, i) {
      var j = head.indexOf(c), x = j < 0 ? '' : r[j];
      if (x instanceof Date) x = Utilities.formatDate(x, tz, (c === 'Hora' ? 'HH:mm' : 'yyyy-MM-dd'));
      o[AG_KEYS[i]] = x == null ? '' : String(x);
    });
    if (o.estado === 'Hecha' && o.hecha && o.hecha < lim) return; // hechas hace más de 30 días no viajan
    tareas.push(o);
  });
  var carpetas = [];
  var shc = SpreadsheetApp.openById(IDS.AGENDA).getSheetByName('Carpetas');
  if (shc && shc.getLastRow() > 1) {
    var cv = shc.getDataRange().getValues(), ch = cv[0].map(String);
    cv.slice(1).forEach(function (r) {
      var o = {}; ch.forEach(function (h, j) { o[h] = r[j] == null ? '' : String(r[j]); });
      carpetas.push(o);
    });
  }
  return { tareas: tareas, carpetas: carpetas };
}

function guardarAgenda_(items) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sh = hojaAgenda_(), v = sh.getDataRange().getValues(), head = v[0].map(String);
    var col = {}; AG_COLS.forEach(function (c, i) { col[AG_KEYS[i]] = head.indexOf(c); });
    var fila = {}; v.slice(1).forEach(function (r, i) { if (r[0]) fila[String(r[0])] = i + 2; });
    var hechos = [];
    items.forEach(function (it) {
      if (!it || !it.id) return;
      if (it.borrar) {
        if (fila[it.id]) { sh.deleteRow(fila[it.id]); v = sh.getDataRange().getValues(); fila = {}; v.slice(1).forEach(function (r, i) { if (r[0]) fila[String(r[0])] = i + 2; }); }
        hechos.push(it.id); return;
      }
      var ev = it.evento || '';
      if (!ev && it.fecha && it.hora && it.aviso && it.estado !== 'Hecha') {
        try { ev = crearEvento_(it); } catch (e) {}
      }
      it.evento = ev;
      var r = fila[it.id];
      var vals = head.map(function (h, j) {
        var k = AG_KEYS[AG_COLS.indexOf(h)];
        if (k == null) return r ? v[r - 2][j] : '';
        return it[k] == null ? '' : it[k];
      });
      if (r) sh.getRange(r, 1, 1, head.length).setValues([vals]);
      else { sh.appendRow(vals); fila[it.id] = sh.getLastRow(); }
      hechos.push(it.id);
    });
    return { ok: true, hechos: hechos };
  } finally { lock.releaseLock(); }
}

function crearEvento_(it) {
  var p = it.fecha.split('-').map(Number), h = it.hora.split(':').map(Number);
  var ini = new Date(p[0], p[1] - 1, p[2], h[0], h[1] || 0);
  var ev = CalendarApp.getDefaultCalendar().createEvent(it.tarea, ini, new Date(ini.getTime() + 60 * 6e4), { description: (it.carpeta ? it.carpeta + ' · ' : '') + (it.nota || '') });
  ev.removeAllReminders();
  ev.addPopupReminder(Number(it.aviso) || 30);
  return ev.getId();
}

function leerObras_(ss) {
  var leer = function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
      .filter(function (r) { return r[0] && r[3]; })
      .map(function (r) { try { return JSON.parse(r[3]); } catch (e) { return null; } })
      .filter(Boolean);
  };
  var cli = {}; leer('clientes').forEach(function (c) { cli[c.id] = c.nombre; });
  var proy = leer('proyectos').map(function (p) {
    return { id: p.id, nombre: p.nombre, estado: p.estado, cliente: cli[p.clienteId] || '', entrega: p.entrega || '', drive: p.drive || '' };
  });
  var tareas = leer('tareas').filter(function (t) { return t.estado !== 'Completada'; }).map(function (t) {
    return { id: t.id, titulo: t.titulo, proyectoId: t.proyectoId, vence: t.vence || '', estado: t.estado, prioridad: t.prioridad || '' };
  });
  var visitas = leer('visitas').map(function (x) {
    return { id: x.id, titulo: x.titulo, proyectoId: x.proyectoId, fecha: x.fecha || '', hora: x.hora || '' };
  });
  return { proyectos: proy, tareas: tareas, visitas: visitas };
}

function leerCalendario_(dias) {
  var tz = Session.getScriptTimeZone(), ini = new Date(); ini.setHours(0, 0, 0, 0);
  var fin = new Date(ini.getTime() + dias * 864e5), out = [];
  var defId = CalendarApp.getDefaultCalendar().getId();
  CalendarApp.getAllCalendars().forEach(function (cal) {
    if (cal.isHidden && cal.isHidden()) return;
    var nom = cal.getId() === defId ? '' : cal.getName();
    cal.getEvents(ini, fin).forEach(function (ev) {
      var tod = ev.isAllDayEvent();
      out.push({
        id: ev.getId(), cal: nom, titulo: ev.getTitle(), todo: tod,
        fecha: Utilities.formatDate(ev.getStartTime(), tz, 'yyyy-MM-dd'),
        hora: tod ? '' : Utilities.formatDate(ev.getStartTime(), tz, 'HH:mm'),
        fin: tod ? '' : Utilities.formatDate(ev.getEndTime(), tz, 'HH:mm'),
        lugar: ev.getLocation() || ''
      });
    });
  });
  out.sort(function (a, b) { return (a.fecha + (a.hora || '00:00')).localeCompare(b.fecha + (b.hora || '00:00')); });
  return out;
}

/* ====================== Comprobantes DP ====================== */
function subirComprobante_(u) {
  if (!u || !u.data) return { ok: false, error: 'sin archivo' };
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var base = null;
    if (u.folderId) { try { base = DriveApp.getFolderById(u.folderId); } catch (e) { base = null; } }
    if (!base) {
      var root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('ROOT_DP'));
      base = sub_(root, limpiar_((u.cliente ? u.cliente + ' - ' : '') + (u.obra || 'Sin obra'), 80));
    }
    var carpeta = sub_(base, 'COMPROBANTES');
    var nombre = limpiar_(u.name || ('comprobante_' + Date.now()), 120);
    var bytes = Utilities.base64Decode(u.data);
    var it = carpeta.getFilesByName(nombre);
    while (it.hasNext()) {
      var f0 = it.next();
      if (f0.getSize() === bytes.length) return { ok: true, url: f0.getUrl(), id: f0.getId(), repetido: true };
      nombre = nombre.replace(/(\.\w+)?$/, '_' + (Date.now() % 100000) + '$1');
    }
    var f = carpeta.createFile(Utilities.newBlob(bytes, u.mime || 'application/octet-stream', nombre));
    f.setDescription([u.tipo, u.obra, u.cliente, u.concepto, u.proveedor, u.fecha, u.importe && (u.moneda + ' ' + u.importe)].filter(String).join(' · '));
    return { ok: true, url: f.getUrl(), id: f.getId(), carpeta: carpeta.getUrl() };
  } finally { lock.releaseLock(); }
}

/* ====================== 4. Backup semanal ====================== */
function backupSemanal() {
  var tz = Session.getScriptTimeZone();
  var raiz = DriveApp.getFolderById(IDS.BACKUPS);
  var hoy = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var dest = sub_(raiz, hoy);
  var archivos = [
    [SpreadsheetApp.openById(IDS.DP).getId(), 'DP · Panel Paladino'],
    [IDS.NUVO, 'OBRAS NUVÓ'],
    [IDS.AGENDA, 'Agenda Paladino'],
    [IDS.FINANZAS, 'Finanzas Paladino']
  ];
  var log = [];
  archivos.forEach(function (a) {
    try { DriveApp.getFileById(a[0]).makeCopy(hoy + ' · ' + a[1], dest); log.push('✔ ' + a[1]); }
    catch (e) { log.push('✘ ' + a[1] + ': ' + e); }
  });
  // conservar las últimas N semanas (solo carpetas con nombre AAAA-MM-DD)
  var limite = Utilities.formatDate(new Date(Date.now() - SEMANAS_BACKUP * 7 * 864e5), tz, 'yyyy-MM-dd');
  var it = raiz.getFolders();
  while (it.hasNext()) {
    var f = it.next(), n = f.getName();
    if (/^\d{4}-\d{2}-\d{2}$/.test(n) && n < limite) { f.setTrashed(true); log.push('🗑 ' + n); }
  }
  Logger.log(log.join('\n'));
  return log;
}

/* ====================== utilidades ====================== */
function sub_(padre, nombre) {
  var it = padre.getFoldersByName(nombre);
  return it.hasNext() ? it.next() : padre.createFolder(nombre);
}
function limpiar_(s, max) {
  return String(s).replace(/[\\\/:*?"<>|#%&{}$!'@+`=\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
