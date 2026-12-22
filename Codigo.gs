/**
 * Finanzas R&L — servidor (Google Apps Script).
 * La pantalla de la app vive en GitHub Pages y habla con este script por internet.
 * Los datos siguen en tu hoja «Finanzas R&L - datos» de Google Drive.
 *
 * PIN: la primera vez que se abre la app, pide crear un PIN de 6 dígitos.
 * Se guarda cifrado en Configuración del proyecto > Propiedades de la secuencia
 * de comandos (PIN_HASH). Para cambiarlo, borra PIN_HASH y abre la app de nuevo.
 */
const NOMBRE_HOJA = 'Finanzas R&L - datos';
const CARPETA_COPIAS = 'Finanzas R&L copias';

// La app de GitHub llama aquí. Cada pedido trae {fn, args}.
const API_ = {
  estado: function () { return estado(); },
  crearPin: function (a) { return crearPin(a[0]); },
  load: function (a) { return load(a[0]); },
  addRows: function (a) { return addRows(a[0], a[1]); },
  setKv: function (a) { return setKv(a[0], a[1], a[2]); },
  backupToDrive: function (a) { return backupToDrive(a[0]); }
};

function doPost(e) {
  let out;
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents || '{}');
    const fn = API_[body.fn];
    if (!fn) throw new Error('función desconocida');
    out = { ok: true, data: fn(body.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// El enlace viejo ya no muestra la primera versión: lleva a la app nueva.
// (Los datos y doPost no cambian; la hoja sigue siendo la misma.)
const URL_APP_NUEVA = 'https://neo3187088171-debug.github.io/finanzas-rl';

function doGet() {
  const html =
    '<!DOCTYPE html><html><head><base target="_top">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>body{font-family:sans-serif;text-align:center;padding:48px 20px;color:#222}' +
    'a{display:inline-block;margin-top:16px;padding:14px 22px;background:#1a73e8;color:#fff;' +
    'border-radius:10px;text-decoration:none;font-size:18px}</style></head><body>' +
    '<h2>Finanzas R&amp;L cambió de lugar</h2>' +
    '<p>Te llevamos a la app nueva…</p>' +
    '<a href="' + URL_APP_NUEVA + '" target="_top">Abrir la app nueva</a>' +
    '<script>window.top.location.replace(' + JSON.stringify(URL_APP_NUEVA) + ');</script>' +
    '</body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('Finanzas R&L')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Ejecuta esta función una vez desde el editor para crear la hoja y dar permisos. */
function configurar() {
  const ss = hoja_();
  Logger.log('Hoja de datos lista: ' + ss.getUrl());
}

// ---------- utilidades internas ----------
function hoja_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SS');
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* se creó otra */ }
  }
  const ss = SpreadsheetApp.create(NOMBRE_HOJA);
  const mov = ss.getSheets()[0];
  mov.setName('movimientos');
  mov.appendRow(['id', 'fecha', 'json']);
  mov.setFrozenRows(1);
  const aj = ss.insertSheet('ajustes');
  aj.appendRow(['clave', 'json']);
  aj.setFrozenRows(1);
  props.setProperty('SS', ss.getId());
  return ss;
}

function pinGuardado_() {
  return PropertiesService.getScriptProperties().getProperty('PIN_HASH');
}

function hash_(pin) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'finanzasRL:' + String(pin)));
}

function revisarPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('fallos') || 0);
  if (fallos >= 8) throw new Error('bloqueado');
  const h = pinGuardado_();
  if (!h) throw new Error('sinpin');
  if (hash_(pin) !== h) {
    cache.put('fallos', String(fallos + 1), 600);
    throw new Error('pin');
  }
}

function estado() {
  return { tienePin: !!pinGuardado_() };
}

function crearPin(pin) {
  return conBloqueo_(function () {
    if (pinGuardado_()) throw new Error('yaexiste');
    if (!/^\d{6}$/.test(String(pin))) throw new Error('El PIN debe tener exactamente 6 dígitos.');
    PropertiesService.getScriptProperties().setProperty('PIN_HASH', hash_(pin));
    hoja_();
    return true;
  });
}

function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- funciones que llama la app ----------
function load(pin) {
  revisarPin_(pin);
  const ss = hoja_();
  const mov = ss.getSheetByName('movimientos');
  const aj = ss.getSheetByName('ajustes');
  const rows = [];
  if (mov.getLastRow() > 1) {
    mov.getRange(2, 3, mov.getLastRow() - 1, 1).getValues().forEach(function (v) {
      if (v[0]) { try { rows.push(JSON.parse(v[0])); } catch (e) {} }
    });
  }
  const limits = {};
  let cfg = {};
  if (aj.getLastRow() > 1) {
    aj.getRange(2, 1, aj.getLastRow() - 1, 2).getValues().forEach(function (v) {
      let val = {};
      try { val = JSON.parse(v[1] || '{}'); } catch (e) {}
      const k = String(v[0]);
      if (k === 'cfg') cfg = val;
      else if (k.indexOf('limits:') === 0) limits[k.slice(7)] = val;
    });
  }
  return { rows: rows, limits: limits, cfg: cfg };
}

function addRows(pin, nuevos) {
  revisarPin_(pin);
  if (!Array.isArray(nuevos) || !nuevos.length) return 0;
  return conBloqueo_(function () {
    const mov = hoja_().getSheetByName('movimientos');
    const ids = {};
    if (mov.getLastRow() > 1) {
      mov.getRange(2, 1, mov.getLastRow() - 1, 1).getValues().forEach(function (v) { ids[v[0]] = true; });
    }
    const filas = [];
    nuevos.forEach(function (r) {
      if (!r || !r.id || ids[r.id]) return;
      ids[r.id] = true;
      filas.push([r.id, r.ts || '', JSON.stringify(r)]);
    });
    if (filas.length) mov.getRange(mov.getLastRow() + 1, 1, filas.length, 3).setValues(filas);
    return filas.length;
  });
}

function setKv(pin, clave, valor) {
  revisarPin_(pin);
  return conBloqueo_(function () {
    const aj = hoja_().getSheetByName('ajustes');
    const json = JSON.stringify(valor || {});
    if (aj.getLastRow() > 1) {
      const claves = aj.getRange(2, 1, aj.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < claves.length; i++) {
        if (String(claves[i][0]) === clave) { aj.getRange(i + 2, 2).setValue(json); return true; }
      }
    }
    aj.appendRow([clave, json]);
    return true;
  });
}

function backupToDrive(pin) {
  const data = load(pin);
  const carpetas = DriveApp.getFoldersByName(CARPETA_COPIAS);
  const carpeta = carpetas.hasNext() ? carpetas.next() : DriveApp.createFolder(CARPETA_COPIAS);
  const nombre = 'finanzas-rl-' + Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd_HHmm') + '.json';
  const archivo = carpeta.createFile(nombre, JSON.stringify({ app: 'finanzas_rl', version: 10, rows: data.rows, limits: data.limits, cfg: data.cfg }, null, 2), 'application/json');
  return archivo.getUrl();
}


