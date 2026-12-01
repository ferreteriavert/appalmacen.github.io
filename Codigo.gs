/**
 * Almacén Vert — base de datos en Google Sheets
 * Pega este código en Extensiones → Apps Script de la hoja de cálculo
 * y publícalo como "Aplicación web" (Ejecutar como: yo · Acceso: cualquier usuario).
 *
 * Cambia CLAVE por una palabra secreta y pon LA MISMA en index.html.
 */
const CLAVE = 'cambia-esta-clave';

const HOJA_PROD = 'productos';
const HOJA_CAT = 'catalogo';
const HOJA_META = 'meta';
const COLS = ['ean', 'nombre', 'ref', 'ubic', 'estado', 'por', 'ts', 'fCarrito', 'fPedido', 'hist'];

function doGet(e) { return responder(e, (e && e.parameter) || {}); }
function doPost(e) {
  let datos = {};
  try { datos = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json({ ok: false, error: 'JSON no válido' }); }
  return responder(e, datos);
}

function responder(e, p) {
  if (p.clave !== CLAVE) return json({ ok: false, error: 'Clave incorrecta' });
  try {
    switch (p.accion) {
      case 'listar': return json({ ok: true, productos: listar(), meta: leerMeta() });
      case 'guardar': return json({ ok: true, producto: guardar(p.producto) });
      case 'borrar': borrar(String(p.ean)); return json({ ok: true });
      case 'buscar': return json({ ok: true, coincidencias: buscar(String(p.ean || '')) });
      case 'catalogo': return json({ ok: true, n: cargarCatalogo(p) });
      default: return json({ ok: false, error: 'Acción desconocida' });
    }
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hoja(nombre, cabecera) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre);
    if (cabecera) h.getRange(1, 1, 1, cabecera.length).setValues([cabecera]);
    h.setFrozenRows(1);
    h.getRange('A:C').setNumberFormat('@'); // EAN y referencias como texto
  }
  return h;
}

/* ---------- productos ---------- */
function listar() {
  const h = hoja(HOJA_PROD, COLS);
  const n = h.getLastRow() - 1;
  if (n < 1) return [];
  return h.getRange(2, 1, n, COLS.length).getValues()
    .filter(f => f[0] !== '')
    .map(filaAObjeto);
}

function filaAObjeto(f) {
  const o = {};
  COLS.forEach((c, i) => { o[c] = f[i]; });
  o.ean = String(o.ean);
  ['ts', 'fCarrito', 'fPedido'].forEach(k => { o[k] = o[k] === '' ? null : Number(o[k]); });
  try { o.hist = o.hist ? JSON.parse(o.hist) : []; } catch (e) { o.hist = []; }
  return o;
}

function filaDe(h, ean) {
  if (h.getLastRow() < 2) return 0;
  const r = h.getRange(2, 1, h.getLastRow() - 1, 1).createTextFinder(ean).matchEntireCell(true).findNext();
  return r ? r.getRow() : 0;
}

function guardar(prod) {
  if (!prod || !/^\d{6,14}$/.test(String(prod.ean))) throw new Error('EAN no válido');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = hoja(HOJA_PROD, COLS);
    const ean = String(prod.ean);
    const fila = COLS.map(c => {
      const v = prod[c];
      if (c === 'hist') return JSON.stringify(Array.isArray(v) ? v.slice(0, 8) : []);
      if (v === null || v === undefined) return '';
      return typeof v === 'string' ? v.slice(0, 300) : v;
    });
    const r = filaDe(h, ean);
    if (r) h.getRange(r, 1, 1, COLS.length).setValues([fila]);
    else h.appendRow(fila);
    return filaAObjeto(fila);
  } finally { lock.releaseLock(); }
}

function borrar(ean) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = hoja(HOJA_PROD, COLS);
    const r = filaDe(h, ean);
    if (r) h.deleteRow(r);
  } finally { lock.releaseLock(); }
}

/* ---------- catálogo Ehlis (EAN → referencia) ---------- */
function buscar(ean) {
  ean = ean.replace(/\D/g, '');
  if (ean.length < 6) return [];
  const h = hoja(HOJA_CAT, ['ean', 'ref', 'descripcion', 'envase']);
  if (h.getLastRow() < 2) return [];
  const variantes = [ean, ean.padStart(13, '0'), ean.replace(/^0+/, '')];
  const res = [];
  const vistos = {};
  variantes.forEach(v => {
    h.getRange(2, 1, h.getLastRow() - 1, 1).createTextFinder(v).matchEntireCell(true).findAll().forEach(c => {
      const f = h.getRange(c.getRow(), 1, 1, 4).getValues()[0];
      const k = String(f[1]);
      if (!vistos[k]) { vistos[k] = 1; res.push([String(f[1]), String(f[2]), String(f[3])]); }
    });
  });
  return res;
}

// La app manda el catálogo en partes: {parte, total, filas:[[ean,ref,desc,env],...]}
function cargarCatalogo(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const h = hoja(HOJA_CAT, ['ean', 'ref', 'descripcion', 'envase']);
    if (Number(p.parte) === 0 && h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 4).clearContent();
    const filas = (p.filas || []).map(f => [String(f[0]), String(f[1]), String(f[2] || '').slice(0, 80), String(f[3] || '')]);
    if (filas.length) h.getRange(h.getLastRow() + 1, 1, filas.length, 4).setValues(filas);
    const n = h.getLastRow() - 1;
    if (Number(p.parte) === Number(p.total) - 1) {
      guardarMeta({ catN: n, catTs: Date.now(), catPor: String(p.por || '').slice(0, 40) });
    }
    return n;
  } finally { lock.releaseLock(); }
}

function leerMeta() {
  const h = hoja(HOJA_META, ['clave', 'valor']);
  const o = {};
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 2).getValues().forEach(f => { o[f[0]] = f[1]; });
  return o;
}
function guardarMeta(cambios) {
  const h = hoja(HOJA_META, ['clave', 'valor']);
  const actual = leerMeta();
  Object.assign(actual, cambios);
  const filas = Object.keys(actual).map(k => [k, actual[k]]);
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 2).clearContent();
  if (filas.length) h.getRange(2, 1, filas.length, 2).setValues(filas);
}
