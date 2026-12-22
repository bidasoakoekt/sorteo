/**
 * EKT · ZDZ006 Sorteo — script de Google Apps Script
 *
 * Guarda en una hoja de cálculo de Drive las tiradas y los ajustes de la app de sorteo.
 *   ZDZ006. Sorteo/
 *     ZDZ006. Sorteo - Base de datos   (hojas "Tiradas" y "Ajustes")
 *
 * Aquí NO hay ninguna clave escrita. La crea instalar() y se guarda en las propiedades del script,
 * dentro de la cuenta de Google. Por eso este archivo puede estar en un repositorio público.
 *
 * Instalación (con la cuenta de Drive de la sociedad):
 *   1. script.google.com > Nuevo proyecto > pega este código > guarda con el nombre "EKT App Sorteo".
 *   2. Arriba, elige la función "instalar" y pulsa Ejecutar. Autoriza los permisos.
 *      En el registro de ejecución sale la CLAVE. Apúntala.
 *   3. Implementar > Nueva implementación > Tipo "Aplicación web":
 *        Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *      Copia la URL (termina en /exec).
 *   4. En la app, apartado "Guardar en Drive": pega la URL y la clave. Una sola vez por dispositivo.
 *
 * Otras funciones: verClave() la vuelve a mostrar; cambiarClave() crea otra y anula la anterior.
 * Si cambias el código: Implementar > Gestionar implementaciones > editar > Nueva versión (la URL no cambia).
 */

const CARPETA = 'ZDZ006. Sorteo';
const LIBRO = 'ZDZ006. Sorteo - Base de datos';
const CAB = ['Id', 'Fecha y hora', 'Sorteo', 'Números', 'Mínimo', 'Máximo', 'Excluidos', 'Permite repetir', 'Estado'];
// Formato de cada columna. Sin '@' (texto), Sheets convertiría "5-12" en una fecha y "12,45" en un decimal.
const FMT = ['@', 'dd/mm/yyyy hh:mm:ss', '@', '@', '0', '0', '@', '@', '@'];
const AJUSTES = ['sorteo', 'min', 'max', 'excl', 'per', 'rep', 't'];

// ---------- Instalación y clave ----------
function instalar() {
  const p = PropertiesService.getScriptProperties();
  const ss = libro();
  if (!p.getProperty('CLAVE')) p.setProperty('CLAVE', nuevaClave());
  console.log('Base de datos: ' + ss.getUrl());
  verClave();
}
function verClave() {
  console.log('CLAVE para la app: ' + PropertiesService.getScriptProperties().getProperty('CLAVE'));
}
function cambiarClave() {
  PropertiesService.getScriptProperties().setProperty('CLAVE', nuevaClave());
  verClave();
}
function nuevaClave() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 12).match(/.{4}/g).join('-');
}

// ---------- Entrada desde la app ----------
function doGet() {
  return salida({ ok: true, app: 'ZDZ006 Sorteo' }); // solo para comprobar que está activo; no enseña datos
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return salida({ ok: false, error: 'json' }); }
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
  if (!clave) return salida({ ok: false, error: 'sin_instalar' });
  if (!b || limpia(b.clave) !== limpia(clave)) return salida({ ok: false, error: 'clave' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return salida({ ok: false, error: 'ocupado' });
  try {
    const ss = libro(), hechas = [], malas = [];
    const ops = Array.isArray(b.ops) ? b.ops.slice(0, 100) : [];
    const ids = ops.length ? idsGuardados(ss) : null;
    ops.forEach(o => (aplicar(ss, o, ids) ? hechas : malas).push(o && o.id));
    SpreadsheetApp.flush();
    return salida({ ok: true, hechas: hechas, malas: malas, estado: estado(ss) });
  } catch (x) {
    return salida({ ok: false, error: String(x && x.message || x) });
  } finally {
    lock.releaseLock();
  }
}

// ---------- Escritura ----------
// Cada operación trae un id único: si la app la repite porque no le llegó la respuesta, no se duplica.
function aplicar(ss, o, ids) {
  if (!o || !esId(o.id)) return false;
  const h = ss.getSheetByName('Tiradas');
  if (o.op === 'anular') {
    const fila = ids[o.ref];
    if (fila) h.getRange(fila, CAB.length).setValue('Anulada');
    return true;
  }
  if (!esId(o.sorteo) || !entero(o.min) || !entero(o.max) || !esLista(o.excl)) return false;
  const t = Math.min(Number(o.t) || Date.now(), Date.now());
  if (o.op === 'tirada') {
    if (ids[o.id]) return true;
    if (!Array.isArray(o.nums) || !o.nums.length || o.nums.length > 1000 || !o.nums.every(entero)) return false;
    const fila = h.getLastRow() + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 200);
    h.getRange(fila, 1, 1, CAB.length).setNumberFormats([FMT])
      .setValues([[o.id, new Date(t), o.sorteo, o.nums.join(', '), o.min, o.max, o.excl, o.rep ? 'Sí' : 'No', 'Válida']]);
    ids[o.id] = fila;
    return true;
  }
  if (o.op === 'ajustes') {
    if (!entero(o.per)) return false;
    const a = leerAjustes(ss);
    if (a && Number(a.t) > t) return true; // ya hay unos ajustes más recientes de otro dispositivo
    const v = { sorteo: o.sorteo, min: o.min, max: o.max, excl: o.excl, per: o.per, rep: o.rep ? 'Sí' : 'No', t: t };
    ss.getSheetByName('Ajustes').getRange(2, 1, AJUSTES.length, 2).setNumberFormat('@')
      .setValues(AJUSTES.map(k => [k, String(v[k])]));
    return true;
  }
  return false;
}

// ---------- Lectura ----------
function idsGuardados(ss) {
  const h = ss.getSheetByName('Tiradas'), n = h.getLastRow() - 1, ids = Object.create(null);
  if (n > 0) h.getRange(2, 1, n, 1).getValues().forEach((f, i) => { if (f[0]) ids[f[0]] = i + 2; });
  return ids;
}
function leerAjustes(ss) {
  const h = ss.getSheetByName('Ajustes');
  if (h.getLastRow() < 2) return null;
  const a = {};
  h.getRange(2, 1, AJUSTES.length, 2).getValues().forEach(f => { a[f[0]] = String(f[1]); });
  return a.sorteo ? a : null;
}
function estado(ss) {
  const a = leerAjustes(ss);
  if (!a) return null;
  const h = ss.getSheetByName('Tiradas'), n = h.getLastRow() - 1;
  const filas = n > 0 ? h.getRange(2, 1, n, CAB.length).getValues() : [];
  return {
    sorteo: a.sorteo, min: Number(a.min), max: Number(a.max), excl: a.excl, per: Number(a.per), rep: a.rep === 'Sí', t: Number(a.t),
    tiradas: filas.filter(f => f[2] === a.sorteo && f[8] === 'Válida')
      .map(f => ({ id: f[0], t: new Date(f[1]).getTime(), nums: String(f[3]).split(',').map(Number) }))
  };
}

// ---------- Carpeta y hoja ----------
function libro() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('LIBRO_ID');
  if (id) return SpreadsheetApp.openById(id); // si falla, que falle: mejor avisar que crear otra vacía
  const it = DriveApp.getFoldersByName(CARPETA);
  const carpeta = it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA);
  const ss = SpreadsheetApp.create(LIBRO);
  ss.setSpreadsheetTimeZone('Europe/Madrid');
  const t = ss.getSheets()[0].setName('Tiradas');
  t.getRange(1, 1, 1, CAB.length).setValues([CAB]).setFontWeight('bold').setBackground('#1b1918').setFontColor('#f6f2ec');
  t.setFrozenRows(1);
  const a = ss.insertSheet('Ajustes');
  a.getRange(1, 1, 1, 2).setValues([['Ajuste', 'Valor']]).setFontWeight('bold').setBackground('#1b1918').setFontColor('#f6f2ec');
  a.setFrozenRows(1);
  DriveApp.getFileById(ss.getId()).moveTo(carpeta);
  p.setProperty('LIBRO_ID', ss.getId());
  return ss;
}

// ---------- Utilidades ----------
function limpia(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function esId(s) { return typeof s === 'string' && /^[a-z0-9-]{6,40}$/i.test(s); }
function entero(n) { return typeof n === 'number' && isFinite(n) && Math.floor(n) === n && Math.abs(n) <= 1e12; }
function esLista(s) { return typeof s === 'string' && s.length < 45000 && /^(-?\d+(--?\d+)?(, -?\d+(--?\d+)?)*)?$/.test(s); }
function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
