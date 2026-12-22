/**
 * EKT · ZDZ006 Sorteo — script de Google Apps Script
 *
 * Guarda en una hoja de cálculo de Drive las tiradas y los ajustes de la app de sorteo.
 *   ZDZ006. Sorteo/
 *     ZDZ006. Sorteo - Base de datos   (hojas "Tiradas", "Sorteos" y "Ajustes")
 * "Sorteos" tiene el nombre de cada sorteo: si lo cambias ahí, cambia también en la app.
 *
 * Aquí NO hay ninguna clave escrita. Cada usuario tiene la suya en la hoja de Drive
 * "EKT. Usuarios y claves de las aplicaciones" (columnas Nombre, Clave, Activo, Apps), común a todas las apps.
 * Por eso este archivo puede estar en un repositorio público. Esa hoja no se comparte con nadie.
 *
 * Instalación (con la cuenta de Drive de la sociedad):
 *   1. script.google.com > Nuevo proyecto > pega este código > guarda con el nombre "EKT App Sorteo".
 *   2. Arriba, elige la función "instalar" y pulsa Ejecutar. Autoriza los permisos.
 *   3. Implementar > Nueva implementación > Tipo "Aplicación web":
 *        Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *      Copia la URL (termina en /exec).
 *   4. En la app, apartado "Guardar en Drive": pega la URL y tu clave. Una sola vez por dispositivo.
 *
 * Usuarios (los cambios valen al momento, sin tocar el script):
 *   Alta: escribe Nombre, Activo "Sí" y Apps en una fila nueva, deja la Clave vacía y ejecuta crearClaves().
 *   Baja: pon "No" en Activo.   ·   Clave perdida: bórrala de su fila y ejecuta crearClaves().
 *   Apps: códigos separados por comas (ZDZ006, BG004) o "Todas".
 * Si cambias el código: Implementar > Gestionar implementaciones > editar > Nueva versión (la URL no cambia).
 */

const APP = 'ZDZ006';
const USUARIOS = 'EKT. Usuarios y claves de las aplicaciones';
const CARPETA = 'ZDZ006. Sorteo';
const LIBRO = 'ZDZ006. Sorteo - Base de datos';
const CAB = ['Id', 'Fecha y hora', 'Sorteo', 'Nombre del sorteo', 'Números', 'Mínimo', 'Máximo', 'Excluidos', 'Permite repetir', 'Estado', 'Usuario'];
const COL_NOMBRE = 4, COL_ESTADO = 10;
const CAB_S = ['Sorteo', 'Nombre', 'Creado', 'Último cambio'];
// Formato de cada columna. Sin '@' (texto), Sheets convertiría "5-12" en una fecha y "12,45" en un decimal.
const FMT = ['@', 'dd/mm/yyyy hh:mm:ss', '@', '@', '@', '0', '0', '@', '@', '@', '@'];
const AJUSTES = ['sorteo', 'min', 'max', 'excl', 'per', 'rep', 't'];

// ---------- Instalación ----------
function instalar() {
  const u = buscaUsuarios();
  PropertiesService.getScriptProperties().setProperty('USUARIOS_ID', u.getId());
  crearClaves();
  console.log('Usuarios: ' + u.getUrl());
  console.log('Base de datos: ' + libro().getUrl());
  console.log('Pueden entrar en ' + APP + ': ' + (usuarios().filter(x => x.activo && x.entra).map(x => x.nombre).join(', ') || 'nadie'));
}

// ---------- Usuarios (este bloque sirve igual en los scripts de otras apps: solo cambia APP) ----------
function quien(clave) {
  const c = limpia(clave);
  if (c.length < 10) return null;
  const u = usuarios().find(x => x.clave === c);
  return u && u.activo && u.entra ? u.nombre : null;
}
function usuarios() {
  const v = hojaUsuarios().getDataRange().getDisplayValues().slice(1);
  return v.filter(f => f[0].trim()).map(f => {
    const apps = f[3].toUpperCase().split(/[\s,;]+/);
    return { nombre: f[0].trim(), clave: limpia(f[1]), activo: /^s[ií]$/i.test(f[2].trim()), entra: apps.includes('TODAS') || apps.includes(APP) };
  });
}
function crearClaves() {
  const h = hojaUsuarios(), v = h.getDataRange().getDisplayValues();
  v.forEach((f, i) => {
    if (!i || !f[0].trim() || f[1].trim()) return;
    const c = nuevaClave();
    h.getRange(i + 1, 2).setNumberFormat('@').setValue(c);
    console.log('Clave nueva para ' + f[0].trim() + ': ' + c);
  });
}
function nuevaClave() { // 12 consonantes al azar: fáciles de teclear, sin letras que se confundan
  const A = 'bcdfghjkmnpqrstvwxz', hex = (Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  let c = '';
  for (let i = 0; c.length < 12; i += 2) {
    if (i >= hex.length) return nuevaClave();
    if (i % 32 === 12 || i % 32 === 16) continue; // posiciones fijas del UUID, no son al azar
    const n = parseInt(hex.substr(i, 2), 16);
    if (n < 247) c += A[n % 19]; // 247 = 19 x 13: todas las letras salen igual
  }
  return c.match(/.{4}/g).join('-');
}
function hojaUsuarios() {
  const id = PropertiesService.getScriptProperties().getProperty('USUARIOS_ID');
  if (!id) throw new Error('sin_instalar');
  return SpreadsheetApp.openById(id).getSheets()[0];
}
// Solo vale una hoja que sea de esta misma cuenta: otra persona podría compartir una con el mismo nombre.
function buscaUsuarios() {
  const yo = Session.getEffectiveUser().getEmail(), it = DriveApp.getFilesByName(USUARIOS), l = [];
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && f.getOwner() && f.getOwner().getEmail() === yo && f.getMimeType() === 'application/vnd.google-apps.spreadsheet') l.push(f);
  }
  if (l.length !== 1) throw new Error('Tiene que haber una sola hoja "' + USUARIOS + '" en este Drive y hay ' + l.length);
  return l[0];
}

// ---------- Entrada desde la app ----------
function doGet() {
  return salida({ ok: true, app: 'ZDZ006 Sorteo' }); // solo para comprobar que está activo; no enseña datos
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return salida({ ok: false, error: 'json' }); }
  let usuario;
  try { usuario = quien(b && b.clave); } catch (x) { return salida({ ok: false, error: String(x && x.message || x) }); }
  if (!usuario) return salida({ ok: false, error: 'clave' });

  if (b.accion === 'historial') {
    try { return salida({ ok: true, usuario: usuario, historial: historial(libro()) }); }
    catch (x) { return salida({ ok: false, error: String(x && x.message || x) }); }
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return salida({ ok: false, error: 'ocupado' });
  try {
    const ss = libro(), hechas = [], malas = [];
    const ops = Array.isArray(b.ops) ? b.ops.slice(0, 100) : [];
    const ids = ops.length ? idsGuardados(ss) : null;
    ops.forEach(o => (aplicar(ss, o, ids, usuario) ? hechas : malas).push(o && o.id));
    SpreadsheetApp.flush();
    return salida({ ok: true, usuario: usuario, hechas: hechas, malas: malas, estado: estado(ss) });
  } catch (x) {
    return salida({ ok: false, error: String(x && x.message || x) });
  } finally {
    lock.releaseLock();
  }
}

// ---------- Escritura ----------
// Cada operación trae un id único: si la app la repite porque no le llegó la respuesta, no se duplica.
function aplicar(ss, o, ids, usuario) {
  if (!o || !esId(o.id)) return false;
  const h = ss.getSheetByName('Tiradas');
  if (o.op === 'anular') {
    const fila = ids[o.ref];
    if (fila) {
      const c = h.getRange(fila, COL_ESTADO);
      if (c.getValue() === 'Válida') c.setValue('Anulada por ' + usuario);
    }
    return true;
  }
  if (!esId(o.sorteo) || !entero(o.min) || !entero(o.max) || !esLista(o.excl)) return false;
  const t = Math.min(Number(o.t) || Date.now(), Date.now()), nombre = nombreLimpio(o.nombre);
  if (o.op === 'tirada') {
    if (ids[o.id]) return true;
    if (!Array.isArray(o.nums) || !o.nums.length || o.nums.length > 1000 || !o.nums.every(entero)) return false;
    const fila = h.getLastRow() + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 200);
    h.getRange(fila, 1, 1, CAB.length).setNumberFormats([FMT])
      .setValues([[o.id, new Date(t), o.sorteo, apuntaSorteo(ss, o.sorteo, nombre, t, false), o.nums.join(', '), o.min, o.max, o.excl, o.rep ? 'Sí' : 'No', 'Válida', usuario]]);
    ids[o.id] = fila;
    return true;
  }
  if (o.op === 'ajustes') {
    if (!entero(o.per)) return false;
    apuntaSorteo(ss, o.sorteo, nombre, t, true);
    const a = leerAjustes(ss);
    if (a && Number(a.t) > t) return true; // ya hay unos ajustes más recientes de otro dispositivo
    const v = { sorteo: o.sorteo, min: o.min, max: o.max, excl: o.excl, per: o.per, rep: o.rep ? 'Sí' : 'No', t: t };
    ss.getSheetByName('Ajustes').getRange(2, 1, AJUSTES.length, 2).setNumberFormat('@')
      .setValues(AJUSTES.map(k => [k, String(v[k])]));
    return true;
  }
  return false;
}

// Hoja "Sorteos": una fila por sorteo. Devuelve el nombre que vale.
function apuntaSorteo(ss, id, nombre, t, renombrar) {
  const h = ss.getSheetByName('Sorteos'), v = filas(h, CAB_S.length), i = v.findIndex(f => f[0] === id);
  if (i < 0) {
    if (renombrar && !nombre) return ''; // un sorteo vacío y sin nombre no se apunta todavía
    const fila = h.getLastRow() + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 200);
    h.getRange(fila, 1, 1, CAB_S.length).setNumberFormats([['@', '@', FMT[1], FMT[1]]]).setValues([[id, nombre, new Date(t), new Date(t)]]);
    return nombre;
  }
  const antes = String(v[i][1]);
  if (!renombrar || nombre === antes || t + 1000 < new Date(v[i][3]).getTime()) return antes;
  h.getRange(i + 2, 2).setValue(nombre);
  h.getRange(i + 2, 4).setValue(new Date(t));
  const tir = ss.getSheetByName('Tiradas'), w = filas(tir, COL_NOMBRE);
  if (w.some(f => f[2] === id)) tir.getRange(2, COL_NOMBRE, w.length, 1).setValues(w.map(f => [f[2] === id ? nombre : f[COL_NOMBRE - 1]]));
  return nombre;
}

// ---------- Lectura ----------
function filas(h, cols) {
  const n = h.getLastRow() - 1;
  return n > 0 ? h.getRange(2, 1, n, cols).getValues() : [];
}
function nombres(ss) {
  const m = Object.create(null);
  filas(ss.getSheetByName('Sorteos'), 2).forEach(f => { m[f[0]] = nombreLimpio(f[1]); });
  return m;
}
// Los 100 sorteos más recientes, con sus tiradas (también las anuladas)
function historial(ss) {
  const nom = nombres(ss), m = Object.create(null);
  filas(ss.getSheetByName('Tiradas'), CAB.length).forEach(f => {
    const x = m[f[2]] = m[f[2]] || { sorteo: f[2], nombre: nom[f[2]] || '', tiradas: [], ult: 0 }, t = new Date(f[1]).getTime();
    Object.assign(x, { min: Number(f[5]), max: Number(f[6]), excl: String(f[7]), ult: Math.max(x.ult, t) });
    x.tiradas.push({ id: f[0], t: t, nums: listaNums(f[4]), estado: String(f[COL_ESTADO - 1]), usuario: String(f[10]) });
  });
  return Object.keys(m).map(k => m[k]).sort((a, b) => b.ult - a.ult).slice(0, 100);
}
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
  return {
    sorteo: a.sorteo, nombre: nombres(ss)[a.sorteo] || '', min: Number(a.min), max: Number(a.max), excl: a.excl, per: Number(a.per), rep: a.rep === 'Sí', t: Number(a.t),
    tiradas: filas(ss.getSheetByName('Tiradas'), CAB.length).filter(f => f[2] === a.sorteo && f[COL_ESTADO - 1] === 'Válida')
      .map(f => ({ id: f[0], t: new Date(f[1]).getTime(), nums: listaNums(f[4]) }))
  };
}

// ---------- Carpeta y hoja ----------
function libro() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('LIBRO_ID');
  if (id) return SpreadsheetApp.openById(id); // si falla, que falle: mejor avisar que crear otra vacía
  // Solo una carpeta de esta misma cuenta: otra persona podría compartir una con el mismo nombre
  const yo = Session.getEffectiveUser().getEmail(), it = DriveApp.getFoldersByName(CARPETA);
  let carpeta = null;
  while (it.hasNext() && !carpeta) { const f = it.next(); if (!f.isTrashed() && f.getOwner() && f.getOwner().getEmail() === yo) carpeta = f; }
  if (!carpeta) carpeta = DriveApp.createFolder(CARPETA);
  const ss = SpreadsheetApp.create(LIBRO);
  ss.setSpreadsheetTimeZone('Europe/Madrid');
  const t = ss.getSheets()[0].setName('Tiradas');
  t.getRange(1, 1, 1, CAB.length).setValues([CAB]).setFontWeight('bold').setBackground('#1b1918').setFontColor('#f6f2ec');
  t.setFrozenRows(1);
  const so = ss.insertSheet('Sorteos');
  so.getRange(1, 1, 1, CAB_S.length).setValues([CAB_S]).setFontWeight('bold').setBackground('#1b1918').setFontColor('#f6f2ec');
  so.setFrozenRows(1);
  const a = ss.insertSheet('Ajustes');
  a.getRange(1, 1, 1, 2).setValues([['Ajuste', 'Valor']]).setFontWeight('bold').setBackground('#1b1918').setFontColor('#f6f2ec');
  a.setFrozenRows(1);
  DriveApp.getFileById(ss.getId()).moveTo(carpeta);
  p.setProperty('LIBRO_ID', ss.getId());
  return ss;
}

// ---------- Utilidades ----------
function limpia(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function listaNums(s) { return String(s).split(',').map(Number); }
// Una línea, 80 letras como mucho, y sin "=" ni similares delante para que Sheets no lo tome por una fórmula
function nombreLimpio(s) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').replace(/^[\s=+\-@']+/, '').slice(0, 80).trim(); }
function esId(s) { return typeof s === 'string' && /^[a-z0-9-]{6,40}$/i.test(s); }
function entero(n) { return typeof n === 'number' && isFinite(n) && Math.floor(n) === n && Math.abs(n) <= 1e12; }
function esLista(s) { return typeof s === 'string' && s.length < 45000 && /^(-?\d+(--?\d+)?(, -?\d+(--?\d+)?)*)?$/.test(s); }
function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
