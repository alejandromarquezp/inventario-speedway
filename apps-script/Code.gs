/**
 * Inventario Speedway — conector entre la app web y esta Google Sheet.
 *
 * Instalación (una sola vez):
 *  1. En la Sheet: Extensiones > Apps Script. Borra lo que haya y pega este archivo completo.
 *  2. Cambia CLAVE_EQUIPO por la clave que usará tu equipo para entrar a la app.
 *  3. Guarda. Arriba elige la función "instalar" y pulsa Ejecutar; acepta los permisos.
 *  4. Implementar > Nueva implementación > tipo "Aplicación web".
 *       Ejecutar como: Yo.   Quién tiene acceso: Cualquier persona.
 *     Copia la URL que termina en /exec y pégala en la app (config.js).
 *  Si cambias este código después: Implementar > Gestionar implementaciones > editar > Nueva versión.
 */
const CLAVE_EQUIPO = 'cambia-esta-clave';

const HOJA_P = 'Productos';
const HOJA_M = 'Movimientos';
const COL_P = ['ID', 'Nombre', 'Detalle', 'SKU', 'Effi', 'Otros códigos', 'Cantidad', 'Revisar', 'Foto', 'Actualizado', 'Origen'];
const COL_M = ['Fecha', 'ID producto', 'Producto', 'SKU', 'Tipo', 'Cantidad', 'Antes', 'Después', 'Motivo', 'Referencia', 'Nota', 'Foto', 'Registró'];
const ORDEN_CANCELADA = 'Orden original cancelada'; // motivo que exige el link de la orden
const MAX_MOV = 3000; // movimientos que se mandan a la app (los más recientes)

function instalar() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(HOJA_M)) ss.insertSheet(HOJA_M).appendRow(COL_M);
  carpetaFotos_();
  Logger.log('Listo. Ahora: Implementar > Nueva implementación > Aplicación web.');
}

function carpetaFotos_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('CARPETA_FOTOS');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Inventario Speedway - fotos');
  props.setProperty('CARPETA_FOTOS', f.getId());
  return f;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function check_(clave) {
  if (String(clave || '') !== CLAVE_EQUIPO) throw new Error('Clave incorrecta');
}

/* ---------- lectura ---------- */
function doGet(e) {
  try {
    check_(e.parameter.clave);
    return json_({ ok: true, productos: leerProductos_(), movimientos: leerMovimientos_(), ahora: Date.now() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function leerProductos_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_P);
  const v = sh.getDataRange().getDisplayValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0]) continue;
    out.push({ id: r[0], nombre: r[1], detalle: r[2], sku: r[3], effi: r[4], otros: r[5],
      cantidad: Number(String(r[6]).replace(/[^\d-]/g, '')) || 0, revisar: !!r[7], foto: r[8], actualizado: r[9], origen: r[10] });
  }
  return out;
}

function leerMovimientos_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_M);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const k = Math.min(n, MAX_MOV);
  const v = sh.getRange(sh.getLastRow() - k + 1, 1, k, COL_M.length).getValues();
  return v.map(r => ({ t: r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]) || 0, pid: String(r[1]), nombre: String(r[2]), sku: String(r[3]),
    tipo: String(r[4]), delta: Number(r[5]) || 0, antes: Number(r[6]) || 0, despues: Number(r[7]) || 0,
    motivo: String(r[8]), ref: String(r[9]), nota: String(r[10]), foto: String(r[11]), por: String(r[12]) })).reverse();
}

/* ---------- escritura ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents);
    check_(b.clave);
    lock.waitLock(20000);
    let res;
    if (b.accion === 'movimiento') res = movimiento_(b);
    else if (b.accion === 'producto') res = guardarProducto_(b);
    else if (b.accion === 'eliminar') res = eliminarProducto_(b);
    else throw new Error('Acción desconocida');
    return json_(Object.assign({ ok: true }, res));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function filaDe_(sh, id) {
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return 0;
}

function guardarFoto_(b64, nombre) {
  if (!b64) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nombre + '.jpg');
  const f = carpetaFotos_().createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getId();
}

function registrar_(p, tipo, antes, despues, motivo, ref, nota, foto, por) {
  SpreadsheetApp.getActive().getSheetByName(HOJA_M).appendRow([
    new Date(), p.id, p.nombre, p.sku || '', tipo, despues - antes, antes, despues,
    motivo || '', ref || '', nota || '', foto || '', por || '']);
}

/** b: {id, tipo: entrada|salida|ajuste, cantidad, motivo, ref, nota, foto (base64), por} */
function movimiento_(b) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_P);
  const row = filaDe_(sh, b.id);
  if (!row) throw new Error('El producto ya no existe');
  const r = sh.getRange(row, 1, 1, COL_P.length).getDisplayValues()[0];
  const antes = Number(String(r[6]).replace(/[^\d-]/g, '')) || 0;
  const q = Math.max(0, Math.floor(Number(b.cantidad) || 0));
  let despues = b.tipo === 'entrada' ? antes + q : b.tipo === 'salida' ? antes - q : q;
  if (b.tipo !== 'ajuste' && q === 0) throw new Error('La cantidad debe ser mayor que cero');
  if (despues < 0) throw new Error('No hay suficientes unidades: hay ' + antes);
  if (b.motivo === ORDEN_CANCELADA && !/^https?:\/\/\S+$/i.test(String(b.ref || '').trim())) throw new Error('Falta el link de la orden cancelada');
  const foto = guardarFoto_(b.foto, r[1] + ' ' + Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd HHmm'));
  sh.getRange(row, 7).setValue(despues);
  sh.getRange(row, 10).setValue(new Date());
  registrar_({ id: r[0], nombre: r[1], sku: r[3] }, b.tipo, antes, despues, b.motivo, b.ref, b.nota, foto, b.por);
  return { antes, despues };
}

/** b: {id (vacío = nuevo), nombre, detalle, sku, effi, otros, cantidad, revisar, foto (base64), por}
 *  cantidad solo cuenta al crear; en un producto existente la existencia cambia únicamente con movimiento_. */
function guardarProducto_(b) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_P);
  const nombre = String(b.nombre || '').trim();
  if (!nombre) throw new Error('Falta el nombre');
  const cant = Math.max(0, Math.floor(Number(b.cantidad) || 0));
  const foto = guardarFoto_(b.foto, nombre);
  if (!b.id) {
    const id = 'n' + Date.now().toString(36);
    sh.appendRow([id, nombre, b.detalle || '', b.sku || '', b.effi || '', b.otros || '', cant, b.revisar ? 'Sí' : '', foto, new Date(), 'Agregado en la app']);
    sh.getRange(sh.getLastRow(), 1, 1, 6).setNumberFormat('@');
    if (cant > 0) registrar_({ id, nombre, sku: b.sku }, 'entrada', 0, cant, 'Producto nuevo', '', '', '', b.por);
    return { id };
  }
  const row = filaDe_(sh, b.id);
  if (!row) throw new Error('El producto ya no existe');
  sh.getRange(row, 2, 1, 5).setNumberFormat('@').setValues([[nombre, b.detalle || '', b.sku || '', b.effi || '', b.otros || '']]);
  sh.getRange(row, 8).setValue(b.revisar ? 'Sí' : '');
  if (foto) sh.getRange(row, 9).setValue(foto);
  sh.getRange(row, 10).setValue(new Date());
  return { id: b.id };
}

function eliminarProducto_(b) {
  const sh = SpreadsheetApp.getActive().getSheetByName(HOJA_P);
  const row = filaDe_(sh, b.id);
  if (row) sh.deleteRow(row);
  return {};
}
