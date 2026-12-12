// Cuentas La Troja: recibe las ventas de la app y las guarda en esta hoja.
// Se pega en Extensiones > Apps Script de la hoja de Google Sheets.

const HOJA_VENTAS = 'Ventas';
const HOJA_PRODUCTOS = 'Productos';
const ENC_VENTAS = ['Número','Fecha','Hora','Mesa','Forma de pago','Subtotal sin IVA','IVA','Servicio','Total','Detalle','Origen','ID'];
const ENC_PRODUCTOS = ['Fecha','Hora','Número','Mesa','Producto','Cantidad','Precio','Monto','Origen','ID venta'];

function hoja_(nombre, encabezado) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(nombre);
  if (!h) h = ss.insertSheet(nombre);
  if (h.getLastRow() === 0) {
    h.appendRow(encabezado);
    h.getRange(1, 1, 1, encabezado.length).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}

function responder_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  hoja_(HOJA_VENTAS, ENC_VENTAS);
  hoja_(HOJA_PRODUCTOS, ENC_PRODUCTOS);
  return responder_({ ok: true, hoja: SpreadsheetApp.getActiveSpreadsheet().getName() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const datos = JSON.parse(e.postData.contents);
    const ventas = datos.ventas || [];
    const hv = hoja_(HOJA_VENTAS, ENC_VENTAS);
    const hp = hoja_(HOJA_PRODUCTOS, ENC_PRODUCTOS);
    const ultima = hv.getLastRow();
    const ids = new Set(ultima > 1 ? hv.getRange(2, 12, ultima - 1, 1).getValues().map(r => String(r[0])) : []);
    const filasV = [], filasP = [], recibidas = [];
    ventas.forEach(v => {
      recibidas.push(v.id);
      if (ids.has(String(v.id))) return;
      ids.add(String(v.id));
      filasV.push([v.numero, v.fecha, v.hora, v.mesa, v.metodo, v.base, v.iva, v.servicio, v.total, v.detalle, v.origen, v.id]);
      (v.items || []).forEach(i => filasP.push([v.fecha, v.hora, v.numero, v.mesa, i.nombre, i.cant, i.precio, i.cant * i.precio, v.origen, v.id]));
    });
    if (filasV.length) hv.getRange(hv.getLastRow() + 1, 1, filasV.length, filasV[0].length).setValues(filasV);
    if (filasP.length) hp.getRange(hp.getLastRow() + 1, 1, filasP.length, filasP[0].length).setValues(filasP);
    return responder_({ ok: true, recibidas: recibidas, nuevas: filasV.length });
  } catch (err) {
    return responder_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
