/**
 * CZ Studio — Google Apps Script (Web App)
 * Hoja esperada: "clientes" con encabezados en la fila 1 (ver README.md).
 *
 * Seguridad (opcional pero recomendado):
 * - Define la propiedad de script CZ_WRITE_TOKEN con el mismo token que configures en el panel.
 * - Si la propiedad existe, doPost exigirá payload.token coincidente.
 * - Si la propiedad NO existe, doPost acepta escrituras sin token (modo compatible).
 *
 * Configura la propiedad en: Proyecto Apps Script → Configuración (⚙) → Propiedades de secuencia de comandos.
 */

const SHEET_NAME = 'clientes';
const TOKEN_PROPERTY = 'CZ_WRITE_TOKEN';

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // --- Validación de token de escritura ---
    const expectedToken = String(PropertiesService.getScriptProperties().getProperty(TOKEN_PROPERTY) || '').trim();
    if (expectedToken) {
      const providedToken = String(payload.token || '').trim();
      if (!providedToken || providedToken !== expectedToken) {
        return jsonResponse({ ok: false, error: 'Unauthorized: token inválido o faltante.' });
      }
    }

    const sheet = getClientesSheet_();
    const action = String(payload.action || '').trim();

    if (action === 'delete') {
      const id = String(payload.id || '').trim();
      if (!id) return jsonResponse({ ok: false, error: 'Falta id para delete.' });

      const data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][0]).trim() === id) {
          sheet.deleteRow(i + 1);
          return jsonResponse({ ok: true, action: 'delete', id: id });
        }
      }
      return jsonResponse({ ok: true, action: 'delete', id: id, note: 'No encontrado (sin cambios).' });
    }

    if (action === 'upsert') {
      const record = payload.data || {};
      const id = String(record.id || '').trim();
      if (!id) return jsonResponse({ ok: false, error: 'Falta data.id para upsert.' });

      const headers = getHeaders_(sheet);
      const row = headers.map(function (h) {
        var v = record[h];
        return v == null ? '' : v;
      });

      const data = sheet.getDataRange().getValues();
      var foundRow = -1;
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === id) {
          foundRow = i + 1; // 1-based
          break;
        }
      }

      if (foundRow > 0) {
        sheet.getRange(foundRow, 1, 1, row.length).setValues([row]);
        return jsonResponse({ ok: true, action: 'upsert', mode: 'update', id: id });
      } else {
        sheet.appendRow(row);
        return jsonResponse({ ok: true, action: 'upsert', mode: 'insert', id: id });
      }
    }

    return jsonResponse({ ok: false, error: 'Acción no soportada: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/**
 * GET opcional: devuelve los clientes como JSON (útil para debug).
 * La lectura principal del panel se hace por CSV publicado, no por este endpoint.
 */
function doGet() {
  try {
    const sheet = getClientesSheet_();
    const values = sheet.getDataRange().getValues();
    if (values.length === 0) return jsonResponse({ ok: true, clientes: [] });
    const headers = values[0].map(function (h) { return String(h).trim(); });
    const clientes = [];
    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      var obj = {};
      var hasData = false;
      for (var c = 0; c < headers.length; c++) {
        var val = row[c];
        obj[headers[c]] = val == null ? '' : val;
        if (String(val).trim() !== '') hasData = true;
      }
      if (hasData) clientes.push(obj);
    }
    return jsonResponse({ ok: true, clientes: clientes });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function getClientesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  // Asegura encabezados si la hoja está vacía
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'id','negocio','rubro','cliente_contacto','whatsapp','id_plan','cant_productos','extras_ids',
      'precio_total_usd','monto_pagado_usd','saldo_pendiente_usd','estado_pago','estado_proyecto',
      'url_catalogo','url_sheet_cliente','fecha_inicio','fecha_entrega','notas'
    ]);
  }
  return sheet;
}

function getHeaders_(sheet) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  return headers.map(function (h) { return String(h).trim(); }).filter(function (h) { return h; });
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
