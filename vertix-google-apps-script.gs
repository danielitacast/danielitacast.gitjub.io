const ORDER_SHEET_NAME = 'Pedidos';
const ORDER_HEADERS = [
  'ID Pedido',
  'Fecha',
  'Cliente',
  'Correo',
  'Teléfono',
  'Ciudad',
  'Dirección',
  'Productos',
  'Pago',
  'Total',
  'Estado',
  'Notas',
  'Detalle',
  'Teléfono normalizado',
  'Estado del correo',
  'Error del correo'
];
const ORDER_STATUSES = [
  'Nuevo Pedido',
  'Confirmado / Pagado',
  'Enviado',
  'Entregado',
  'Cancelado',
  'Reembolsado'
];

function setupVertixOrders() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const adminEmail = Session.getEffectiveUser().getEmail();
  if (!spreadsheet) {
    throw new Error('Vincula este proyecto de Apps Script a la hoja de pedidos antes de configurarlo.');
  }
  if (!adminEmail) {
    throw new Error('No se pudo identificar la cuenta administradora de Google.');
  }

  PropertiesService.getScriptProperties().setProperties({
    VERTIX_ORDERS_SHEET_ID: spreadsheet.getId(),
    VERTIX_ADMIN_EMAIL: adminEmail.toLowerCase()
  });
  ensureHeaders_(getOrdersSheet_());
  return `Configurado para ${adminEmail}.`;
}

function doPost(request) {
  let lock;
  try {
    const rawBody = request && request.postData && request.postData.contents;
    if (!rawBody || rawBody.length > 50000) {
      return jsonResponse_({ ok: false, error: 'Solicitud vacía o demasiado grande.' });
    }

    const order = JSON.parse(rawBody);
    validateOrder_(order);
    lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const sheet = getOrdersSheet_();
    ensureHeaders_(sheet);
    if (isDuplicate_(sheet, order.id)) {
      return jsonResponse_({ ok: true, duplicate: true, orderId: order.id });
    }

    const itemDetails = Array.isArray(order.itemDetails) ? order.itemDetails : [];
    sheet.appendRow([
      safeSheetValue_(order.id),
      safeSheetValue_(validDate_(order.createdAt)),
      safeSheetValue_(order.customer),
      safeSheetValue_(order.email),
      safeSheetValue_(order.phone),
      safeSheetValue_(order.city),
      safeSheetValue_(order.address),
      safeSheetValue_(order.items),
      safeSheetValue_(order.payment),
      Number(order.total),
      'Nuevo Pedido',
      safeSheetValue_(order.notes || ''),
      safeSheetValue_(JSON.stringify(itemDetails)),
      safeSheetValue_(order.customerPhoneNormalized || ''),
      'No enviado',
      ''
    ]);

    const row = sheet.getLastRow();
    let emailStatus = 'No enviado';
    let emailError = '';

    if (order.email) {
      try {
        MailApp.sendEmail({
          to: String(order.email).trim(),
          subject: `VÉRTIX - Confirmación de pedido ${order.id}`,
          htmlBody: buildCustomerEmail_(order)
        });
        emailStatus = 'Enviado';
      } catch (error) {
        emailStatus = 'Error';
        emailError = String(error.message || error);
      }
    }

    sheet.getRange(row, 15, 1, 2).setValues([[emailStatus, emailError]]);
    return jsonResponse_({
      ok: true,
      orderId: order.id,
      emailStatus: emailStatus,
      emailError: emailError
    });
  } catch (error) {
    return jsonResponse_({ ok: false, error: String(error.message || error) });
  } finally {
    if (lock && lock.hasLock()) lock.releaseLock();
  }
}

function doGet(request) {
  const view = request && request.parameter && request.parameter.view;
  if (view === 'admin') {
    try {
      assertAdmin_();
      return HtmlService.createHtmlOutputFromFile('VertixAdmin')
        .setTitle('VÉRTIX — Pedidos en línea');
    } catch (error) {
      return HtmlService.createHtmlOutput('Acceso denegado. Inicia sesión con la cuenta administradora de VÉRTIX.');
    }
  }

  return jsonResponse_({ ok: true, service: 'VERTIX Orders' });
}

function listAdminOrders() {
  assertAdmin_();
  const sheet = getOrdersSheet_();
  ensureHeaders_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  return sheet.getRange(2, 1, lastRow - 1, ORDER_HEADERS.length).getValues()
    .slice(-500)
    .reverse()
    .map(row => ({
      id: String(row[0] || ''),
      createdAt: String(row[1] || ''),
      customer: String(row[2] || ''),
      email: String(row[3] || ''),
      phone: String(row[4] || ''),
      city: String(row[5] || ''),
      address: String(row[6] || ''),
      items: String(row[7] || ''),
      payment: String(row[8] || ''),
      total: Number(row[9] || 0),
      status: String(row[10] || 'Nuevo Pedido'),
      details: String(row[12] || '')
    }));
}

function updateAdminOrderStatus(orderId, status) {
  assertAdmin_();
  if (!ORDER_STATUSES.includes(status)) throw new Error('Estado de pedido no válido.');
  const sheet = getOrdersSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) throw new Error('No se encontró el pedido.');

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const rowIndex = ids.findIndex(row => row[0] === String(orderId));
  if (rowIndex < 0) throw new Error('No se encontró el pedido.');
  sheet.getRange(rowIndex + 2, 11).setValue(status);
  return { ok: true, orderId: String(orderId), status: status };
}

function validateOrder_(order) {
  if (!order || typeof order !== 'object' || Array.isArray(order)) {
    throw new Error('Formato de pedido no válido.');
  }
  if (typeof order.id !== 'string' || !/^VTX-[A-Z0-9-]{8,80}$/i.test(order.id)) {
    throw new Error('Identificador de pedido no válido.');
  }
  requireText_(order.customer, 'Nombre', 120);
  requireText_(order.phone, 'Teléfono', 40);
  requireText_(order.city, 'Ciudad', 120);
  requireText_(order.address, 'Dirección', 500);
  requireText_(order.items, 'Productos', 2000);
  requireText_(order.payment, 'Método de pago', 100);
  if (order.email &&
      (typeof order.email !== 'string' ||
       order.email.length > 254 ||
       !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(order.email))) {
    throw new Error('Correo no válido.');
  }
  if (!Number.isFinite(Number(order.total)) || Number(order.total) < 0 || Number(order.total) > 1000000000) {
    throw new Error('Total no válido.');
  }
  if (order.itemDetails != null &&
      (!Array.isArray(order.itemDetails) || order.itemDetails.length > 100)) {
    throw new Error('Detalle de productos no válido.');
  }
}

function requireText_(value, fieldName, maxLength) {
  if (typeof value !== 'string' || !value.trim() || value.length > maxLength) {
    throw new Error(`${fieldName} no válido.`);
  }
}

function validDate_(value) {
  const date = value ? new Date(value) : new Date();
  return Number.isNaN(date.getTime()) ? new Date().toISOString() : date.toISOString();
}

function safeSheetValue_(value) {
  const text = String(value == null ? '' : value);
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function isDuplicate_(sheet, orderId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  return ids.some(row => row[0] === String(orderId));
}

function getOrdersSheet_() {
  const spreadsheetId = PropertiesService.getScriptProperties()
    .getProperty('VERTIX_ORDERS_SHEET_ID');
  if (!spreadsheetId) {
    throw new Error('Falta ejecutar setupVertixOrders() desde la hoja vinculada.');
  }
  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  return spreadsheet.getSheetByName(ORDER_SHEET_NAME)
    || spreadsheet.insertSheet(ORDER_SHEET_NAME);
}

function ensureHeaders_(sheet) {
  if (sheet.getMaxColumns() < ORDER_HEADERS.length) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      ORDER_HEADERS.length - sheet.getMaxColumns()
    );
  }
  sheet.getRange(1, 1, 1, ORDER_HEADERS.length).setValues([ORDER_HEADERS]);
  sheet.setFrozenRows(1);
}

function buildCustomerEmail_(order) {
  const items = Array.isArray(order.itemDetails) ? order.itemDetails : [];
  const itemRows = items.map(item =>
    '<tr>' +
      '<td style="padding:8px;border-bottom:1px solid #eee">' +
        String(item.qty || 1) + ' x ' + safeHtml_(item.name) +
      '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee">' +
        safeHtml_(item.variant || '') +
      '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #eee">$' +
        Number(item.unitPrice || 0).toLocaleString('es-CO') + ' COP</td>' +
    '</tr>'
  ).join('');

  return [
    '<div style="font-family:Arial,sans-serif;max-width:600px;margin:auto;color:#171714">',
    '<h2 style="color:#1D1C19">VÉRTIX - Pedido ' + safeHtml_(order.id) + '</h2>',
    '<p>Hola ' + safeHtml_(order.customer) + ', gracias por tu compra.</p>',
    '<p><strong>Estado:</strong> Nuevo pedido recibido</p>',
    '<table style="width:100%;border-collapse:collapse">',
    '<thead><tr>',
    '<th align="left" style="padding:8px;border-bottom:2px solid #171714">Producto</th>',
    '<th align="left" style="padding:8px;border-bottom:2px solid #171714">Talla/Variante</th>',
    '<th align="left" style="padding:8px;border-bottom:2px solid #171714">Valor</th>',
    '</tr></thead>',
    '<tbody>' + itemRows + '</tbody></table>',
    '<p style="margin-top:16px"><strong>Total:</strong> $' +
      Number(order.total || 0).toLocaleString('es-CO') + ' COP</p>',
    '<p><strong>Entrega:</strong> ' + safeHtml_(order.city) + ' - ' +
      safeHtml_(order.address) + '</p>',
    '<p><strong>Pago:</strong> ' + safeHtml_(order.payment) + '</p>',
    '<p>Pronto una asesora te confirmará los siguientes pasos por WhatsApp.</p>',
    '</div>'
  ].join('');
}

function safeHtml_(value) {
  return String(value == null ? '' : value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function assertAdmin_() {
  const properties = PropertiesService.getScriptProperties();
  const adminEmail = properties.getProperty('VERTIX_ADMIN_EMAIL');
  const activeEmail = Session.getActiveUser().getEmail();
  if (!adminEmail || !activeEmail || activeEmail.toLowerCase() !== adminEmail.toLowerCase()) {
    throw new Error('No autorizado.');
  }
}

function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
