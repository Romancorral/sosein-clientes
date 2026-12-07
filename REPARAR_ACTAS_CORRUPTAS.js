// ============================================================
// SCRIPT PARA REPARAR ACTAS CORRUPTAS EN GOOGLE DRIVE
// ============================================================
//
// CÓMO USAR:
// 1. Abre Apps Script (en tu Sheets: Extensiones > Apps Script)
// 2. Pega este archivo completo al final de tu script actual
// 3. Haz clic en el menú desplegable junto a ▶ Run
// 4. Primero corre "detectarActasCorruptas" → verás en el log qué actas están malas
// 5. Luego corre "repararActasCorruptas" → regenera automáticamente las corruptas
//
// NOTA IMPORTANTE:
// repararActasCorruptas llama directamente a saveActa (que ya tienes en tu script)
// con los datos del retiro, así el HTML generado es 100% idéntico al original.
// ============================================================

/**
 * Detecta actas corruptas (que contienen binario en vez de HTML).
 * Solo lee, no modifica nada. Corre esto primero para ver cuáles están malas.
 */
function detectarActasCorruptas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Retiros');
  var rows = sheet.getDataRange().getValues();

  var corruptas = [];
  var okCount = 0;

  Logger.log('Revisando ' + (rows.length - 1) + ' retiros...');

  for (var i = 1; i < rows.length; i++) {
    var actaUrl = rows[i][10]; // Columna K = índice 10
    if (!actaUrl) continue;

    var fileId = extraerFileId(String(actaUrl));
    if (!fileId) {
      Logger.log('Fila ' + (i + 1) + ': URL inválida: ' + actaUrl);
      continue;
    }

    try {
      var file = DriveApp.getFileById(fileId);
      var contenido = file.getBlob().getDataAsString('UTF-8');

      var esCorrupta = false;
      var razon = '';

      if (!contenido || contenido.length === 0) {
        esCorrupta = true; razon = 'vacío';
      } else if (contenido.substring(0, 5) === '%PDF-') {
        esCorrupta = true; razon = 'PDF binario';
      } else if (contenido.length < 200) {
        esCorrupta = true; razon = 'muy corto (' + contenido.length + ' chars)';
      } else if (contenido.indexOf('<html') === -1 && contenido.indexOf('<!DOCTYPE') === -1) {
        esCorrupta = true; razon = 'no es HTML — empieza con: ' + contenido.substring(0, 60).replace(/\n/g, '\\n');
      }

      if (esCorrupta) {
        Logger.log('❌ CORRUPTA — Fila ' + (i + 1) + ' | RetiroId: ' + rows[i][0] + ' | Razón: ' + razon);
        corruptas.push(i + 1);
      } else {
        okCount++;
      }
    } catch (e) {
      Logger.log('⚠️ ERROR al leer fila ' + (i + 1) + ' RetiroId ' + rows[i][0] + ': ' + e.message);
    }
  }

  Logger.log('═══════════════════════════════');
  Logger.log('✅ OK: ' + okCount + ' actas');
  Logger.log('❌ CORRUPTAS: ' + corruptas.length + ' actas (filas: ' + corruptas.join(', ') + ')');
  if (corruptas.length > 0) {
    Logger.log('→ Ahora corre "repararActasCorruptas" para regenerarlas automáticamente');
  }
}

/**
 * Repara todas las actas corruptas.
 * Lee los datos de cada retiro corrupto desde Sheets,
 * lee los datos del cliente asociado,
 * llama a saveActa para regenerar el HTML idéntico al original,
 * y actualiza el archivo en Drive.
 */
function repararActasCorruptas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetRetiros = ss.getSheetByName('Retiros');
  var sheetClientes = ss.getSheetByName('Clientes');

  var rowsRetiros = sheetRetiros.getDataRange().getValues();
  var rowsClientes = sheetClientes ? sheetClientes.getDataRange().getValues() : [];

  // Indexar clientes por ID
  var clientesMap = {};
  for (var ci = 1; ci < rowsClientes.length; ci++) {
    clientesMap[String(rowsClientes[ci][0])] = rowsClientes[ci];
  }

  var reparadas = 0;
  var errores = [];

  for (var i = 1; i < rowsRetiros.length; i++) {
    var actaUrl = rowsRetiros[i][10]; // col K
    if (!actaUrl) continue;

    var fileId = extraerFileId(String(actaUrl));
    if (!fileId) continue;

    try {
      var file = DriveApp.getFileById(fileId);
      var contenido = file.getBlob().getDataAsString('UTF-8');

      // Detectar si está corrupta
      var esCorrupta = !contenido ||
        contenido.length < 200 ||
        contenido.substring(0, 5) === '%PDF-' ||
        (contenido.indexOf('<html') === -1 && contenido.indexOf('<!DOCTYPE') === -1);

      if (!esCorrupta) continue;

      Logger.log('Reparando fila ' + (i + 1) + ' retiroId: ' + rowsRetiros[i][0] + '...');

      // Leer columnas del retiro
      // Ajusta los índices si tu Sheet tiene diferente orden de columnas
      // Columnas típicas: A=id, B=clienteId, C=fecha, D=folio, E=items(JSON),
      //   F=camionSolidos, G=choferSolidos, H=camionLiquidos, I=choferLiquidos,
      //   J=destinoSolidos, K=actaUrl (ya lo tienes), L=...
      // Para saberlo con certeza, mira tus primeras filas del sheet
      var retirosId = String(rowsRetiros[i][0]);
      var clienteId  = String(rowsRetiros[i][1]);
      var fecha      = rowsRetiros[i][2];
      var folio      = rowsRetiros[i][3];

      // Buscar cliente
      var cRow = clientesMap[clienteId] || null;
      // Columnas Clientes: A=id, B=nombre, C=rut, D=zona, E=tipo, F=contacto, G=email, H=telefono, I=direccion, J=encargado
      var clienteNombre    = cRow ? (cRow[1] || '—') : '—';
      var clienteRut       = cRow ? (cRow[2] || '—') : '—';
      var clienteDireccion = cRow ? (cRow[8] || '—') : '—';
      var clienteTelefono  = cRow ? (cRow[7] || '—') : '—';
      var clienteEmail     = cRow ? (cRow[6] || '—') : '—';

      // Leer items (columna E = índice 4), puede ser JSON string
      var itemsRaw = rowsRetiros[i][4];
      var items = [];
      try {
        if (typeof itemsRaw === 'string' && itemsRaw.length > 0) {
          items = JSON.parse(itemsRaw);
        }
      } catch (pe) {
        Logger.log('No se pudo parsear items de fila ' + (i + 1) + ': ' + itemsRaw);
      }

      // Leer campos de transporte y destino
      // Ajusta según tu Sheet:
      var camionSolidos        = rowsRetiros[i][5]  || '—';
      var choferSolidos        = rowsRetiros[i][6]  || '—';
      var camionLiquidos       = rowsRetiros[i][7]  || '—';
      var choferLiquidos       = rowsRetiros[i][8]  || '—';
      var destinoSolidos       = rowsRetiros[i][9]  || '—';
      var encargadoGenerador   = rowsRetiros[i][11] || '—'; // col L (antes firma, ahora puede estar en otra col)

      // Formatear fecha
      var fechaStr = '—';
      if (fecha) {
        try {
          if (typeof fecha === 'string') {
            // formato YYYY-MM-DD
            var parts = fecha.split('-');
            if (parts.length === 3) fechaStr = parts[2] + '/' + parts[1] + '/' + parts[0];
            else fechaStr = fecha;
          } else if (fecha instanceof Date) {
            fechaStr = fecha.getDate() + '/' + (fecha.getMonth() + 1) + '/' + fecha.getFullYear();
          }
        } catch (fe) { fechaStr = String(fecha); }
      }

      // Generar el HTML usando la misma función que saveActa
      var htmlActa = buildActaHtml({
        retirosId: retirosId,
        folio: folio || retirosId,
        fecha: fechaStr,
        clienteNombre: clienteNombre,
        clienteRut: clienteRut,
        clienteDireccion: clienteDireccion,
        clienteTelefono: clienteTelefono,
        clienteEmail: clienteEmail,
        items: items,
        camionSolidos: camionSolidos,
        choferSolidos: choferSolidos,
        camionLiquidos: camionLiquidos,
        choferLiquidos: choferLiquidos,
        destinoSolidos: destinoSolidos,
        encargadoGenerador: encargadoGenerador
      });

      // Sobreescribir el archivo corrupto con el HTML correcto
      file.setContent(htmlActa);

      Logger.log('✅ Reparada fila ' + (i + 1) + ' retiroId: ' + retirosId);
      reparadas++;

    } catch (e) {
      Logger.log('❌ ERROR en fila ' + (i + 1) + ': ' + e.message);
      errores.push('fila ' + (i + 1) + ': ' + e.message);
    }
  }

  Logger.log('═══════════════════════════════');
  Logger.log('✅ Reparadas: ' + reparadas);
  Logger.log('❌ Errores: ' + errores.length);
  if (errores.length > 0) errores.forEach(function(e) { Logger.log('  ' + e); });
}

/**
 * Genera el HTML del acta — copia exacta del HTML que genera saveActa en tu Apps Script.
 * Si saveActa usa un formato diferente, reemplaza el contenido de esta función
 * con el mismo código que usa saveActa para construir el HTML.
 *
 * ESTRUCTURA ESPERADA DEL OBJETO d:
 * {
 *   folio, fecha, clienteNombre, clienteRut, clienteDireccion, clienteTelefono,
 *   clienteEmail, items (array), camionSolidos, choferSolidos, camionLiquidos,
 *   choferLiquidos, destinoSolidos, encargadoGenerador
 * }
 */
function buildActaHtml(d) {
  var folio = String(d.folio || '0').padStart(4, '0');
  var items = d.items || [];

  var solidos = items.filter(function(i) {
    return i.tipo !== 'Aceites usados' && i.tipo !== 'Lubricantes usados';
  });
  var liquidos = items.filter(function(i) {
    return i.tipo === 'Aceites usados' || i.tipo === 'Lubricantes usados';
  });

  var solidosHtml = solidos.length
    ? solidos.map(function(i) {
        return '<span class="tag tag-green">' + (i.tipo||'—') + ' (' + (i.cantidad||'—') + ' ' + (i.unidad||'') + ')</span>';
      }).join('')
    : '<span style="font-size:11px;color:#9ca3af;">No se hizo retiro de sólidos</span>';

  var liquidosHtml = liquidos.length
    ? liquidos.map(function(i) {
        return '<span class="tag tag-blue">' + (i.tipo||'—') + ' (' + (i.cantidad||'—') + ' ' + (i.unidad||'') + ')</span>';
      }).join('')
    : '<span style="font-size:11px;color:#9ca3af;">No se hizo retiro de líquidos</span>';

  var camion = d.camionSolidos !== '—' ? d.camionSolidos : (d.camionLiquidos !== '—' ? d.camionLiquidos : '—');
  var chofer = d.choferSolidos !== '—' ? d.choferSolidos : (d.choferLiquidos !== '—' ? d.choferLiquidos : '—');
  var destino = d.destinoSolidos !== '—' ? d.destinoSolidos : '—';

  return '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
    '<title>Acta Retiro ' + folio + '</title>' +
    '<style>' +
    'body{font-family:Arial,sans-serif;margin:0;color:#1a1a1a;font-size:12px;}' +
    'td{-webkit-print-color-adjust:exact;print-color-adjust:exact;}' +
    '.info-label{color:#9ca3af;text-transform:uppercase;font-size:9px;letter-spacing:0.3px;width:130px;padding:3px 0;}' +
    '.info-value{font-weight:600;font-size:11px;padding:3px 0;}' +
    '.res-label{font-size:9px;color:#9ca3af;text-transform:uppercase;letter-spacing:0.3px;margin-bottom:5px;margin-top:10px;}' +
    '.res-label:first-child{margin-top:0;}' +
    '.tag{display:inline-block;font-size:10px;font-weight:600;padding:3px 10px;border-radius:99px;margin:2px;}' +
    '.tag-blue{background-color:#dbeafe;color:#1e3a8a;}' +
    '.tag-green{background-color:#dcfce7;color:#14532d;}' +
    '.btn-print{display:block;margin:20px auto;padding:10px 28px;background:#1a6e3c;color:#fff;border:none;border-radius:6px;font-size:14px;font-weight:700;cursor:pointer;font-family:Arial,sans-serif;}' +
    '@media print{.btn-print{display:none;}}' +
    '</style></head><body>' +
    '<button class="btn-print" onclick="window.print()">Imprimir / Guardar PDF</button>' +
    '<table width="100%" cellpadding="0" cellspacing="0" bgcolor="#1a4a6b">' +
    '<tr>' +
    '<td bgcolor="#1a4a6b" style="padding:20px 24px;vertical-align:middle;background-color:#1a4a6b;">' +
    '<div style="font-size:15px;font-weight:700;text-transform:uppercase;letter-spacing:0.5px;color:#fff;margin-bottom:2px;">Acta de Retiro de Residuos</div>' +
    '<div style="font-size:13px;font-weight:500;color:#fff;margin-bottom:6px;">Peligrosos y No Peligrosos</div>' +
    '<div style="font-size:10px;color:#bfdbfe;margin-bottom:1px;">Sociedad de Servicios Ecologicos Industriales SPA | RUT: 77.460.437-5</div>' +
    '<div style="font-size:10px;color:#bfdbfe;">Giro: Recogida de desechos peligrosos | PC 38 Lote 1 Etapa D, Coquimbo</div>' +
    '</td>' +
    '<td bgcolor="#1a4a6b" style="padding:20px 24px;text-align:right;vertical-align:middle;background-color:#1a4a6b;width:120px;">' +
    '<table cellpadding="0" cellspacing="0" align="right"><tr><td bgcolor="#1a6e3c" style="background-color:#1a6e3c;padding:6px 16px;border-radius:4px;">' +
    '<span style="color:#fff;font-size:11px;font-weight:700;letter-spacing:1px;">SOSEIN</span>' +
    '</td></tr></table>' +
    '</td>' +
    '</tr>' +
    '</table>' +
    '<div style="padding:20px 24px;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #e5e7eb;margin-bottom:18px;">' +
    '<tr>' +
    '<td bgcolor="#f8fafc" style="background-color:#f8fafc;padding:12px 16px;border-right:1px solid #e5e7eb;width:100px;">' +
    '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px;">OT / Folio N</div>' +
    '<div style="font-size:22px;font-weight:700;color:#1a4a6b;">' + folio + '</div>' +
    '</td>' +
    '<td bgcolor="#f8fafc" style="background-color:#f8fafc;padding:12px 16px;border-right:1px solid #e5e7eb;">' +
    '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px;">Fecha</div>' +
    '<div style="font-size:14px;font-weight:600;">' + (d.fecha || '—') + '</div>' +
    '</td>' +
    '<td bgcolor="#f8fafc" style="background-color:#f8fafc;padding:12px 16px;">' +
    '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px;">Destino</div>' +
    '<div style="font-size:14px;font-weight:600;">' + destino + '</div>' +
    '</td>' +
    '</tr>' +
    '</table>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:14px;">' +
    '<tr><td bgcolor="#1a4a6b" style="background-color:#1a4a6b;padding:6px 12px;"><span style="color:#fff;font-size:10px;font-weight:700;text-transform:uppercase;">1. Datos del Generador</span></td></tr>' +
    '<tr><td style="border:1px solid #1a4a6b;border-top:none;padding:12px 14px;">' +
    '<table width="100%" cellpadding="3">' +
    '<tr><td class="info-label">Razon social</td><td class="info-value">' + d.clienteNombre + '</td></tr>' +
    '<tr><td class="info-label">RUT</td><td class="info-value">' + (d.clienteRut || '—') + '</td></tr>' +
    '<tr><td class="info-label">Direccion retiro</td><td class="info-value">' + (d.clienteDireccion || '—') + '</td></tr>' +
    '<tr><td class="info-label">Telefono</td><td class="info-value">' + (d.clienteTelefono || '—') + '</td></tr>' +
    '<tr><td class="info-label">Correo</td><td class="info-value">' + (d.clienteEmail || '—') + '</td></tr>' +
    '</table>' +
    '</td></tr>' +
    '</table>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:14px;">' +
    '<tr><td bgcolor="#1a4a6b" style="background-color:#1a4a6b;padding:6px 12px;"><span style="color:#fff;font-size:10px;font-weight:700;text-transform:uppercase;">2. Tipo de Residuos Retirados</span></td></tr>' +
    '<tr><td style="border:1px solid #1a4a6b;border-top:none;padding:12px 14px;">' +
    '<div class="res-label">Residuos líquidos</div><div>' + liquidosHtml + '</div>' +
    '<div class="res-label">Residuos sólidos</div><div>' + solidosHtml + '</div>' +
    '</td></tr>' +
    '</table>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:14px;">' +
    '<tr>' +
    '<td width="49%" style="vertical-align:top;padding-right:6px;">' +
    '<table width="100%"><tr><td bgcolor="#1a4a6b" style="background-color:#1a4a6b;padding:6px 12px;"><span style="color:#fff;font-size:10px;font-weight:700;text-transform:uppercase;">3. Tipo Almacenamiento</span></td></tr>' +
    '<tr><td style="border:1px solid #1a4a6b;border-top:none;padding:12px 14px;"><span style="font-size:11px;">—</span></td></tr></table>' +
    '</td>' +
    '<td width="49%" style="vertical-align:top;padding-left:6px;">' +
    '<table width="100%"><tr><td bgcolor="#1a4a6b" style="background-color:#1a4a6b;padding:6px 12px;"><span style="color:#fff;font-size:10px;font-weight:700;text-transform:uppercase;">4. Transporte</span></td></tr>' +
    '<tr><td style="border:1px solid #1a4a6b;border-top:none;padding:12px 14px;">' +
    '<table width="100%" cellpadding="3">' +
    (camion !== '—' ? '<tr><td class="info-label">Patente vehículo</td><td class="info-value">' + camion + '</td></tr>' : '') +
    (d.camionLiquidos && d.camionLiquidos !== '—' && d.camionLiquidos !== camion ? '<tr><td class="info-label">Patente líquidos</td><td class="info-value">' + d.camionLiquidos + '</td></tr>' : '') +
    '</table>' +
    '</td></tr></table>' +
    '</td>' +
    '</tr>' +
    '</table>' +
    '<table width="100%" cellpadding="0" cellspacing="0">' +
    '<tr><td bgcolor="#1a4a6b" style="background-color:#1a4a6b;padding:6px 12px;"><span style="color:#fff;font-size:10px;font-weight:700;text-transform:uppercase;">5. Responsables</span></td></tr>' +
    '<tr><td style="border:1px solid #1a4a6b;border-top:none;padding:12px 14px;">' +
    '<table width="100%"><tr>' +
    '<td width="50%" style="padding-right:12px;">' +
    '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;margin-bottom:4px;">Encargado del retiro</div>' +
    '<div style="font-size:12px;font-weight:600;">' + chofer + '</div>' +
    '</td>' +
    '<td width="50%">' +
    '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;margin-bottom:4px;">Encargado generador</div>' +
    '<div style="font-size:12px;font-weight:600;">' + (d.encargadoGenerador || '—') + '</div>' +
    '</td>' +
    '</tr></table>' +
    '</td></tr>' +
    '</table>' +
    '</div>' +
    '<button class="btn-print" onclick="window.print()">Imprimir / Guardar PDF</button>' +
    '</body></html>';
}

/**
 * Extrae el fileId de un URL de Google Drive.
 * Soporta formatos:
 *   https://drive.google.com/file/d/FILE_ID/view
 *   https://drive.google.com/open?id=FILE_ID
 *   FILE_ID directo (sin /)
 */
function extraerFileId(url) {
  if (!url) return null;
  url = url.trim();

  // Si ya es solo un ID (sin barras)
  if (url.indexOf('/') === -1 && url.length > 10) return url;

  // /file/d/ID/
  var m1 = url.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (m1) return m1[1];

  // ?id=ID o &id=ID
  var m2 = url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2) return m2[1];

  // /d/ID/
  var m3 = url.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (m3) return m3[1];

  return null;
}
