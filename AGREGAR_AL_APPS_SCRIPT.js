// ============================================================
// INSTRUCCIONES:
// 1. En el Apps Script, en el doPost (cerca de la línea 50),
//    agrega ANTES del return final:
//
//    if (action === 'appendFirma') return appendFirma(data);
//
// 2. Pega esta función en cualquier lugar del script (al final):
// ============================================================

function appendFirma(d) {
  try {
    var retirosId = String(d.retirosId);
    var firmaBase64 = d.firmaBase64;
    if (!retirosId || !firmaBase64) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Faltan datos' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Buscar el retiro en la hoja Retiros para obtener el actaUrl
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetRetiros = ss.getSheetByName('Retiros');
    var rows = sheetRetiros.getDataRange().getValues();
    var actaUrl = null;
    var actaFileId = null;

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === retirosId) {
        actaUrl = rows[i][10]; // columna K = actaUrl (índice 10)
        break;
      }
    }

    if (!actaUrl) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'No se encontró el acta para ese retiro' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Extraer el fileId de la URL de Google Drive
    // La URL tiene la forma: https://drive.google.com/file/d/FILE_ID/view
    var match = actaUrl.match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (!match) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'URL del acta inválida: ' + actaUrl }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    actaFileId = match[1];

    // Obtener el archivo HTML del acta
    var file = DriveApp.getFileById(actaFileId);
    var htmlContent = file.getBlob().getDataAsString();

    // Construir el bloque HTML de la firma
    var fechaFirma = Utilities.formatDate(new Date(), 'America/Santiago', 'dd/MM/yyyy HH:mm');
    var firmaHtml = '\n<!-- FIRMA DIGITAL -->\n' +
      '<div style="margin:28px 24px 20px;border-top:2px solid #e5e7eb;padding-top:20px;">' +
      '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;letter-spacing:0.5px;margin-bottom:10px;font-family:Arial,sans-serif;">Firma del Encargado Generador</div>' +
      '<img src="data:image/png;base64,' + firmaBase64 + '" style="max-width:280px;max-height:120px;display:block;border:1px solid #e5e7eb;border-radius:6px;padding:6px;background:#fff;">' +
      '<div style="font-size:9px;color:#6b7280;margin-top:8px;font-family:Arial,sans-serif;">Firmado digitalmente el ' + fechaFirma + '</div>' +
      '</div>\n';

    // Insertar la firma antes del cierre de </body>
    // Si ya hay una firma previa, reemplazarla
    if (htmlContent.indexOf('<!-- FIRMA DIGITAL -->') !== -1) {
      // Reemplazar firma existente
      htmlContent = htmlContent.replace(/<!-- FIRMA DIGITAL -->[\s\S]*?<\/div>\n/,
        firmaHtml.replace('<!-- FIRMA DIGITAL -->\n', ''));
    } else {
      // Insertar antes de </body>
      htmlContent = htmlContent.replace('</body>', firmaHtml + '</body>');
    }

    // Guardar el archivo actualizado
    file.setContent(htmlContent);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (e) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: e.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
