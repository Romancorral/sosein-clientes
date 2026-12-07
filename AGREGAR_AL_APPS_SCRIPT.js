// ============================================================
// INSTRUCCIONES PARA ACTUALIZAR APPS SCRIPT
// ============================================================
//
// PASO 1 — En el doPost, busca el bloque de if(action===...) y agrega:
//
//   if (action === 'saveFirmaTemp') return saveFirmaTemp(data);
//
//   (Si tienes "if (action === 'appendFirma') return appendFirma(data);"
//    puedes dejarlo o eliminarlo, ya no se usa desde la app)
//
// PASO 2 — Pega las tres funciones de abajo al final del script
//
// PASO 3 — Ejecuta manualmente la función "instalarTrigger" UNA sola vez:
//   - Haz clic en el menú desplegable junto al botón ▶ Run
//   - Selecciona "instalarTrigger"
//   - Haz clic en ▶ Run
//   - Acepta los permisos si te pide
//   - Solo necesitas hacer esto UNA VEZ
//
// PASO 4 — Publica el Apps Script como webapp (Deploy > Manage deployments
//          > editar versión existente > nueva versión > Deploy)
// ============================================================


// FUNCIÓN 1: Guarda la firma temporalmente en la columna L de Retiros
// Responde en <1 segundo — sin timeouts
function saveFirmaTemp(d) {
  try {
    var retirosId = String(d.retirosId);
    var firmaBase64 = d.firmaBase64;
    if (!retirosId || !firmaBase64) {
      return jsonResp({ ok: false, error: 'Faltan datos' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Retiros');
    var rows = sheet.getDataRange().getValues();

    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === retirosId) {
        // Columna L (índice 11) = firma pendiente
        sheet.getRange(i + 1, 12).setValue('PENDING:' + firmaBase64);
        return jsonResp({ ok: true });
      }
    }

    return jsonResp({ ok: false, error: 'Retiro no encontrado' });
  } catch (e) {
    return jsonResp({ ok: false, error: e.toString() });
  }
}


// FUNCIÓN 2: Procesa firmas pendientes y las escribe al acta HTML
// Llamada automáticamente cada minuto por el trigger
function processFirmas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Retiros');
  var rows = sheet.getDataRange().getValues();

  for (var i = 1; i < rows.length; i++) {
    var pendiente = String(rows[i][11] || ''); // columna L
    if (pendiente.indexOf('PENDING:') !== 0) continue;

    var firmaBase64 = pendiente.substring('PENDING:'.length);
    var actaUrl = rows[i][10]; // columna K
    var retirosId = String(rows[i][0]);

    if (!actaUrl) {
      // Sin acta: limpiar pendiente igual
      sheet.getRange(i + 1, 12).setValue('');
      continue;
    }

    try {
      var match = actaUrl.match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (!match) {
        sheet.getRange(i + 1, 12).setValue('ERROR: URL inválida');
        continue;
      }

      var oldFile = DriveApp.getFileById(match[1]);
      var htmlContent = oldFile.getBlob().getDataAsString('UTF-8');
      var folder = oldFile.getParents().next();
      var fileName = oldFile.getName();

      var fechaFirma = Utilities.formatDate(new Date(), 'America/Santiago', 'dd/MM/yyyy HH:mm');
      var firmaHtml = '\n<!-- FIRMA DIGITAL -->\n' +
        '<div style="margin:28px 24px 20px;border-top:2px solid #e5e7eb;padding-top:20px;">' +
        '<div style="font-size:9px;color:#9ca3af;text-transform:uppercase;letter-spacing:0.5px;margin-bottom:10px;font-family:Arial,sans-serif;">Firma del Encargado Generador</div>' +
        '<img src="data:image/jpeg;base64,' + firmaBase64 + '" style="max-width:280px;max-height:120px;display:block;border:1px solid #e5e7eb;border-radius:6px;padding:6px;background:#fff;">' +
        '<div style="font-size:9px;color:#6b7280;margin-top:8px;font-family:Arial,sans-serif;">Firmado digitalmente el ' + fechaFirma + '</div>' +
        '</div>\n';

      // Reemplazar firma existente o insertar antes de </body>
      if (htmlContent.indexOf('<!-- FIRMA DIGITAL -->') !== -1) {
        htmlContent = htmlContent.replace(/\n<!-- FIRMA DIGITAL -->[\s\S]*?<\/div>\n/, firmaHtml);
      } else {
        htmlContent = htmlContent.replace('</body>', firmaHtml + '</body>');
      }

      // Crear archivo nuevo (evita corrupción de setContent)
      var newBlob = Utilities.newBlob(htmlContent, MimeType.HTML, fileName);
      var newFile = folder.createFile(newBlob);
      var newUrl = 'https://drive.google.com/file/d/' + newFile.getId() + '/view';

      // Actualizar URL en Sheets y limpiar pendiente
      sheet.getRange(i + 1, 11).setValue(newUrl); // columna K = nueva URL
      sheet.getRange(i + 1, 12).setValue('');      // columna L = limpiar
      oldFile.setTrashed(true);

    } catch (e) {
      sheet.getRange(i + 1, 12).setValue('ERROR: ' + e.toString());
    }
  }
}


// FUNCIÓN 3: Instala el trigger de tiempo (ejecutar UNA sola vez manualmente)
function instalarTrigger() {
  // Eliminar triggers previos de processFirmas para no duplicar
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'processFirmas') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  // Crear trigger que corre cada minuto
  ScriptApp.newTrigger('processFirmas')
    .timeBased()
    .everyMinutes(1)
    .create();
  Logger.log('Trigger instalado: processFirmas cada 1 minuto');
}


// Helper interno
function jsonResp(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
