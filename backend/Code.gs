/**
 * CASETA CONTROL DE ACCESOS — API Google Apps Script + Google Sheets
 * Desarrollado por Triskel
 */
const SHEET_ACCESOS = 'Bitacora_Accesos';
const HEADERS_ACCESOS = [
  'ID_Acceso', 'Fecha', 'Hora_Entrada', 'Hora_Salida', 'Estatus',
  'Tipo', 'Nombre', 'Empresa', 'Placas', 'Anfitrion', 'Gafete', 'Motivo'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheet = getSheet_();
    if (body.action === 'registrarEntrada') {
      const d = body.payload || {};
      sheet.appendRow([
        d.id || ('ACC-' + Date.now()), d.fecha || '', d.horaEntrada || '', '',
        'EN_PLANTA', d.tipo || 'Visitante', d.nombre || '', d.empresa || '',
        d.placas || '', d.anfitrion || '', d.gafete || '', d.motivo || ''
      ]);
      return json_({ ok: true });
    }
    if (body.action === 'registrarSalida') {
      const id = String((body.payload || {}).id || '');
      const horaSalida = String((body.payload || {}).horaSalida || '');
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === id) {
          sheet.getRange(i + 1, 4).setValue(horaSalida);
          sheet.getRange(i + 1, 5).setValue('SALIO');
          break;
        }
      }
      return json_({ ok: true });
    }
    return json_({ ok: true, filas: sheet.getLastRow() - 1 });
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET_ACCESOS);
  if (!s) {
    s = ss.insertSheet(SHEET_ACCESOS);
    s.getRange(1, 1, 1, HEADERS_ACCESOS.length).setValues([HEADERS_ACCESOS])
      .setBackground('#0F172A').setFontColor('#FFFFFF').setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
