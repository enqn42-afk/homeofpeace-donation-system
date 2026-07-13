function dateKey_(value) {
  if (!value) return '';

  if (value instanceof Date) {
    return Utilities.formatDate(
      value,
      Session.getScriptTimeZone(),
      'yyyy-MM-dd'
    );
  }

  return String(value).trim();
}

function makeKey_(timestamp, rowNum) {
  return Utilities.formatDate(
    new Date(timestamp),
    Session.getScriptTimeZone(),
    'yyyyMMddHHmmss'
  ) + '_' + rowNum;
}

function makeStatusKey_(date, donor, name, qty, unit, photo) {
  return [
    dateKey_(date),
    String(donor || '').trim(),
    String(name || '').trim(),
    String(qty || '').trim(),
    String(unit || '').trim(),
    String(photo || '').trim()
  ].join('||');
}

function getExistingStatusMap_(itemSheet) {
  const last = itemSheet.getLastRow();
  const map = {};

  if (last <= 1) return map;

  const values = itemSheet.getRange(2, 1, last - 1, 12).getValues();

  values.forEach(r => {
    const key = makeStatusKey_(r[0], r[1], r[2], r[3], r[4], r[8]);
    const status = String(r[9] || '').trim();

    if (key && status) map[key] = status;
  });

  return map;
}

function clearItemData_(itemSheet) {
  const last = itemSheet.getLastRow();
  if (last > 1) {
    itemSheet.getRange(2, 1, last - 1, 12).clearContent();
  }
}

function deleteRowsBySourceKey_(sheet, key) {
  const last = sheet.getLastRow();
  if (last <= 1) return;

  const keys = sheet.getRange(2, 12, last - 1, 1).getValues().flat();

  for (let i = keys.length - 1; i >= 0; i--) {
    if (keys[i] === key) {
      sheet.deleteRow(i + 2);
    }
  }
}

function appendRows_(sheet, startCol, rows) {
  if (rows.length === 0) return;

  const last = sheet.getLastRow();
  const colValues = sheet.getRange(2, startCol, Math.max(last - 1, 1), 1).getValues().flat();

  let idx = colValues.findIndex(v => !v);
  let targetRow = idx === -1 ? last + 1 : idx + 2;

  sheet.getRange(targetRow, startCol, rows.length, 2).setValues(rows);
}

function isBlank_(value) {
  return value === '' || value === null || value === undefined;
}

function safeFileName_(name) {
  return String(name)
    .replace(/[\\\/:*?"<>|]/g, '_')
    .replace(/\s+/g, '_');
}

function getEmployeeInfo_(email) {

  if (!email) return '';

  const staffSS = SpreadsheetApp.openById(STAFF_MASTER_ID);
  const sheet = staffSS.getSheetByName('직원명단');

  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {

    const rowEmail = String(values[i][0]).trim();

    if (rowEmail === String(email).trim()) {

      return {
        name: values[i][1],
        team: values[i][2],
        position: values[i][3]
      };

    }

  }

  return {
    name: String(email),
    team: '',
    position: ''
  };

}