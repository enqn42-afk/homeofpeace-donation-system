function splitSelected() {
  const sheet = SpreadsheetApp.getActiveSheet();

  if (sheet.getName() !== SHEET_RAW) {
    SpreadsheetApp.getUi().alert('접수원본 시트에서 실행하세요.');
    return;
  }

  const row = sheet.getActiveCell().getRow();
  if (row <= 1) return;

  const count = splitRow(row);

  SpreadsheetApp.getUi().alert('품목분리 완료: ' + count + '건');
}

function splitAll() {
  const ss = ss_();
  const raw = ss.getSheetByName(SHEET_RAW);
  const item = ss.getSheetByName(SHEET_ITEMS);

  const oldStatusMap = getExistingStatusMap_(item);

  clearItemData_(item);

  let rows = [];

  for (let r = 2; r <= raw.getLastRow(); r++) {
    const parsedRows = buildRowsFromRawRow_(raw, r, oldStatusMap);
    rows = rows.concat(parsedRows);
  }

  if (rows.length === 0) {
    SpreadsheetApp.getUi().alert('생성할 품목이 없습니다.');
    return;
  }

  item.getRange(2, 1, rows.length, 12).setValues(rows);
  recommendRows(2, rows.length);
  setAmountFormula(2, rows.length);

  SpreadsheetApp.getUi().alert('품목분리 완료: ' + rows.length + '건');
}

function splitRow(rowNum) {
  const ss = ss_();
  const raw = ss.getSheetByName(SHEET_RAW);
  const item = ss.getSheetByName(SHEET_ITEMS);

  const oldStatusMap = getExistingStatusMap_(item);
  const rows = buildRowsFromRawRow_(raw, rowNum, oldStatusMap);

  if (rows.length === 0) return 0;

  const sourceKey = rows[0][11];
  deleteRowsBySourceKey_(item, sourceKey);

  const start = item.getLastRow() + 1;
  item.getRange(start, 1, rows.length, 12).setValues(rows);

  recommendRows(start, rows.length);
  setAmountFormula(start, rows.length);

  return rows.length;
}

function buildRowsFromRawRow_(raw, rowNum, oldStatusMap) {
  const v = raw.getRange(rowNum, 1, 1, raw.getLastColumn()).getValues()[0];

  const timestamp = v[0];
  const donor = v[2];
  const content = v[3];
  const note = v[4];
  const photo = v[5];

  if (!timestamp || !donor || !content) return [];

  const date = dateKey_(timestamp);
  const sourceKey = makeKey_(timestamp, rowNum);
  const parsed = parseContent_(content);

  return parsed.map(p => {
    const statusKey = makeStatusKey_(date, donor, p.name, p.qty, p.unit, photo);
    const oldStatus = oldStatusMap[statusKey] || STATUS_WAITING;

    return [
      date,
      donor,
      p.name,
      p.qty,
      p.unit,
      '',
      '',
      '',
      photo,
      oldStatus,
      note,
      sourceKey
    ];
  });
}

function parseContent_(text) {
  return String(text)
    .split(/\r?\n/)
    .map(s => s.trim())
    .filter(Boolean)
    .map(line => {
      const cleaned = line
        .replace(/후원해주셨습니다/g, '')
        .replace(/수령했습니다/g, '')
        .replace(/후원/g, '')
        .replace(/입니다/g, '')
        .trim();

      const m = cleaned.match(/^(.+?)\s*([0-9]+)\s*([가-힣A-Za-z]+)$/);

      if (!m) {
        return { name: cleaned, qty: '', unit: '' };
      }

      return {
        name: m[1].trim(),
        qty: Number(m[2]),
        unit: normalizeUnit_(m[3].trim())
      };
    });
}

function normalizeUnit_(unit) {
  const map = {
    '상자': '박스',
    'box': '박스',
    'BOX': '박스',
    '컨티': '콘티',
    '봉': '봉지',
    'kg': 'Kg',
    'KG': 'Kg'
  };

  return map[unit] || unit;
}