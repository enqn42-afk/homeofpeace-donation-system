function recommendAll() {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);
  const last = item.getLastRow();

  if (last <= 1) return;

  recommendRows(2, last - 1);
  SpreadsheetApp.getUi().alert('자동추천 완료');
}

function recommendRows(startRow, rowCount) {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);

  const typeDict = getDict_(13, 14);
  const unitDict = getDict_(16, 17);

  const values = item.getRange(startRow, 1, rowCount, 12).getValues();

  values.forEach((r, i) => {
    const row = startRow + i;
    const name = String(r[2] || '').trim();

    if (!name) return;

    if (!r[5]) {
      const type = findRecommend_(name, typeDict);
      if (type) item.getRange(row, 6).setValue(type);
    }

    if (!r[4]) {
      const unit = findRecommend_(name, unitDict);
      if (unit) item.getRange(row, 5).setValue(unit);
    }
  });
}

function learnDict() {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);
  const code = ss.getSheetByName(SHEET_CODE);

  const last = item.getLastRow();
  if (last <= 1) return;

  const values = item.getRange(2, 1, last - 1, 12).getValues();

  const typeDict = getDict_(13, 14);
  const unitDict = getDict_(16, 17);

  const typeRows = [];
  const unitRows = [];

  values.forEach(r => {
    const name = String(r[2] || '').trim();
    const unit = String(r[4] || '').trim();
    const type = String(r[5] || '').trim();

    if (name && type && !typeDict[name]) {
      typeRows.push([name, type]);
      typeDict[name] = type;
    }

    if (name && unit && !unitDict[name]) {
      unitRows.push([name, unit]);
      unitDict[name] = unit;
    }
  });

  appendRows_(code, 13, typeRows);
  appendRows_(code, 16, unitRows);

  SpreadsheetApp.getUi().alert(
    '학습 완료\n후원품종류: ' + typeRows.length + '건\n단위: ' + unitRows.length + '건'
  );
}

function getDict_(keyCol, valueCol) {
  const ss = ss_();
  const code = ss.getSheetByName(SHEET_CODE);
  const last = code.getLastRow();

  const dict = {};
  if (last <= 1) return dict;

  const keys = code.getRange(2, keyCol, last - 1, 1).getValues().flat();
  const values = code.getRange(2, valueCol, last - 1, 1).getValues().flat();

  keys.forEach((k, i) => {
    if (k && values[i]) {
      dict[String(k).trim()] = String(values[i]).trim();
    }
  });

  return dict;
}

function findRecommend_(name, dict) {
  if (dict[name]) return dict[name];

  for (const key of Object.keys(dict)) {
    if (String(name).includes(key) || key.includes(String(name))) {
      return dict[key];
    }
  }

  return '';
}