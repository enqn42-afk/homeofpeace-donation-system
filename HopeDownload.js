function openHopeDownloadDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Download')
    .setWidth(560)
    .setHeight(650);

  SpreadsheetApp.getUi().showModalDialog(html, '희망이음 엑셀 다운로드');
}

function getHopeDownloadGroups() {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);
  const last = item.getLastRow();

  if (last <= 1) return [];

  const values = item.getRange(2, 1, last - 1, 12).getValues();
  const groups = {};

  values.forEach((r, i) => {
    const date = dateKey_(r[0]);
    const donor = String(r[1] || '').trim();
    const name = r[2];
    const qty = r[3];
    const unit = r[4];
    const type = r[5];
    const price = r[6];
    const status = String(r[9] || '').trim();

    if (status !== STATUS_WAITING) return;
    if (isBlank_(date) || isBlank_(donor) || isBlank_(name) || isBlank_(qty) || isBlank_(unit) || isBlank_(type) || isBlank_(price)) return;

    const key = date + '||' + donor;

    if (!groups[key]) {
      groups[key] = {
        key,
        date,
        donor,
        count: 0,
        amount: 0
      };
    }

    groups[key].count++;
    groups[key].amount += Number(r[7] || qty * price || 0);
  });

  return Object.values(groups);
}

function createHopeExcelForGroup(groupKey) {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);

  const typeMap = getCodeMap_(1, 2);
  const unitMap = getCodeMap_(4, 5);

  const [targetDate, targetDonor] = groupKey.split('||');

  const last = item.getLastRow();
  const values = item.getRange(2, 1, last - 1, 12).getValues();

  const rowsForExcel = [];
  const updateRows = [];
  const errors = [];

  values.forEach((r, i) => {
    const rowNum = i + 2;

    const date = dateKey_(r[0]);
    const donor = String(r[1] || '').trim();
    const name = r[2];
    const qty = r[3];
    const unit = r[4];
    const type = r[5];
    const price = r[6];
    const amount = r[7] || qty * price;
    const status = String(r[9] || '').trim();

    if (date !== targetDate) return;
    if (donor !== targetDonor) return;
    if (status !== STATUS_WAITING) return;

    if (isBlank_(name)) errors.push(rowNum + '행 품명 없음');
    if (isBlank_(qty)) errors.push(rowNum + '행 수량 없음');
    if (isBlank_(unit)) errors.push(rowNum + '행 단위 없음');
    if (isBlank_(type)) errors.push(rowNum + '행 후원품종류 없음');
    if (isBlank_(price)) errors.push(rowNum + '행 단가 없음');

    const typeCode = typeMap[type];
    const hopeUnit = convertUnit_(unit);
    const unitCode = unitMap[hopeUnit];

    if (type && !typeCode) errors.push(rowNum + '행 후원품종류 코드 없음: ' + type);
    if (unit && !unitCode) errors.push(rowNum + '행 단위 코드 없음: ' + unit);

    if (errors.length > 0) return;

    rowsForExcel.push([
      '05',
      typeCode,
      name,
      name,
      unitCode,
      qty,
      price,
      amount,
      '1'
    ]);

    updateRows.push(rowNum);
  });

  if (errors.length > 0) {
    throw new Error(errors.slice(0, 20).join('\n'));
  }

  if (rowsForExcel.length === 0) {
    throw new Error('다운로드할 대기 자료가 없습니다.');
  }

  const fileName = '희망이음_' + safeFileName_(targetDate + '_' + targetDonor) + '.xlsx';
  const result = createXlsxBase64_(fileName, rowsForExcel);

  updateRows.forEach(rowNum => {
    item.getRange(rowNum, 10).setValue(STATUS_DOWNLOADED);
  });

  return result;
}

function createXlsxBase64_(fileName, dataRows) {
  const temp = SpreadsheetApp.create(fileName.replace('.xlsx', ''));
  const sheet = temp.getSheets()[0];

  // 희망이음 업로드 양식 헤더 그대로
  sheet.getRange(1, 1, 1, 9).setValues([[
    '후원품유형(B열)',
    '후원품종류(D열)',
    '내역',
    '품명',
    '단위(F열)',
    '수량',
    '단가',
    '금액',
    '지정구분(H열)'
  ]]);

  // 코드값 앞자리 0 유지용 변환
  const output = dataRows.map(r => [
    String(r[0]).padStart(2, '0'),   // 후원품유형: 05
    String(r[1]).padStart(6, '0'),   // 후원품종류: 040001
    r[2],                            // 내역
    r[3],                            // 품명
    String(r[4]).padStart(6, '0'),   // 단위: 050017
    r[5],                            // 수량
    r[6],                            // 단가
    r[7],                            // 금액
    String(r[8])                     // 지정구분
  ]);

  // 전체 범위를 텍스트 서식으로 먼저 지정
  sheet.getRange(1, 1, output.length + 1, 9).setNumberFormat('@');

  // 데이터 입력
  sheet.getRange(2, 1, output.length, 9).setValues(output);

  SpreadsheetApp.flush();

  const exportUrl =
    'https://docs.google.com/spreadsheets/d/' +
    temp.getId() +
    '/export?format=xlsx';

  const response = UrlFetchApp.fetch(exportUrl, {
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
    }
  });

  const blob = response.getBlob().setName(fileName);

  DriveApp.getFileById(temp.getId()).setTrashed(true);

  return {
    fileName,
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    base64: Utilities.base64Encode(blob.getBytes())
  };
}

function getCodeMap_(nameCol, codeCol) {
  const ss = ss_();
  const code = ss.getSheetByName(SHEET_CODE);
  const last = code.getLastRow();

  const map = {};
  if (last <= 1) return map;

  const names = code.getRange(2, nameCol, last - 1, 1).getValues().flat();
  const codes = code.getRange(2, codeCol, last - 1, 1).getDisplayValues().flat();

  names.forEach((n, i) => {
    if (n && codes[i]) {
      map[String(n).trim()] = String(codes[i]).trim();
    }
  });

  return map;
}

function convertUnit_(unit) {
  const map = {
    '콘티': '망',
    '컨티': '망',
    '상자': '박스'
  };

  return map[String(unit).trim()] || String(unit).trim();
}