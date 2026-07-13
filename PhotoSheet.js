/****************************************************
 * PhotoSheet.gs
 * 사진대지 생성
 * A4 가로 / 3열 / 사진 아래 번호 / 제목: 0월 후원물품 사진대지
 ****************************************************/

function createPhotoSheetByMonth() {
  const ui = SpreadsheetApp.getUi();

  const res = ui.prompt(
    '사진대지 생성',
    '생성할 월을 입력하세요. 예: 2026-07',
    ui.ButtonSet.OK_CANCEL
  );

  if (res.getSelectedButton() !== ui.Button.OK) return;

  const targetMonth = res.getResponseText().trim();

  if (!/^\d{4}-\d{2}$/.test(targetMonth)) {
    ui.alert('월 형식이 올바르지 않습니다. 예: 2026-07');
    return;
  }

  createPhotoOnlySheet_(targetMonth);
}

function createPhotoOnlySheet_(targetMonth) {
  const ss = ss_();
  const itemSheet = ss.getSheetByName(SHEET_ITEMS);

  const sheetName = '사진대지_' + targetMonth;
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
    sheet.getImages().forEach(img => img.remove());
  }

  const last = itemSheet.getLastRow();

  if (last <= 1) {
    SpreadsheetApp.getUi().alert('품목분리 자료가 없습니다.');
    return;
  }

  const values = itemSheet.getRange(2, 1, last - 1, 12).getValues();

  const groups = {};
  const updateRows = [];

  values.forEach((r, i) => {
    const rowNum = i + 2;

    const date = dateKey_(r[0]);
    const donor = String(r[1] || '').trim();
    const photo = String(r[8] || '').trim();
    const status = String(r[9] || '').trim();

    if (!date.startsWith(targetMonth)) return;
    if (status !== STATUS_DOWNLOADED) return;
    if (!photo) return;

    const key = date + '||' + donor + '||' + photo;

    if (!groups[key]) {
      groups[key] = {
        date,
        donor,
        photo,
        rows: []
      };
    }

    groups[key].rows.push(rowNum);
  });

  const list = Object.values(groups);

  if (list.length === 0) {
    SpreadsheetApp.getUi().alert(
      targetMonth + ' 사진대지 생성 대상이 없습니다.\n\n' +
      '조건: 처리상태가 다운로드완료이고 사진링크가 있는 자료'
    );
    return;
  }

  setupA4LandscapePhotoLayout_(sheet, targetMonth);

  list.forEach((group, index) => {
    const pos = getA4PhotoPosition_(index);

    insertPhotoOnly_(sheet, group.photo, pos.col, pos.imageRow);

    sheet.getRange(pos.labelRow, pos.col)
      .setValue(index + 1)
      .setFontSize(13)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true);

    group.rows.forEach(rowNum => {
      itemSheet.getRange(rowNum, 10).setValue(STATUS_PHOTO_DONE);
      updateRows.push(rowNum);
    });
  });

  SpreadsheetApp.getUi().alert(
    '사진대지 생성 완료\n\n' +
    '월: ' + targetMonth + '\n' +
    '사진: ' + list.length + '장'
  );
}

function setupA4LandscapePhotoLayout_(sheet, targetMonth) {
  const monthText = Number(targetMonth.split('-')[1]) + '월 후원물품 사진대지';

  // A4 가로 느낌: 3열 배치
  sheet.setFrozenRows(1);

  // 3열 사진 배치용
  sheet.setColumnWidth(1, 250);
  sheet.setColumnWidth(2, 250);
  sheet.setColumnWidth(3, 250);

  // 여백용 열은 작게
  for (let c = 4; c <= 10; c++) {
    sheet.setColumnWidth(c, 20);
  }

  // 전체 기본 행 높이
  for (let r = 1; r <= 100; r++) {
    sheet.setRowHeight(r, 24);
  }

  // 제목
  sheet.getRange(1, 1, 1, 3).merge();
  sheet.getRange(1, 1)
    .setValue(monthText)
    .setFontSize(20)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBackground('#ffffff');

  sheet.setRowHeight(1, 45);

  sheet.getRange('A:C')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true)
    .setFontFamily('Arial');

  // 인쇄 설정 비슷하게
  sheet.setHiddenGridlines(true);
}

function getA4PhotoPosition_(index) {
  // A4 가로 / 3열 / 사진 아래 번호
  // 한 사진 블록: 사진 7행 + 번호 1행 + 간격 1행
  const col = (index % 3) + 1;
  const rowBlock = Math.floor(index / 3);

  const blockHeight = 9;
  const startRow = 3 + rowBlock * blockHeight;

  return {
    col: col,
    imageRow: startRow,
    labelRow: startRow + 7
  };
}

function insertPhotoOnly_(sheet, photoUrl, col, row) {
  const fileId = extractDriveFileId_(photoUrl);

  const imageRange = sheet.getRange(row, col, 7, 1);
  imageRange
    .merge()
    .setBorder(true, true, true, true, true, true)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  if (!fileId) {
    imageRange.setValue('사진 없음');
    return;
  }

  try {
    const blob = DriveApp.getFileById(fileId).getBlob();
    const img = sheet.insertImage(blob, col, row);

    img.setWidth(235);
    img.setHeight(165);
  } catch (e) {
    imageRange.setValue('사진 불러오기 실패');
  }
}

function extractDriveFileId_(url) {
  if (!url) return '';

  const text = String(url);

  let match = text.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = text.match(/open\?id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  return '';
}