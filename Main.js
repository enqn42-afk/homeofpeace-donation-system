function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('후원관리')
    .addItem('초기설정', 'setup')
    .addSeparator()
    .addItem('접수원본 → 품목분리', 'splitAll')
    .addItem('선택 행만 품목분리', 'splitSelected')
    .addSeparator()
    .addItem('자동추천 실행', 'recommendAll')
    .addItem('추천사전 학습', 'learnDict')
    .addSeparator()
    .addItem('희망이음 엑셀 다운로드', 'openHopeDownloadDialog')
    .addItem('사진대지 생성', 'createPhotoSheetByMonth')
    .addToUi();
}

function onFormSubmit(e) {
  if (!e || !e.range) return;
  if (e.range.getSheet().getName() !== SHEET_RAW) return;

  splitRow(e.range.getRow());
  sendDonationChatNotice(e.range.getRow());
}