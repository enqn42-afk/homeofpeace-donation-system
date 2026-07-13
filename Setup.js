function setup() {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);
  const code = ss.getSheetByName(SHEET_CODE);

  item.getRange(1, 1, 1, ITEM_HEADERS.length).setValues([ITEM_HEADERS]);

  try {
    item.hideColumns(12);
  } catch (e) {}

  code.getRange('M1').setValue('키워드');
  code.getRange('N1').setValue('추천후원품종류');
  code.getRange('P1').setValue('품명키워드');
  code.getRange('Q1').setValue('추천단위');

  setTypeDropdown();
  setAmountFormula(2, 1000);

  SpreadsheetApp.getUi().alert('초기설정 완료');
}

function setTypeDropdown() {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);
  const code = ss.getSheetByName(SHEET_CODE);

  const last = code.getLastRow();
  if (last <= 1) return;

  const range = code.getRange(2, 1, last - 1, 1);

  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(range, true)
    .setAllowInvalid(false)
    .build();

  item.getRange(2, 6, 1000, 1).setDataValidation(rule);
}

function setAmountFormula(startRow, count) {
  const ss = ss_();
  const item = ss.getSheetByName(SHEET_ITEMS);

  item.getRange(startRow, 8, count, 1).setFormulaR1C1(
    '=IF(AND(RC[-4]<>"",RC[-1]<>""),RC[-4]*RC[-1],"")'
  );
}