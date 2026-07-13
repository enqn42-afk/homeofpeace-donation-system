const SS_ID = '1tn7nXCrEbYenX35RDXZqC_QEJbIEyvmpp118aiLQTFQ';

const SHEET_RAW = '접수원본';
const SHEET_ITEMS = '품목분리';
const SHEET_CODE = '코드';

const STATUS_WAITING = '대기';
const STATUS_DOWNLOADED = '다운로드완료';
const STATUS_REGISTERED = '희망이음등록완료';
const STATUS_PHOTO_DONE = '사진대지완료';

const ITEM_HEADERS = [
  '접수일', '후원자', '품명', '수량', '단위',
  '후원품종류', '단가', '금액', '사진링크',
  '처리상태', '비고', '원본키'
];

function ss_() {
  return SpreadsheetApp.openById(SS_ID);
}

const DONATION_CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/AAAA1QppboE/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=sRVNdm17WRioYyFYV3oHAVCSWj50x-pnAp_l5TRQ6Is';
const STAFF_MASTER_ID = '1VXoU_K2XVZg8qCz1sPm8CgemVeNqgIfqbXkqQYD3ZTE';