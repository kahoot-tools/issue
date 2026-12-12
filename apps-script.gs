// Kahoot 系統異常快速通報：把網頁送來的資料寫進這份試算表的「通報紀錄」分頁
const SHEET_NAME = '通報紀錄';
const HEADERS = ['送出時間', '遊戲場合', '日期', '時間', '租借方案', '提前開好遊戲待機', '發生時機', '異常狀況', '異常說明', '裝置資訊', '處理狀態'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet_();
    const clean = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, 500);
    sh.appendRow([
      new Date(),
      clean(d.occ), clean(d.date), clean(d.time), clean(d.plan), clean(d.pre),
      clean(d.when), clean(d.what), clean(d.note), clean(d.ua), '未處理'
    ]);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#4fb3e8');
    return sh;
  }
  // 舊版表頭沒有「異常說明」欄時，自動在「異常狀況」後面插入一欄
  if (sh.getRange(1, 9).getValue() !== '異常說明') {
    sh.insertColumnAfter(8);
    sh.getRange(1, 9).setValue('異常說明').setFontWeight('bold').setBackground('#4fb3e8');
  }
  return sh;
}
