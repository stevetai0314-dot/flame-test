// 阻燃帶燃燒測試 — Google Apps Script
// 部署方式：擴充功能 → Apps Script → 部署 → 新增部署
// 類型：網頁應用程式 | 執行者：我 | 存取權：任何人
//
// 欄位對應：
//   D 是否覆測  E 編號  F 餘燄(s)  G 滴燄(s)  H 燃燒長度(cm)
//   J 加工時間  N 測試日期

function doPost(e) {
  try {
    var d   = JSON.parse(e.postData.contents);
    var s   = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var row = s.getLastRow() + 1;

    s.getRange(row, 4).setValue(d.isRetest);    // D
    s.getRange(row, 5).setValue(d.displayNum);  // E
    s.getRange(row, 6).setValue(d.flameSec);    // F
    s.getRange(row, 7).setValue(d.dripSec);     // G
    s.getRange(row, 8).setValue(d.burnLength);  // H
    s.getRange(row, 10).setValue(d.procDate);   // J
    s.getRange(row, 14).setValue(d.testDate);   // N

    return ContentService.createTextOutput('OK');
  } catch (err) {
    return ContentService.createTextOutput('ERR: ' + err.message);
  }
}
