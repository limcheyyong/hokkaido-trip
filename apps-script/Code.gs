// 貼到試算表「擴充功能 → Apps Script」，部署成網頁應用程式（執行身分：我；存取權：任何人）。
// 輸出整份試算表（每個分頁的顯示值），網址拿到的人看得到全部內容。
function doGet() {
  const sheets = SpreadsheetApp.getActive().getSheets().map(s => ({
    name: s.getName(),
    rows: s.getDataRange().getDisplayValues(),
  }));
  return ContentService
    .createTextOutput(JSON.stringify({ updated: new Date().toISOString(), sheets }))
    .setMimeType(ContentService.MimeType.JSON);
}
