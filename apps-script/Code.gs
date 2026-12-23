// 貼到試算表「擴充功能 → Apps Script」，部署成網頁應用程式（執行身分：我；存取權：任何人）。
// 只輸出 FIELDS 列出的欄位；備註、取消條件含地址與訂房細節，預設不公開。
const FIELDS = ['日期', '住宿', '人數', '行程', '景點', '金額', '入住/退房'];

function doGet() {
  const days = SpreadsheetApp.getActive().getSheets()
    .filter(s => /^\d{1,2}-\d{1,2}$/.test(s.getName())) // 每日分頁：12-25、1-4…
    .map(s => {
      const day = {};
      s.getDataRange().getDisplayValues().forEach(([k, v]) => {
        if (FIELDS.includes(k.trim())) day[k.trim()] = v;
      });
      return day;
    });
  return ContentService
    .createTextOutput(JSON.stringify({ updated: new Date().toISOString(), days }))
    .setMimeType(ContentService.MimeType.JSON);
}
