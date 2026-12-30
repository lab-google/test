// Google Apps Script：直接讀取 Google Drive 上的「組織圖.xlsx」（免公開連結、可限制僅本人或公司網域開啟）
// 使用方式：
// 1. 前往 https://script.google.com/ 建立新專案。
// 2. 將此內容貼入 Code.gs。
// 3. 新增一個 HTML 檔案命名為 Index（不要重複 .html），貼入 Index.html 全部內容。
// 4. 點「部署」→「新增部署作業」→ 類型選「網頁應用程式」，設定執行身分與存取權限（建議僅限自己或公司成員）。

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('業務組織圖｜2027 台積電駐廠人員遴選')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getXlsxBase64() {
  var fileId = PropertiesService.getScriptProperties().getProperty('GDRIVE_FILE_ID');
  if (!fileId) throw new Error('尚未在指令碼屬性設定 GDRIVE_FILE_ID');
  var file = DriveApp.getFileById(fileId);
  var blob = file.getBlob();
  return {
    name: file.getName(),
    updated: file.getLastUpdated().toISOString(),
    base64: Utilities.base64Encode(blob.getBytes()),
  };
}
