function showUploadDialog() {
  const html = HtmlService.createHtmlOutputFromFile('html/UploadDialog')
    .setWidth(400)
    .setHeight(200);
  SpreadsheetApp.getUi().showModalDialog(html, 'Upload a PDF');
}