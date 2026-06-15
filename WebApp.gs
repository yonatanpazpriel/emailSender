function doGet() {
  ensureSheets_();
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('CMT Judge Recruitment Emailer')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}
