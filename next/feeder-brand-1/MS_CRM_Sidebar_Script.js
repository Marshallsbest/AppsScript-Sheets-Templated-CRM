/**
 * @function openSidebar
 * @description Opens the desktop calling sidebar (same form and library pass-throughs as the web app).
 * @returns {void}
 */
function openSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('MS_CRM_Sidebar')
    .setTitle('MS CRM — Calling');
  SpreadsheetApp.getUi().showSidebar(_themedHtml_(html));
}
