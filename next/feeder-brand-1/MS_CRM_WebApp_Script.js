/**
 * @function doGet
 * @description Web app entry point: serves the phone calling form. Deployed by Luke from this bound project, never from the library.
 * @param {GoogleAppsScript.Events.DoGet} e  Apps Script web app event
 * @returns {GoogleAppsScript.HTML.HtmlOutput} the calling form page
 */
function doGet(e) {
  return _themedHtml_(
    HtmlService.createHtmlOutputFromFile('MS_CRM_WebApp'))
    .setTitle('MS CRM — Calling')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
