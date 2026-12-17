/**
 * Brand 3 CRM — TEST EMAIL SENDER
 * Version: 2026-11-06 (standalone file — NOT part of the engine)
 *
 * What it does: sends ONE test copy of any template from the Template
 * Links table to an address you choose, with clearly-marked test values
 * (First Name "Test", business "Test Salon", today's date), so you can
 * see exactly how it renders in a real inbox.
 *
 * HOW TO INSTALL — do NOT paste this over the engine file:
 *   1. In the Apps Script editor, click the + next to Files, choose
 *      "Script", and name the new file TestEmail.
 *   2. Paste this whole file into it and press Save. If you already
 *      installed the earlier version, paste this over the TestEmail
 *      file (only that file — never over the engine file).
 *   3. Run it from the editor: pick sendTestTemplateEmail in the
 *      function dropdown at the top and click Run.
 *   4. A small window opens: pick the template from the dropdown,
 *      type the address to send the test to, and click Send test email.
 *
 * It reuses the engine's own Template Links lookup, Drive link reader,
 * subject lookup and sender details, so it always sends the LIVE Drive
 * file. It sends with GmailApp, from the account that authorised the
 * script. It never touches the CRM, the form, or any lead.
 * A menu item was deliberately NOT added: a second onOpen in this file
 * would fight the engine's own menu.
 */

/**
 * Opens the test-email window: a dropdown of every template in the
 * Template Links table, plus an address box. Pick one, type the
 * address, click Send test email.
 */
function sendTestTemplateEmail() {
  var keys = _testEmailTemplateKeys();
  if (!keys || keys.length === 0) {
    SpreadsheetApp.getUi().alert(
      'No templates found in the Template Links table on Setup — nothing sent.');
    return;
  }
  var options = keys.map(function (k) {
    return '<option value="' + _testEmailEsc(k) + '">' + _testEmailEsc(k) + '</option>';
  }).join('');
  var dialogHtml =
    '<!DOCTYPE html><html><body style="font-family:Arial,Helvetica,sans-serif;padding:12px;margin:0;">' +
    '<p style="margin-top:0;"><b>Send a test email</b></p>' +
    '<label>Template<br>' +
    '<select id="tpl" style="width:100%;padding:6px;margin-top:4px;">' + options + '</select></label>' +
    '<p><label>Send the test to<br>' +
    '<input id="to" type="text" style="width:100%;padding:6px;margin-top:4px;" placeholder="name@example.com"></label></p>' +
    '<p><button onclick="sendTest()" style="padding:8px 16px;">Send test email</button> ' +
    '<button onclick="google.script.host.close()" style="padding:8px 16px;">Cancel</button></p>' +
    '<p id="msg" style="color:#b00;"></p>' +
    '<script>' +
    'function sendTest(){' +
    '  var k = document.getElementById("tpl").value;' +
    '  var t = document.getElementById("to").value.trim();' +
    '  var m = document.getElementById("msg");' +
    '  if (!t || t.indexOf("@") < 0) { m.textContent = "Enter an email address first."; return; }' +
    '  m.style.color = "#000"; m.textContent = "Sending…";' +
    '  google.script.run' +
    '    .withSuccessHandler(function (msg) { m.style.color = "#080"; m.textContent = msg; })' +
    '    .withFailureHandler(function (e) { m.style.color = "#b00"; m.textContent = "Error: " + e.message; })' +
    '    .sendTestEmailWithKey(k, t);' +
    '}' +
    '</script></body></html>';
  var output = HtmlService.createHtmlOutput(dialogHtml).setWidth(360).setHeight(280);
  SpreadsheetApp.getUi().showModalDialog(output, 'Send a test email');
}

/**
 * Sends one test copy of the given template key to the given address.
 * Called by the dialog above; returns a short message for the dialog.
 */
function sendTestEmailWithKey(key, to) {
  key = String(key || '').trim();
  to = String(to || '').trim();
  if (!key) throw new Error('No template selected.');
  if (!to || to.indexOf('@') < 0) throw new Error('That does not look like an email address.');

  var link = _getTemplateLinkForKey(key);
  if (link === null) throw new Error('No Template Links row for "' + key + '".');
  if (!link) throw new Error('The Template Links row for "' + key + '" has no file link yet.');
  var fileId = _driveFileIdFromLink(link);
  if (!fileId) throw new Error('Could not read a Drive file ID from the link for "' + key + '".');
  var html;
  try {
    html = DriveApp.getFileById(fileId).getBlob().getDataAsString();
  } catch (err) {
    throw new Error('Could not read the template file: ' + err.message);
  }

  // Sender details from Setup (the same source the real emails use).
  var senderName = 'Luke Marshall';
  var senderPhone = '';
  var senderEmail = '';
  try {
    var sender = _senderDetails();
    if (sender.name) senderName = sender.name;
    if (sender.companyPhone) senderPhone = sender.companyPhone;
    else if (sender.phone) senderPhone = sender.phone;
    if (sender.email) senderEmail = sender.email;
  } catch (err) { /* keep the defaults above */ }

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var testFirst = 'Test';
  var testBusiness = 'Test Salon';
  function rep(token, value) { html = html.split(token).join(value); }
  rep('[First Name]', testFirst);
  rep('[Business Name]', testBusiness);
  rep('[day/date]', today);
  rep('[Your Name]', senderName);
  rep('[Phone]', senderPhone);
  rep('[Email]', senderEmail);
  rep('[FIRST_NAME]', testFirst);
  rep('[SALON_NAME]', testBusiness);
  rep('[CUSTOMER_NAME]', testFirst);
  rep('[EMAIL]', to);

  var subject = '[TEST] ' + (_getTemplateSubjectForKey(key) || key);
  var plain = html.replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&')
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();

  GmailApp.sendEmail(to, subject, plain, { htmlBody: html, name: senderName });
  return 'Sent "' + key + '" to ' + to + '. Subject: ' + subject +
    ' — open it in that inbox to see it as a customer would.';
}

/**
 * Reads every template key from the Template Links table on Setup
 * (found by its row-1 "Key name" header, never by a fixed column).
 */
function _testEmailTemplateKeys() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var setup = ss.getSheetByName(SETUP_SHEET_NAME);
  if (!setup) return [];
  var headers = setup.getRange(1, 1, 1, setup.getLastColumn()).getValues()[0];
  var keyCol = -1;
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim() === 'Key name') { keyCol = i + 1; break; }
  }
  if (keyCol < 0) return [];
  var lastRow = setup.getLastRow();
  if (lastRow < 2) return [];
  var values = setup.getRange(2, keyCol, lastRow - 1, 1).getValues();
  var keys = [];
  for (var r = 0; r < values.length; r++) {
    var k = String(values[r][0] || '').trim();
    if (k) keys.push(k);
  }
  return keys;
}

/** Escapes text for safe use inside the dialog's HTML. */
function _testEmailEsc(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
