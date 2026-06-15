const CONTACTS_SHEET = 'Contacts';
const TEMPLATES_SHEET = 'Templates';
const CONTACTS_HEADERS = ['Email', 'FirstName', 'LastName', 'Status'];
const TEMPLATES_HEADERS = ['TemplateName', 'Subject', 'Body', 'ReplyTo'];
const SEND_DELAY_MS = 200;

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheets_() {
  const s = ss_();
  let contacts = s.getSheetByName(CONTACTS_SHEET);
  if (!contacts) {
    contacts = s.insertSheet(CONTACTS_SHEET);
    contacts.appendRow(CONTACTS_HEADERS);
    contacts.setFrozenRows(1);
  }
  let templates = s.getSheetByName(TEMPLATES_SHEET);
  if (!templates) {
    templates = s.insertSheet(TEMPLATES_SHEET);
    templates.appendRow(TEMPLATES_HEADERS);
    templates.setFrozenRows(1);
  }
  return { contacts, templates };
}

function sheetData_(sheet) {
  const values = sheet.getDataRange().getValues();
  const headers = values.length ? values[0].map(String) : [];
  return { headers, rows: values.slice(1) };
}

function colIndex_(headers, name) {
  return headers.indexOf(name);
}

function renderTokens_(text, headers, row) {
  return String(text == null ? '' : text).replace(/\{\{(.+?)\}\}/g, function (match, key) {
    const i = headers.indexOf(key.trim());
    if (i === -1) {
      console.log('Unknown merge token left as-is: ' + match);
      return match;
    }
    return row[i] == null ? '' : String(row[i]);
  });
}

function getSendInfo() {
  ensureSheets_();
  const { headers, rows } = sheetData_(ss_().getSheetByName(CONTACTS_SHEET));
  const statusIdx = colIndex_(headers, 'Status');
  let queued = 0;
  let sent = 0;
  rows.forEach(function (r) {
    if (!r[0]) return;
    const status = statusIdx === -1 ? '' : String(r[statusIdx] || '').trim();
    if (status.indexOf('Sent') === 0) sent++;
    else queued++;
  });
  let quota = -1;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  return {
    email: Session.getActiveUser().getEmail(),
    quota: quota,
    queued: queued,
    sent: sent,
    total: rows.filter(function (r) { return !!r[0]; }).length
  };
}

function bootstrap() {
  ensureSheets_();
  const info = getSendInfo();
  const templates = getTemplates();
  const mergeFields = getMergeFields();
  let preview = null;
  if (templates.length) {
    try { preview = previewMerge(templates[0].name); } catch (e) {}
  }
  return { info: info, templates: templates, mergeFields: mergeFields, preview: preview };
}

function previewMerge(templateName) {
  ensureSheets_();
  const tpl = getTemplate_(templateName);
  if (!tpl) throw new Error('Template not found: ' + templateName);
  const { headers, rows } = sheetData_(ss_().getSheetByName(CONTACTS_SHEET));
  const statusIdx = colIndex_(headers, 'Status');
  const row = rows.filter(function (r) {
    return r[0] && !(statusIdx !== -1 && String(r[statusIdx] || '').trim().indexOf('Sent') === 0);
  })[0];
  if (!row) return { subject: tpl.subject, body: tpl.body, email: '', empty: true };
  return {
    subject: renderTokens_(tpl.subject, headers, row),
    body: renderTokens_(tpl.body, headers, row),
    email: row[colIndex_(headers, 'Email')],
    empty: false
  };
}

function runMergeSend(templateName) {
  ensureSheets_();
  const tpl = getTemplate_(templateName);
  if (!tpl) throw new Error('Template not found: ' + templateName);
  const sheet = ss_().getSheetByName(CONTACTS_SHEET);
  const { headers, rows } = sheetData_(sheet);
  const emailIdx = colIndex_(headers, 'Email');
  let statusIdx = colIndex_(headers, 'Status');
  if (statusIdx === -1) {
    statusIdx = headers.length;
    sheet.getRange(1, statusIdx + 1).setValue('Status');
  }
  const name = (Session.getActiveUser().getEmail() || '').split('@')[0];
  let sent = 0;
  const errors = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const email = row[emailIdx];
    if (!email) continue;
    if (String(row[statusIdx] || '').trim().indexOf('Sent') === 0) continue;
    const cell = sheet.getRange(i + 2, statusIdx + 1);
    try {
      const subject = renderTokens_(tpl.subject, headers, row);
      const body = renderTokens_(tpl.body, headers, row);
      const options = { name: name };
      if (tpl.replyTo) options.replyTo = tpl.replyTo;
      GmailApp.sendEmail(email, subject, body, options);
      cell.setValue('Sent \u2713 ' + new Date().toISOString());
      sent++;
    } catch (e) {
      cell.setValue('Error: ' + e.message);
      errors.push({ email: email, message: e.message });
    }
    SpreadsheetApp.flush();
    Utilities.sleep(SEND_DELAY_MS);
  }
  return { sent: sent, errors: errors.length, details: errors };
}
