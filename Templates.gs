function getTemplates() {
  ensureSheets_();
  const { headers, rows } = sheetData_(ss_().getSheetByName(TEMPLATES_SHEET));
  const idx = function (n) { return colIndex_(headers, n); };
  return rows
    .filter(function (r) { return r[idx('TemplateName')]; })
    .map(function (r) {
      return {
        name: String(r[idx('TemplateName')]),
        subject: String(r[idx('Subject')] || ''),
        body: String(r[idx('Body')] || ''),
        replyTo: String(r[idx('ReplyTo')] || '')
      };
    });
}

function getTemplate_(name) {
  return getTemplates().filter(function (t) { return t.name === name; })[0] || null;
}

function templateRowNumber_(name) {
  const sheet = ss_().getSheetByName(TEMPLATES_SHEET);
  const { headers, rows } = sheetData_(sheet);
  const nameIdx = colIndex_(headers, 'TemplateName');
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][nameIdx]) === name) return i + 2;
  }
  return -1;
}

function saveTemplate(tpl, originalName) {
  ensureSheets_();
  if (!tpl.name || !tpl.name.trim()) throw new Error('Template name is required.');
  tpl.name = tpl.name.trim();
  const sheet = ss_().getSheetByName(TEMPLATES_SHEET);
  const values = [tpl.name, tpl.subject || '', tpl.body || '', tpl.replyTo || ''];
  const key = originalName || tpl.name;
  if (key !== tpl.name && templateRowNumber_(tpl.name) !== -1) {
    throw new Error('A template named "' + tpl.name + '" already exists.');
  }
  const rowNum = templateRowNumber_(key);
  if (rowNum === -1) {
    if (templateRowNumber_(tpl.name) !== -1) throw new Error('A template named "' + tpl.name + '" already exists.');
    sheet.appendRow(values);
  } else {
    sheet.getRange(rowNum, 1, 1, values.length).setValues([values]);
  }
  return getTemplates();
}

function deleteTemplate(name) {
  ensureSheets_();
  const rowNum = templateRowNumber_(name);
  if (rowNum !== -1) ss_().getSheetByName(TEMPLATES_SHEET).deleteRow(rowNum);
  return getTemplates();
}

function duplicateTemplate(name) {
  const tpl = getTemplate_(name);
  if (!tpl) throw new Error('Template not found: ' + name);
  let copy = tpl.name + ' (copy)';
  let n = 2;
  while (templateRowNumber_(copy) !== -1) copy = tpl.name + ' (copy ' + n++ + ')';
  ss_().getSheetByName(TEMPLATES_SHEET).appendRow([copy, tpl.subject, tpl.body, tpl.replyTo]);
  return getTemplates();
}
