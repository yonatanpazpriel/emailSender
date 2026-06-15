function getContacts() {
  ensureSheets_();
  const { headers, rows } = sheetData_(ss_().getSheetByName(CONTACTS_SHEET));
  return {
    headers: headers,
    rows: rows
      .map(function (r, i) { return { row: i + 2, values: r.map(function (v) { return v == null ? '' : String(v); }) }; })
      .filter(function (o) { return o.values.some(function (v) { return v !== ''; }); })
  };
}

function getMergeFields() {
  ensureSheets_();
  const { headers } = sheetData_(ss_().getSheetByName(CONTACTS_SHEET));
  return headers.filter(function (h) { return h && h !== 'Status'; });
}

function addColumns_(sheet, headers, needed) {
  needed.forEach(function (h) {
    if (h && headers.indexOf(h) === -1) {
      headers.push(h);
      sheet.getRange(1, headers.length).setValue(h);
    }
  });
  return headers;
}

function importCsv(table, mode) {
  ensureSheets_();
  if (!table || !table.length) throw new Error('CSV is empty.');
  const csvHeaders = table[0].map(function (h) { return String(h).trim(); });
  if (csvHeaders.indexOf('Email') === -1) throw new Error('CSV must include an "Email" column.');
  const dataRows = table.slice(1).filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
  const sheet = ss_().getSheetByName(CONTACTS_SHEET);

  if (mode === 'replace') {
    sheet.clear();
    const headers = csvHeaders.slice();
    if (headers.indexOf('Status') === -1) headers.push('Status');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    if (dataRows.length) {
      const out = dataRows.map(function (r) {
        return headers.map(function (h) {
          const i = csvHeaders.indexOf(h);
          return i === -1 ? '' : (r[i] == null ? '' : r[i]);
        });
      });
      sheet.getRange(2, 1, out.length, headers.length).setValues(out);
    }
    return getContacts();
  }

  let { headers } = sheetData_(sheet);
  headers = addColumns_(sheet, headers, csvHeaders);
  if (headers.indexOf('Status') === -1) headers = addColumns_(sheet, headers, ['Status']);
  if (dataRows.length) {
    const out = dataRows.map(function (r) {
      return headers.map(function (h) {
        const i = csvHeaders.indexOf(h);
        return i === -1 ? '' : (r[i] == null ? '' : r[i]);
      });
    });
    sheet.getRange(sheet.getLastRow() + 1, 1, out.length, headers.length).setValues(out);
  }
  return getContacts();
}

function addContact(contact) {
  ensureSheets_();
  if (!contact || !contact.Email || !String(contact.Email).trim()) throw new Error('Email is required.');
  const sheet = ss_().getSheetByName(CONTACTS_SHEET);
  let { headers } = sheetData_(sheet);
  headers = addColumns_(sheet, headers, Object.keys(contact));
  const row = headers.map(function (h) { return contact[h] == null ? '' : contact[h]; });
  sheet.appendRow(row);
  return getContacts();
}

function deleteContacts(rowNums) {
  ensureSheets_();
  const sheet = ss_().getSheetByName(CONTACTS_SHEET);
  (rowNums || []).slice().sort(function (a, b) { return b - a; }).forEach(function (n) {
    if (n >= 2) sheet.deleteRow(n);
  });
  return getContacts();
}

function resetStatus(opts) {
  ensureSheets_();
  const sheet = ss_().getSheetByName(CONTACTS_SHEET);
  const { headers, rows } = sheetData_(sheet);
  const statusIdx = colIndex_(headers, 'Status');
  if (statusIdx === -1) return getContacts();
  if (opts && opts.all) {
    if (rows.length) sheet.getRange(2, statusIdx + 1, rows.length, 1).clearContent();
  } else {
    (opts && opts.rows ? opts.rows : []).forEach(function (n) {
      if (n >= 2) sheet.getRange(n, statusIdx + 1).clearContent();
    });
  }
  return getContacts();
}
