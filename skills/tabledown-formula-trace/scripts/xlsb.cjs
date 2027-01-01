'use strict';
// Read only stdin. No macros, hyperlinks, code execution or writes.
const fs = require('node:fs');
const XLSX = require(process.argv[2]);
const listOnly = process.argv[3] === 'list';
const book = XLSX.read(fs.readFileSync(0), {
  type: 'buffer', cellFormula: true, cellText: false, cellDates: true, cellNF: true,
  cellHTML: false, bookVBA: false,
  dense: true, WTF: false
});
let bytes = 0, cells = 0;
function send(record, batch = false) {
  const line = JSON.stringify(record) + '\n';
  // Count each cell exactly as before (one JSON record and one newline).
  // In a batch, commas replace newlines and only the two brackets are new.
  bytes += Buffer.byteLength(line) - (batch ? 2 : 0);
  if (bytes > 96 * 1024 * 1024) throw new Error('xlsb_limit');
  process.stdout.write(line);
}
const sheets = book.SheetNames.map((name, i) => [name, !!book.Workbook?.Sheets?.[i]?.Hidden]);
const names = (book.Workbook?.Names || []).filter(n => n.Name && n.Ref).map(n => [n.Name, n.Ref, n.Sheet ?? null]);
if (sheets.length > 256) throw new Error('xlsb_sheets');
send({sheets, names});
if (!listOnly) {
  const types = {e:'error', s:'text', str:'text', n:'number', d:'date_or_time', b:'boolean'};
  book.SheetNames.forEach((name, i) => {
    const ws = book.Sheets[name];
    if (!ws) throw new Error('xlsb_unreadable_sheet');
    // A sheet marker lets the Python side index the bounded stream without
    // materializing cells on sheets unrelated to the user's question.
    send({sheet:i});
    let batch = [], characters = 0;
    // Visit stored keys only. Iterating to !ref or array.length would also
    // walk the holes before a lone cell at the far end of a sparse sheet.
    const data = ws['!data'];
    if (!data) {
      if (Object.keys(ws).some(key => !key.startsWith('!'))) throw new Error('xlsb_unreadable_sheet');
      return;
    }
    for (const row of Object.keys(data)) {
      for (const col of Object.keys(data[row])) {
        const address = XLSX.utils.encode_cell({r: Number(row), c: Number(col)});
        if (++cells > 1500000) throw new Error('xlsb_cells');
        const c = data[row][col];
        const formula = c.f ? '=' + c.f : null;
        const issues = c.F ? ['array_or_data_table'] : [];
        let kind = types[c.t];
        let value = c.v;
        if (value === undefined || value === null || c.t === 'z') {
          if (!formula && !issues.length) continue;
          value = null;
          kind = 'uncached';
          issues.push('missing_cache');
        } else if (c.t === 'e') {
          value = XLSX.utils.format_cell(c);
        } else if (c.t === 'd') {
          value = value.toISOString();
        } else {
          value = String(value);
        }
        if (!kind) throw new Error('unsupported_value');
        const record = [i, address, kind, value, formula, issues];
        if (kind === 'number' && typeof c.z === 'string' && c.z.includes('%')) {
          record.push(c.z.length <= 512 ? c.z : null);
        }
        batch.push(record);
        characters += (value?.length || 0) + (formula?.length || 0);
        if (batch.length >= 1024 || characters >= 131072) {
          send(batch, true);
          batch = [];
          characters = 0;
        }
      }
    }
    if (batch.length) send(batch, true);
  });
}
