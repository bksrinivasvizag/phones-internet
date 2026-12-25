// Reads and writes the Phones and Internet workbook (.xlsx).
// The workbook has three tabs: Connections, Monthly bills and Plan payments. Row 1 of each
// tab holds the column names; the app finds columns by name, so columns can be
// moved in Excel. Columns the app doesn't know are kept as they are.
// The last column, ID, is hidden in Excel: the app uses it to find a row again.
// After those three comes a tab for each broadband connection. A connection's details and
// payments are read from its own tab, which is where they are typed in Excel.
// Works in the browser (reading and writing) and in Node (writing only).
(function () {
  'use strict';

  const SHEETS = [
    {name: 'Connections', key: 'connections', columns: [
      ['type', 'Type', 'text', 11],
      ['title', 'Connection name', 'text', 18],
      ['provider', 'Provider', 'text', 11],
      ['number', 'Number / ID', 'text', 15],
      ['account', 'Account no.', 'text', 18],
      ['name', 'Connection on name', 'text', 22],
      ['usedBy', 'Used by', 'text', 22],
      ['center', 'Center', 'text', 24],
      ['connected', 'Connection date', 'date', 15],
      ['billing', 'How it is paid', 'text', 16],
      ['plan', 'Plan', 'text', 20],
      ['rent', 'Monthly amount', 'money', 14],
      ['validTill', 'Valid till', 'date', 12],
      ['status', 'Status', 'text', 9],
      ['notes', 'Notes', 'text', 36],
    ]},
    {name: 'Monthly bills', key: 'bills', columns: [
      ['month', 'Month', 'month', 10],
      ['bill', 'Bill', 'text', 22],
      ['count', 'No. connections', 'number', 15],
      ['amount', 'Bill amount', 'money', 13],
      ['due', 'Payment last date', 'date', 17],
      ['paid', 'Paid on date', 'date', 13],
      ['paidBy', 'Paid by', 'text', 12],
      ['ref', 'Ref. no.', 'text', 14],
      ['notes', 'Remarks', 'text', 30],
    ]},
    {name: 'Plan payments', key: 'plans', columns: [
      ['connection', 'Connection', 'text', 18],
      ['paid', 'Paid on', 'date', 12],
      ['amount', 'Amount', 'money', 12],
      ['plan', 'Plan', 'text', 28],
      ['months', 'Months', 'number', 8],
      ['from', 'Plan from', 'date', 12],
      ['to', 'Plan to', 'date', 12],
      ['paidBy', 'Paid by', 'text', 12],
      ['notes', 'Remarks', 'text', 30],
    ]},
  ];
  const ID = 'ID';
  const TAB_MARK = 'Phones & Internet connection tab.';
  const OLD_MARK = 'Filled in by the Phones & Internet app.'; // tabs that were only copies
  const mainNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const relNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const utf8 = new TextEncoder();
  const decoder = new TextDecoder();
  const fail = message => { throw new Error(message); };
  const DAY = 86400000;

  // ---------------------------------------------------------------- columns
  const letter = index => {
    let text = '';
    for (index++; index > 0; index = Math.floor((index - 1) / 26)) text = String.fromCharCode(65 + (index - 1) % 26) + text;
    return text;
  };
  const columnNumber = ref => {
    const letters = /^[A-Z]+/.exec(ref)[0];
    let number = 0;
    for (const char of letters) number = number * 26 + char.charCodeAt(0) - 64;
    return number - 1;
  };
  const norm = text => String(text ?? '').trim().toLowerCase().replace(/\s+/g, ' ');

  // ---------------------------------------------------------------- dates
  const isoFromSerial = (serial, epoch) => new Date(epoch + Math.round(serial * DAY)).toISOString().slice(0, 10);
  const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  function isoFromText(text) {
    text = String(text ?? '').trim();
    if (!text) return '';
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(text);
    if (m) return valid(m[1], m[2], m[3]) || text;
    m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(text); // Indian order: day first
    if (m) return valid(m[3].length === 2 ? '20' + m[3] : m[3], m[2], m[1]) || text;
    m = /^(\d{1,2})[\s\-]([A-Za-z]{3})[A-Za-z]*[\s\-,]+(\d{4})$/.exec(text);
    if (m && months.includes(m[2].toLowerCase())) return valid(m[3], months.indexOf(m[2].toLowerCase()) + 1, m[1]) || text;
    m = /^([A-Za-z]{3})[A-Za-z]*[\s\-,']+(\d{2}|\d{4})$/.exec(text);
    if (m && months.includes(m[1].toLowerCase())) return valid(m[2].length === 2 ? '20' + m[2] : m[2], months.indexOf(m[1].toLowerCase()) + 1, 1) || text;
    return text;
  }
  function valid(year, month, day) {
    const iso = String(year).padStart(4, '0') + '-' + String(month).padStart(2, '0') + '-' + String(day).padStart(2, '0');
    const date = new Date(iso + 'T00:00:00Z');
    return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === iso ? iso : '';
  }
  const serialFromIso = iso => (Date.parse(iso + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / DAY;

  // ---------------------------------------------------------------- zip
  const crcTable = Array.from({length: 256}, (_, byte) => {
    for (let bit = 0; bit < 8; bit++) byte = (byte >>> 1) ^ ((byte & 1) ? 0xedb88320 : 0);
    return byte;
  });
  function crc32(bytes) {
    let crc = 0xffffffff;
    for (const byte of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
    return (crc ^ 0xffffffff) >>> 0;
  }
  function zip(files) {
    // Stored (uncompressed) entries: simple, and Excel opens them fine.
    const chunks = [], directory = [];
    let position = 0, directorySize = 0;
    const header = length => new DataView(new ArrayBuffer(length));
    const u16 = (view, at, value) => view.setUint16(at, value, true);
    const u32 = (view, at, value) => view.setUint32(at, value, true);
    for (const [path, text] of files) {
      const name = utf8.encode(path), bytes = utf8.encode(text), crc = crc32(bytes);
      const local = header(30);
      u32(local, 0, 0x04034b50); u16(local, 4, 20); u16(local, 6, 0x800); u16(local, 12, 33);
      u32(local, 14, crc); u32(local, 18, bytes.length); u32(local, 22, bytes.length); u16(local, 26, name.length);
      chunks.push(new Uint8Array(local.buffer), name, bytes);
      const central = header(46);
      u32(central, 0, 0x02014b50); u16(central, 4, 20); u16(central, 6, 20); u16(central, 8, 0x800); u16(central, 14, 33);
      u32(central, 16, crc); u32(central, 20, bytes.length); u32(central, 24, bytes.length); u16(central, 28, name.length);
      u32(central, 42, position);
      directory.push(new Uint8Array(central.buffer), name);
      directorySize += 46 + name.length;
      position += 30 + name.length + bytes.length;
    }
    const end = header(22);
    u32(end, 0, 0x06054b50); u16(end, 8, files.length); u16(end, 10, files.length);
    u32(end, 12, directorySize); u32(end, 16, position);
    const parts = [...chunks, ...directory, new Uint8Array(end.buffer)];
    const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
    let at = 0;
    for (const part of parts) { out.set(part, at); at += part.length; }
    return out;
  }
  function unzip(buffer) {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const parts = new Map();
    let end = bytes.length - 22;
    while (end >= Math.max(0, bytes.length - 65557) && view.getUint32(end, true) !== 0x06054b50) end--;
    if (end < 0 || view.getUint32(end, true) !== 0x06054b50) fail('This is not a valid .xlsx file.');
    const count = view.getUint16(end + 10, true);
    let offset = view.getUint32(end + 16, true);
    for (let index = 0; index < count; index++) {
      if (view.getUint32(offset, true) !== 0x02014b50) fail('The Excel file has an unsupported ZIP format.');
      if (view.getUint16(offset + 8, true) & 1) fail('The Excel file is password-protected.');
      const method = view.getUint16(offset + 10, true);
      const length = view.getUint32(offset + 20, true);
      const nameLength = view.getUint16(offset + 28, true);
      const extra = view.getUint16(offset + 30, true);
      const comment = view.getUint16(offset + 32, true);
      const position = view.getUint32(offset + 42, true);
      const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
      const start = position + 30 + view.getUint16(position + 26, true) + view.getUint16(position + 28, true);
      parts.set(name, {method, bytes: bytes.subarray(start, start + length)});
      offset += 46 + nameLength + extra + comment;
    }
    return parts;
  }
  async function part(parts, name) {
    const entry = parts.get(name);
    if (!entry) return null;
    if (entry.method === 0) return decoder.decode(entry.bytes);
    if (entry.method !== 8) fail('The Excel file uses an unsupported compression.');
    if (typeof DecompressionStream === 'undefined') fail('Open the app in a current version of your browser.');
    const stream = new Blob([entry.bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return decoder.decode(await new Response(stream).arrayBuffer());
  }

  // ---------------------------------------------------------------- reading
  const kids = (node, name) => Array.from(node.children).filter(child => child.localName === name);
  const kid = (node, name) => kids(node, name)[0];
  const deep = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) fail('A part of the Excel file could not be read.');
    return doc;
  }
  // The file name in =HYPERLINK("name","label"), for files saved without the formula's result.
  function hyperlinkTarget(formula) {
    const m = /^\s*HYPERLINK\(\s*"((?:[^"]|"")*)"/i.exec(formula || '');
    return m ? m[1].replace(/""/g, '"') : '';
  }

  async function read(buffer) {
    const parts = unzip(buffer);
    const bookText = await part(parts, 'xl/workbook.xml');
    if (!bookText) fail('This file is not an Excel workbook.');
    const book = parseXml(bookText);
    const pr = deep(book, 'workbookPr')[0];
    const epoch = pr?.getAttribute('date1904') === '1' || pr?.getAttribute('date1904') === 'true'
      ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    const rels = parseXml(await part(parts, 'xl/_rels/workbook.xml.rels') || fail('The workbook is missing its tab list.'));
    const sharedText = await part(parts, 'xl/sharedStrings.xml');
    const strings = sharedText ? deep(parseXml(sharedText), 'si').map(si =>
      deep(si, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('')) : [];
    const result = {extra: {}, otherTabs: [], hiddenTabs: []};
    for (const schema of SHEETS) { result[schema.key] = []; result.extra[schema.key] = []; }
    const connectionTabs = [];
    for (const sheet of deep(book, 'sheet')) {
      const name = sheet.getAttribute('name');
      // Remembered so that a tab hidden in Excel is still hidden after the app saves.
      if ((sheet.getAttribute('state') || 'visible') !== 'visible') result.hiddenTabs.push(norm(name));
      const schema = SHEETS.find(s => norm(s.name) === norm(name));
      const rid = sheet.getAttributeNS(relNS, 'id') || sheet.getAttribute('r:id');
      const rel = deep(rels, 'Relationship').find(r => r.getAttribute('Id') === rid);
      const target = rel?.getAttribute('Target') || '';
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      const text = rel ? await part(parts, path) : null;
      const doc = text ? parseXml(text) : null;
      if (!schema) {
        const mark = doc ? firstCell(doc, strings) : '';
        if (mark.startsWith(TAB_MARK) || mark.startsWith(OLD_MARK))
          connectionTabs.push({name, old: mark.startsWith(OLD_MARK), rows: readRows(doc, strings)});
        else result.otherTabs.push(name);
        continue;
      }
      if (doc) readTable(readRows(doc, strings), schema, epoch, result[schema.key], result.extra[schema.key]);
    }
    // After the three main tabs, so that what a connection's own tab says wins.
    const done = new Set();
    for (const tab of connectionTabs) if (!applyTab(tab, epoch, result, done)) result.otherTabs.push(tab.name);
    return result;
  }

  // A connection's own tab is where its details and payments are kept. The copies of them
  // in the main tabs are there for older versions of the app, and are replaced here.
  function applyTab(tab, epoch, result, done) {
    const sections = {};
    let current = null, id = '';
    for (const row of tab.rows) {
      const first = norm(row.values.get(0));
      if (first === 'connection id') { id = String(row.values.get(1) ?? '').trim(); continue; }
      const alone = [...row.values.values()].filter(value => String(value).trim()).length === 1;
      if (alone && ['details', 'monthly bills', 'plan payments'].includes(first)) current = sections[first] = [];
      else current?.push(row);
    }
    const details = (sections.details || [])
      .map(row => [String(row.values.get(0) ?? '').trim(), row.values.get(1) ?? '']).filter(([label]) => label);
    const columnFor = label => SHEETS[0].columns.find(([key, title]) => norm(title) === norm(label) || norm(key) === norm(label));
    const named = norm(details.find(([label]) => columnFor(label)?.[0] === 'title')?.[1]);
    const connection = (id && result.connections.find(c => c.id === id))
      || result.connections.find(c => norm(tabName(labelOf(c), new Set())) === norm(tab.name))
      || (named ? result.connections.find(c => norm(c.title) === named) : undefined);
    if (!connection || done.has(connection)) return false;
    done.add(connection);

    // Found before the details are applied: the tab may rename the connection.
    const tables = SHEETS.slice(1).map(schema => {
      const field = schema.key === 'plans' ? 'connection' : 'bill';
      return {schema, field, date: schema.key === 'plans' ? 'paid' : 'month',
        copies: result[schema.key].filter(record => ownerOf(result.connections, record[field]) === connection)};
    });

    for (const [label, raw] of details) {
      // On a tab written by the earlier version the details were only copies: a blank there means nothing.
      if (tab.old && !String(raw).trim()) continue;
      const column = columnFor(label);
      if (column) connection[column[0]] = convert(raw, column[2], epoch);
      else if (norm(label) !== norm(ID)) {
        if (!result.extra.connections.includes(label)) result.extra.connections.push(label);
        if (raw === '') delete connection.extra[label]; else connection.extra[label] = raw;
      }
    }

    for (const {schema, field, date, copies} of tables) {
      const rows = (sections[norm(schema.name)] || []).filter(row => row.values.get(0) !== 'Nothing entered yet.');
      const heading = norm(schema.columns.find(([key]) => key === date)[1]);
      // Without its column names the table can't be trusted, so the copies are kept.
      if (!rows.length || ![...rows[0].values.values()].some(value => norm(value) === heading)) continue;
      const mine = [];
      readTable(rows, schema, epoch, mine, result.extra[schema.key]);
      for (const record of mine) record[field] = labelOf(connection);
      let kept = [];
      if (tab.old) {
        // Rows of the earlier version had no ID: pair them with their copies, and lose neither.
        kept = [...copies];
        for (const record of mine) {
          const at = kept.findIndex(copy => copy[date] === record[date] && copy.amount === record.amount);
          if (at >= 0) record.id = kept.splice(at, 1)[0].id;
        }
      }
      result[schema.key] = [...result[schema.key].filter(record => !copies.includes(record)), ...kept, ...mine];
    }
    return true;
  }

  function firstCell(doc, strings) {
    const first = deep(doc, 'c')[0];
    if (first?.getAttribute('r') !== 'A1') return '';
    const type = first.getAttribute('t');
    if (type === 's') return strings[Number(kid(first, 'v')?.textContent)] ?? '';
    return deep(first, type === 'inlineStr' ? 't' : 'v').map(node => node.textContent).join('');
  }

  // The rows that have something in them, each as {number, values: column index -> value}.
  function readRows(doc, strings) {
    const data = deep(doc, 'sheetData')[0];
    if (!data) return [];
    const rows = [];
    let number = 0;
    for (const row of kids(data, 'row')) {
      number = Number(row.getAttribute('r')) || number + 1;
      const values = new Map(), formulas = new Set();
      let col = -1;
      for (const cell of kids(row, 'c')) {
        const ref = cell.getAttribute('r');
        col = ref ? columnNumber(ref) : col + 1;
        const type = cell.getAttribute('t');
        const v = kid(cell, 'v')?.textContent ?? '';
        const formula = kid(cell, 'f'); // may be empty: Excel writes a repeated formula only once
        const f = formula?.textContent ?? '';
        let value;
        if (type === 's') value = strings[Number(v)] ?? '';
        else if (type === 'inlineStr') value = deep(cell, 't').map(t => t.textContent).join('');
        else if (type === 'str' || type === 'e') value = v;
        else if (type === 'b') value = v === '1' ? 'TRUE' : 'FALSE';
        else if (type === 'd') value = v.slice(0, 10);
        else value = v === '' ? '' : (Number.isFinite(Number(v)) ? Number(v) : v);
        if ((value === '' || value === null) && f) value = hyperlinkTarget(f);
        if (f && /^\s*HYPERLINK\(/i.test(f)) value = hyperlinkTarget(f) || value;
        if (formula) formulas.add(col);
        values.set(col, formula && type === 'e' ? '' : value);
      }
      if ([...values.values()].some(value => String(value).trim())) rows.push({number, values, formulas});
    }
    return rows;
  }

  // A cell's value as the kind of thing its column holds.
  function convert(value, type, epoch) {
    if (typeof value === 'string') value = value.replace(/\r\n/g, '\n');
    if (type === 'date' || type === 'month') {
      value = typeof value === 'number' ? isoFromSerial(value, epoch) : isoFromText(value);
      return type === 'month' && /^\d{4}-\d{2}-\d{2}$/.test(value) ? value.slice(0, 8) + '01' : value;
    }
    if (type !== 'number' && type !== 'money') return String(value);
    if (typeof value === 'string') {
      const cleaned = value.replace(/[₹,\s]|rs\.?/gi, '');
      value = cleaned === '' ? null : (Number.isFinite(Number(cleaned)) ? Number(cleaned) : value);
    }
    return value === '' ? null : value;
  }

  // The first row names the columns; each row under it is a record.
  function readTable(rows, schema, epoch, out, extras) {
    const fields = new Map(); // column index -> field key, or {extra: header}
    for (const [index, header] of rows[0]?.values || []) {
      const label = String(header).trim();
      if (!label) continue;
      if (norm(label) === norm(ID)) { fields.set(index, 'id'); continue; }
      const column = schema.columns.find(([key, title]) => norm(title) === norm(label) || norm(key) === norm(label));
      if (column && ![...fields.values()].includes(column[0])) fields.set(index, column[0]);
      else {
        fields.set(index, {extra: label});
        if (!extras.includes(label)) extras.push(label);
      }
    }
    for (const {number, values, formulas} of rows.slice(1)) {
      const record = {row: number, extra: {}};
      const computed = new Set(); // fields whose cell holds a formula
      let any = false;
      for (const [index, field] of fields) {
        const value = values.get(index) ?? '';
        if (String(value).trim() !== '' && field !== 'id') any = true;
        if (typeof field === 'object') { if (value !== '') record.extra[field.extra] = value; continue; }
        if (field === 'id') { record.id = String(value).trim(); continue; }
        if (formulas.has(index)) computed.add(field);
        record[field] = convert(value, schema.columns.find(([key]) => key === field)[2], epoch);
      }
      if (!any) continue;
      if (schema.key === 'plans') linkDates(record, computed);
      out.push(record);
    }
  }

  // ---------------------------------------------------------------- plan periods
  const shiftDays = (iso, days) => new Date(Date.parse(iso + 'T00:00:00Z') + days * DAY).toISOString().slice(0, 10);
  function shiftMonths(iso, count) { // 31 Jan + 1 month is the last day of February
    const [year, month, day] = iso.split('-').map(Number);
    const last = new Date(Date.UTC(year, month + count, 0)).getUTCDate();
    return new Date(Date.UTC(year, month - 1 + count, Math.min(day, last))).toISOString().slice(0, 10);
  }
  // Plan from and Plan to fill each other in from the number of months. In Excel's empty rows
  // a formula suggests Plan from, so a Plan to typed there by hand takes over from it.
  function linkDates(record, computed) {
    const count = record.months, isDay = value => /^\d{4}-\d{2}-\d{2}$/.test(value || '');
    if (!(Number.isInteger(count) && count > 0)) return;
    if (isDay(record.to) && (!record.from || (computed.has('from') && !computed.has('to'))))
      record.from = shiftMonths(shiftDays(record.to, 1), -count);
    else if (isDay(record.from) && !record.to) record.to = shiftDays(shiftMonths(record.from, count), -1);
  }

  // ---------------------------------------------------------------- writing
  const esc = text => String(text).replace(/[&<>"]/g, ch => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[ch]))
    // Characters XML doesn't allow
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
  const STYLE = {text: 0, header: 1, money: 2, date: 3, link: 4, wrap: 5, number: 0, month: 6, title: 7, dateLeft: 8, moneyLeft: 9};
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${mainNS}">
<numFmts count="3"><numFmt numFmtId="164" formatCode="[&gt;=10000000]##\\,##\\,##\\,##0.00;[&gt;=100000]##\\,##\\,##0.00;##,##0.00"/><numFmt numFmtId="165" formatCode="dd\\-mmm\\-yyyy"/><numFmt numFmtId="166" formatCode="mmm\\-yyyy"/></numFmts>
<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><color rgb="FF14233A"/><name val="Calibri"/><family val="2"/></font><font><u/><sz val="11"/><color rgb="FF1F5FBF"/><name val="Calibri"/><family val="2"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE8F6"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="10"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

  function textCell(ref, value, style) {
    return `<c r="${ref}" t="inlineStr"${style ? ` s="${style}"` : ''}><is><t xml:space="preserve">${esc(value)}</t></is></c>`;
  }
  function cell(ref, type, value) {
    if (value === null || value === undefined || value === '') return '';
    if (type === 'date' || type === 'month') {
      const iso = /^\d{4}-\d{2}-\d{2}$/.test(value) ? value : '';
      return iso ? `<c r="${ref}" s="${STYLE[type]}"><v>${serialFromIso(iso)}</v></c>` : textCell(ref, value);
    }
    if (type === 'money' || type === 'number') {
      return typeof value === 'number' && Number.isFinite(value)
        ? `<c r="${ref}"${type === 'money' ? ` s="${STYLE.money}"` : ''}><v>${value}</v></c>` : textCell(ref, value);
    }
    if (type === 'link') {
      const target = String(value).replace(/"/g, '""');
      return `<c r="${ref}" t="str" s="${STYLE.link}"><f>${esc('HYPERLINK("' + target + '","' + target + '")')}</f><v>${esc(value)}</v></c>`;
    }
    if (type === 'extra') return typeof value === 'number' ? `<c r="${ref}"><v>${value}</v></c>` : textCell(ref, value);
    return textCell(ref, value, String(value).includes('\n') ? STYLE.wrap : 0);
  }

  // ---------------------------------------------------------------- drop-downs
  // What the drop-downs offer, in the app and in Excel. Anything else can still be typed.
  const PLAN_CHOICES = ['1 month', '3 months', '6 months', '6+1', '1 Year', '12+2', '12+3'];
  const PAID_BY = ['Online', 'UPI', 'Amazon Pay', 'Cheque', 'Cash'];
  const BILL_PAID_BY = ['Online', 'UPI', 'Amazon Pay', 'Auto-debit', 'Cheque', 'Cash'];
  // A typed plan worth offering again, such as "12+4" or "12+1 month" (not a tariff's long name).
  const isShortPlan = text => /^(\d{1,2}\s*\+\s*\d{1,2}(\s*months?)?|\d{1,2} (months?|years?))$/i.test(String(text).trim());
  // A way of paying worth offering again: a name, not a cheque number, a note or "on line payment".
  const isPayMethod = text => { const t = String(text ?? '').trim(); return t.length <= 30 && !/\d|·/.test(t) && !/^on[\s-]?line\b/i.test(t); };

  // An Excel list: commas separate the choices, and it holds at most 255 characters.
  function choiceList(usual, used) {
    const list = [...usual];
    for (const item of used) {
      const text = String(item ?? '').trim();
      if (text && !/[,"]/.test(text) && !list.some(x => norm(x) === norm(text)) && [...list, text].join(',').length <= 255) list.push(text);
    }
    return list.join(',');
  }
  // lists: [[cell range, choices]]. Excel shows no error for something not on the list.
  const dropDowns = lists => `<dataValidations count="${lists.length}">` + lists.map(([range, choices]) =>
    `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="0" prompt="Pick from the list, or type your own." sqref="${range}">` +
    `<formula1>${esc('"' + choices + '"')}</formula1></dataValidation>`).join('') + '</dataValidations>';

  function sheetXml(schema, records, extraHeaders) {
    const columns = [...schema.columns.map(([key, title, type, width]) => ({key, title, type, width})),
      ...extraHeaders.map(title => ({extra: title, title, type: 'extra', width: 16})),
      {key: 'id', title: ID, type: 'text', width: 12, hidden: true}];
    const last = letter(columns.length - 1);
    const rows = [`<row r="1">${columns.map((c, i) => textCell(letter(i) + '1', c.title, STYLE.header)).join('')}</row>`];
    records.forEach((record, index) => {
      const r = index + 2;
      const cells = columns.map((c, i) => cell(letter(i) + r, c.type,
        c.extra !== undefined ? record.extra?.[c.extra] : record[c.key])).join('');
      rows.push(`<row r="${r}">${cells}</row>`);
    });
    const cols = columns.map((c, i) =>
      `<col min="${i + 1}" max="${i + 1}" width="${c.width}" customWidth="1"${c.hidden ? ' hidden="1"' : ''}/>`).join('');
    const lastRow = Math.max(1, records.length + 1);
    const paidBy = letter(columns.findIndex(c => c.key === 'paidBy'));
    const lists = schema.key !== 'bills' ? '' : dropDowns([[`${paidBy}2:${paidBy}${lastRow + 20}`,
      choiceList(BILL_PAID_BY, records.map(record => record.paidBy).filter(isPayMethod))]]);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${mainNS}" xmlns:r="${relNS}"><dimension ref="A1:${last}${lastRow}"/>` +
      `<sheetViews><sheetView workbookViewId="0"${schema === SHEETS[0] ? ' tabSelected="1"' : ''}><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${rows.join('')}</sheetData>` +
      `<autoFilter ref="A1:${last}${lastRow}"/>${lists}<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
  }

  // ---------------------------------------------------------------- how a connection is paid
  const BILLING = ['Corporate bill', 'Own monthly bill', 'Prepaid', 'Plan'];
  // It is typed by hand; this tells which of those the words mean, so the reminders still work.
  function billingKind(text) {
    const t = norm(text);
    if (/corporate/.test(t)) return 'corporate bill';
    if (/prepaid|recharge/.test(t)) return 'prepaid';
    if (/monthly|postpaid|own bill/.test(t)) return 'own monthly bill';
    if (/plan|year|month|\d\s*\+\s*\d/.test(t)) return 'plan';
    return t;
  }

  // ---------------------------------------------------------------- connection tabs
  // Broadband connections, and any connection with plan payments, have a tab of their own
  // for their details and payments. Its first cell starts with TAB_MARK.
  const hasOwnTab = (c, data) => !['', 'mobile'].includes(norm(c.type)) || billingKind(c.billing) === 'plan'
    || (data.plans || []).some(p => ownerOf(data.connections, p.connection) === c);
  const labelOf = c => String(c.title || c.number || c.provider || '').trim() || 'Connection';
  // The connection a payment or bill names, by connection name or number.
  const ownerOf = (connections, text) => !norm(text) ? undefined : connections.find(c =>
    [labelOf(c), c.title, c.number].some(value => norm(value) === norm(text)));

  function tabName(label, used) {
    // Excel: at most 31 characters, none of [ ] : * ? / \ and no two tabs alike.
    const clean = label.replace(/[\[\]:*?\/\\]/g, ' ').replace(/\s+/g, ' ').replace(/^['\s]+|['\s]+$/g, '') || 'Connection';
    let name = clean.slice(0, 31).replace(/['\s]+$/, '');
    for (let n = 2; used.has(norm(name)); n++) name = clean.slice(0, 30 - String(n).length).trim() + ' ' + n;
    used.add(norm(name));
    return name;
  }

  function connectionXml(connection, data) {
    const mine = record => ownerOf(data.connections, record) === connection;
    const [details, bills, plans] = SHEETS;
    // Oldest first, so the latest payment is the last row and the next is typed under it.
    const oldest = field => (a, b) => String(a[field] || '').localeCompare(String(b[field] || ''));
    const paidPlans = (data.plans || []).filter(p => mine(p.connection)).sort(oldest('paid'));
    const paidBills = (data.bills || []).filter(b => mine(b.bill)).sort(oldest('month'));
    const monthly = billingKind(connection.billing) === 'own monthly bill';
    const tables = [
      (paidPlans.length || !monthly) && {schema: plans, skip: 'connection', records: paidPlans},
      (paidBills.length || monthly) && {schema: bills, skip: 'bill', records: paidBills},
    ].filter(Boolean).map(table => ({...table, columns: [...table.schema.columns.filter(([key]) => key !== table.skip),
      ...(data.extra?.[table.schema.key] || []).map(title => [null, title, 'extra'])]}));
    const idColumn = Math.max(...tables.map(table => table.columns.length)); // hidden, past every table

    const rows = [];
    let r = 0;
    const row = (cells, hidden) => { r++; rows.push(`<row r="${r}"${hidden ? ' hidden="1"' : ''}>${cells ? cells(r) : ''}</row>`); };
    const line = (text, style) => row(n => textCell('A' + n, text, style));
    // An empty cell that already has its format, so what is typed in it looks like the rest.
    const blankCell = (ref, type) => ['date', 'money', 'month'].includes(type) ? `<c r="${ref}" s="${STYLE[type]}"/>` : '';
    const leftAligned = xml => xml.replace(` s="${STYLE.date}"`, ` s="${STYLE.dateLeft}"`)
      .replace(` s="${STYLE.money}"`, ` s="${STYLE.moneyLeft}"`);

    line(TAB_MARK + ' Type a new payment in the first empty row under the last one.');
    row(n => textCell('A' + n, 'Connection ID') + textCell('B' + n, connection.id || ''), true);
    row();
    line('Details', STYLE.title);
    // A broadband line has no "Used by" row unless something was entered there.
    const shown = details.columns.filter(([key]) => !(key === 'usedBy' && norm(connection.type) === 'broadband' && !connection[key]));
    const fields = [...shown.map(([key, title, type]) => [title, type, connection[key]]),
      ...(data.extra?.connections || []).map(title => [title, 'extra', connection.extra?.[title]])];
    for (const [title, type, value] of fields)
      row(n => textCell('A' + n, title) + leftAligned(cell('B' + n, type, value) || blankCell('B' + n, type)));

    const lists = [];
    for (const {schema, columns, records} of tables) {
      row();
      line(schema.name, STYLE.title);
      row(n => columns.map(([, title], i) => textCell(letter(i) + n, title, STYLE.header)).join('')
        + textCell(letter(idColumn) + n, ID, STYLE.header));
      const first = r + 1;
      for (const record of records) row(n => columns.map(([key, title, type], i) =>
        cell(letter(i) + n, type, key ? record[key] : record.extra?.[title])).join('')
        + textCell(letter(idColumn) + n, record.id || ''));
      const column = key => letter(columns.findIndex(c => c[0] === key));
      const isPlans = schema.key === 'plans';
      for (let spare = 0; spare < 10; spare++) row(n => {
        const formulas = isPlans ? planFormulas(column, n) : {};
        return columns.map(([key, , type], i) => formulas[key]
          ? `<c r="${letter(i)}${n}" t="str"${STYLE[type] ? ` s="${STYLE[type]}"` : ''}><f>${esc(formulas[key])}</f><v></v></c>`
          : blankCell(letter(i) + n, type)).join('');
      });
      const range = key => `${column(key)}${first}:${column(key)}${r}`;
      if (isPlans) lists.push([range('plan'), choiceList(PLAN_CHOICES, (data.plans || []).map(p => p.plan).filter(p => isShortPlan(p ?? '')))]);
      lists.push([range('paidBy'), choiceList(isPlans ? PAID_BY : BILL_PAID_BY,
        [...(data.plans || []), ...(data.bills || [])].map(p => p.paidBy).filter(isPayMethod))]);
    }

    const widths = [18, 14, 28, 10, 13, 13, 12, 30];
    const cols = Array.from({length: idColumn + 1}, (_, i) =>
      `<col min="${i + 1}" max="${i + 1}" width="${widths[i] || 16}" customWidth="1"${i === idColumn ? ' hidden="1"' : ''}/>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${mainNS}" xmlns:r="${relNS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${rows.join('')}</sheetData>` +
      `${dropDowns(lists)}<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
  }

  // For an empty row n of a connection's tab: Excel works out the months from the plan,
  // Plan from from the day paid (or the day after the plan above ends), and Plan to from those.
  function planFormulas(column, n) {
    const [paid, plan, months, from] = ['paid', 'plan', 'months', 'from'].map(key => column(key) + n);
    const above = column('to') + (n - 1);
    const count = text => `VALUE(TRIM(${text}))`;
    const before = word => `LEFT(${plan},SEARCH("${word}",${plan})-1)`;
    const extra = `SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(LOWER(MID(${plan},FIND("+",${plan})+1,20)),"months",""),"month",""),"m","")`;
    return {
      months: `IF(${plan}="","",IFERROR(IF(ISNUMBER(FIND("+",${plan})),${count(before('+'))}+${count(extra)},`
        + `IF(ISNUMBER(SEARCH("year",${plan})),12*${count(before('year'))},${count(before('month'))})),""))`,
      from: `IF(OR(${paid}="",${months}=""),"",IFERROR(IF(AND(ISNUMBER(${above}),${above}>=${paid}),${above}+1,${paid}),${paid}))`,
      to: `IF(OR(${from}="",${months}=""),"",IFERROR(EDATE(${from},${months})-1,""))`,
    };
  }

  // data: {connections, bills, plans, extra:{connections:[...headers], ...}} -> Uint8Array (.xlsx)
  function write(data) {
    const files = [];
    const used = new Set([...SHEETS.map(s => norm(s.name)), 'history']); // "History" is reserved by Excel
    const own = (data.connections || []).filter(c => hasOwnTab(c, data));
    const tabs = own.map(c => ({name: tabName(labelOf(c), used), xml: connectionXml(c, data)}));
    // With every plan payment on a connection's own tab, the Plan payments tab is only a spare
    // copy for older versions of the app, so it is kept where Excel doesn't offer it.
    const spare = own.length > 0 && (data.plans || []).every(p => own.includes(ownerOf(data.connections, p.connection)));
    // The first tab is the one Excel opens on, so it is never hidden.
    const state = (name, i) => !i ? '' : spare && SHEETS[i]?.key === 'plans' ? 'veryHidden'
      : data.hiddenTabs?.includes(norm(name)) ? 'hidden' : '';
    const sheetFiles = [...SHEETS.map(schema => sheetXml(schema, data[schema.key] || [], data.extra?.[schema.key] || [])),
      ...tabs.map(tab => tab.xml)].map((xml, index) => ['xl/worksheets/sheet' + (index + 1) + '.xml', xml]);
    const names = [...SHEETS, ...tabs].map(s => s.name);
    files.push(['[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${
      sheetFiles.map(([path]) => `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')
    }<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`]);
    files.push(['_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`]);
    files.push(['xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${mainNS}" xmlns:r="${relNS}"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets>${
      names.map((name, i) => `<sheet name="${esc(name)}" sheetId="${i + 1}"${state(name, i) ? ` state="${state(name, i)}"` : ''} r:id="rId${i + 1}"/>`).join('')
    }</sheets><definedNames>${
      SHEETS.map((schema, i) => {
        const columns = schema.columns.length + (data.extra?.[schema.key]?.length || 0) + 1;
        const rows = Math.max(1, (data[schema.key] || []).length + 1);
        return `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${esc(schema.name)}'!$A$1:$${letter(columns - 1)}$${rows}</definedName>`;
      }).join('')
    }</definedNames></workbook>`]);
    files.push(['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
      sheetFiles.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')
    }<Relationship Id="rId${sheetFiles.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`]);
    files.push(['xl/styles.xml', STYLES]);
    files.push(...sheetFiles);
    return zip(files);
  }

  globalThis.PIXlsx = {SHEETS, read, write, isoFromText, PLAN_CHOICES, PAID_BY, BILL_PAID_BY, isShortPlan, isPayMethod, BILLING, billingKind};
})();
