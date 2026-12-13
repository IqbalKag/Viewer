// Workshop Inventory Viewer: data logic (no screen code).
// Reads the master workbook's "Temp" table and turns each row into an item object.
// Kept apart from index.html so it can be tested on its own (see README, "Testing").
// Needs SheetJS (xlsx.mini.min.js, version 0.20.3, Apache-2.0) loaded first, as global XLSX.

'use strict';

const ViewerCore = (() => {

  // The columns the collector app writes (App/index.html, buildExportFiles) and the
  // Power Query keeps. Matched by header text, so their order in the sheet doesn't matter.
  const COLUMNS = {
    date: 'Date', box: 'Box No', category: 'Category', name: 'Item Name',
    qty: 'Quantity', min: 'Min Alert', filament: 'Filament Type', color: 'Color',
    notes: 'Notes', photo: 'Photo File'
  };

  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  // Excel stores dates as a day count ("serial number").
  // Day 0 of the 1900 system is taken as 1899-12-30 so that modern serials come out right
  // (this absorbs Excel's deliberate 1900 leap-year bug; only serials below 61 are affected).
  // In the 1904 system (old Mac workbooks) serial 0 = 1904-01-01, i.e. 1462 days later.
  // Source: Microsoft, "Date systems in Excel" (support.microsoft.com).
  const EXCEL_EPOCH_1900_MS = Date.UTC(1899, 11, 30);
  const DAYS_1900_TO_1904 = 1462;
  const MS_PER_DAY = 86400000;
  const MAX_EXCEL_SERIAL = 2958465; // 9999-12-31, Excel's last valid date

  // Returns 'YYYY-MM-DD' if (y, m, d) is a real calendar date, otherwise null.
  function isoIfValid(y, m, d) {
    if (!(y >= 1 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
    const t = new Date(Date.UTC(y, m - 1, d));
    if (t.getUTCFullYear() !== y || t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) return null;
    return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  // Excel serial number → 'YYYY-MM-DD', or null if out of range.
  function serialToIso(serial, date1904) {
    if (typeof serial !== 'number' || !isFinite(serial) || serial < 1 || serial > MAX_EXCEL_SERIAL) return null;
    const days = Math.floor(serial) + (date1904 ? DAYS_1900_TO_1904 : 0);
    const t = new Date(EXCEL_EPOCH_1900_MS + days * MS_PER_DAY);
    return isoIfValid(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate());
  }

  // Text date → 'YYYY-MM-DD' by a FIXED rule, never the phone's locale:
  //   three number groups separated by - / or . (a time after a space or T is ignored);
  //   if the first group has 4 digits it is the year (YYYY-MM-DD),
  //   otherwise if the last group has 4 digits the date is day-first (DD-MM-YYYY).
  // Anything else returns null, and the caller shows the original text.
  function textToIso(text) {
    const m = String(text).trim().match(/^(\d{1,4})[-/.](\d{1,2})[-/.](\d{1,4})(?:[T ].*)?$/);
    if (!m) return null;
    const [a, b, c] = [m[1], m[2], m[3]];
    if (a.length === 4) return isoIfValid(+a, +b, +c);
    if (c.length === 4) return isoIfValid(+c, +b, +a);
    return null;
  }

  // 'YYYY-MM-DD' → '30 Nov 2026' (month as a word, so day/month order can't be misread).
  function formatIso(iso) {
    const [y, m, d] = iso.split('-').map(Number);
    return `${d} ${MONTHS[m - 1]} ${y}`;
  }

  // A JS Date → '13 Dec 2026, 16:40' in the phone's own clock time (for "data loaded at").
  function formatTimestamp(ms) {
    if (!ms) return '';
    const t = new Date(ms);
    const pad = n => String(n).padStart(2, '0');
    return `${t.getDate()} ${MONTHS[t.getMonth()]} ${t.getFullYear()}, ${pad(t.getHours())}:${pad(t.getMinutes())}`;
  }

  // One SheetJS cell → { text, num, error }.
  //   text  : what to show (blank → '')
  //   num   : the number, if the cell is a number or numeric text, else null
  //   error : true for Excel error cells (#N/A, #VALUE! ...)
  function readCell(cell) {
    if (!cell || cell.t === 'z' || cell.v == null) return { text: '', num: null, error: false };
    if (cell.t === 'e') return { text: cell.w || '#ERROR', num: null, error: true };
    if (cell.t === 'n') return { text: String(cell.v), num: cell.v, error: false };
    if (cell.t === 'b') return { text: cell.v ? 'TRUE' : 'FALSE', num: null, error: false };
    if (cell.t === 'd') return { text: String(cell.w || cell.v), num: null, error: false, dateObj: cell.v };
    const text = String(cell.v).trim();
    const num = /^-?\d+(\.\d+)?$/.test(text) ? Number(text) : null;
    return { text, num, error: false };
  }

  // Date cell → { iso, text }. iso is null when the value can't be read as a date;
  // text is what to show in that case (the original, unchanged).
  function readDate(c, date1904) {
    if (c.error || c.text === '') return { iso: null, text: c.text };
    if (c.dateObj instanceof Date) {
      const t = c.dateObj;
      return { iso: isoIfValid(t.getFullYear(), t.getMonth() + 1, t.getDate()), text: c.text };
    }
    // A number in the Date column is an Excel date serial.
    if (typeof c.num === 'number' && !/[-/.]/.test(c.text)) return { iso: serialToIso(c.num, date1904), text: c.text };
    return { iso: textToIso(c.text), text: c.text };
  }

  // Finds the header row: the first row (in the first 30) holding both "Item Name" and "Box No".
  // Looks in the sheet named "Temp" first, then in every other sheet.
  function findTable(wb) {
    const names = wb.SheetNames.slice().sort((a, b) => (b === 'Temp') - (a === 'Temp'));
    for (const sheetName of names) {
      const ws = wb.Sheets[sheetName];
      if (!ws || !ws['!ref']) continue;
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 30); r++) {
        const colOf = {};
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({ r, c })];
          if (cell && cell.v != null) {
            // Strip a stray byte-order mark and quotes, as the Power Query does.
            const h = String(cell.v).replace(/﻿/g, '').replace(/^["\s]+|["\s]+$/g, '').toLowerCase();
            if (!(h in colOf)) colOf[h] = c;
          }
        }
        if ('item name' in colOf && 'box no' in colOf) return { sheetName, ws, range, headerRow: r, colOf };
      }
    }
    return null;
  }

  // Reads a workbook (ArrayBuffer of .xlsx or .csv) → { items, sheetName, errorCells, missingColumns }.
  // Throws an Error with a plain-language message if no inventory table is found.
  function parseWorkbook(buffer) {
    // raw: true keeps CSV text as text (no guessing of dates or numbers by SheetJS).
    // cellDates: false keeps Excel dates as serial numbers, converted by our own rule above.
    const wb = XLSX.read(new Uint8Array(buffer), { type: 'array', raw: true, cellDates: false, dense: false });
    const date1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
    const t = findTable(wb);
    if (!t) throw new Error('No inventory table found: no row has both "Item Name" and "Box No" headers.');

    const missingColumns = Object.values(COLUMNS).filter(h => !(h.toLowerCase() in t.colOf));
    const items = [];
    let errorCells = 0;

    for (let r = t.headerRow + 1; r <= t.range.e.r; r++) {
      const row = {};
      let anyValue = false;
      for (const [key, header] of Object.entries(COLUMNS)) {
        const c = t.colOf[header.toLowerCase()];
        row[key] = c === undefined ? readCell(null) : readCell(t.ws[XLSX.utils.encode_cell({ r, c })]);
        if (row[key].text !== '') anyValue = true;
        if (row[key].error) errorCells++;
      }
      if (!anyValue) continue; // skip completely blank rows

      const date = readDate(row.date, date1904);
      items.push({
        id: items.length,
        row: r + 1, // Excel row number, for "check row 7 in the workbook"
        dateIso: date.iso,
        dateText: date.text,
        box: row.box.text,          // always text: "1" and "Box 4" are both fine
        category: row.category.text,
        name: row.name.text,
        qty: row.qty.num,           // null if blank, text or an error
        qtyText: row.qty.text,
        min: row.min.num,
        minText: row.min.text,
        filament: row.filament.text,
        color: row.color.text,
        notes: row.notes.text,
        photo: row.photo.error ? '' : row.photo.text,
        errors: Object.keys(COLUMNS).filter(k => row[k].error)
      });
    }
    return { items, sheetName: t.sheetName, errorCells, missingColumns };
  }

  // Low stock: Quantity at or below Min Alert. Only when both are real numbers.
  function isLowStock(item) {
    return typeof item.qty === 'number' && typeof item.min === 'number' && item.qty <= item.min;
  }

  // Natural text order: "Box 2" before "Box 10". "1" and "Box 1" stay separate values.
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
  const compareText = (a, b) => collator.compare(a || '', b || '');

  // Distinct non-blank values of one field, sorted naturally.
  function distinct(items, key) {
    return [...new Set(items.map(i => i[key]).filter(v => v !== ''))].sort(compareText);
  }

  // Filters: search text matches anywhere in Item Name (case-insensitive);
  // box/category/filament must equal the chosen value ('' = any).
  function filterItems(items, { search = '', box = '', category = '', filament = '', lowOnly = false } = {}) {
    const q = search.trim().toLowerCase();
    return items.filter(i =>
      (!q || i.name.toLowerCase().includes(q)) &&
      (!box || i.box === box) &&
      (!category || i.category === category) &&
      (!filament || i.filament === filament) &&
      (!lowOnly || isLowStock(i)));
  }

  // Default list order: Box, then Item Name.
  function sortItems(items) {
    return items.slice().sort((a, b) => compareText(a.box, b.box) || compareText(a.name, b.name));
  }

  return {
    COLUMNS, parseWorkbook, isLowStock, distinct, filterItems, sortItems, compareText,
    serialToIso, textToIso, formatIso, formatTimestamp
  };
})();
