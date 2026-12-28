'use strict';
const { fail, hex, loadInput, resolveOut, parseJson } = require('./common.cjs');

const NUM_TYPES = ['number', 'integer', 'currency', 'percent'];

function colLetter(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function toDate(v) {
  if (v instanceof Date) return v;
  const s = String(v);
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s.trim());
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  const d = new Date(s);
  return isNaN(d.getTime()) ? v : d;
}

async function buildXlsx(input, outArg) {
  const ExcelJS = require('exceljs');
  const { text, dir, stem } = loadInput(input);
  const spec = parseJson(text, input);
  const out = resolveOut({ outArg, spec, dir, stem, ext: 'xlsx' });
  const accent = hex(spec.accent || '1F4E79', '1F4E79');

  const wb = new ExcelJS.Workbook();
  wb.creator = spec.author || 'OpenCode';
  wb.created = new Date();

  let sheets = spec.sheets;
  if (!sheets) {
    if (spec.rows || spec.columns || spec.headers) {
      sheets = [{
        name: spec.name || spec.sheet || 'Sheet1', columns: spec.columns, headers: spec.headers, rows: spec.rows || [],
        totals: spec.totals, total_label: spec.total_label, autofilter: spec.autofilter, freeze: spec.freeze,
        banded: spec.banded, currency: spec.currency, gridlines: spec.gridlines,
      }];
    } else fail('xlsx spec needs "sheets" (or top-level columns/headers + rows)');
  }
  if (!Array.isArray(sheets) || !sheets.length) fail('"sheets" must be a non-empty array');
  sheets.forEach((sh, si) => addSheet(wb, sh, si, spec, accent));

  await wb.xlsx.writeFile(out);
  console.log('OK ' + out);
}

function addSheet(wb, sh, si, spec, accent) {
  const bandFill = 'F3F6FA';
  const borderColor = 'DDE3EA';

  const rows = Array.isArray(sh.rows) ? sh.rows : [];
  const rawCols = sh.columns || sh.headers;
  let cols = [];
  let hasHeader = false;

  if (Array.isArray(rawCols) && rawCols.length) {
    cols = rawCols.map(c => (typeof c === 'string' ? { header: c } : Object.assign({}, c)));
    cols.forEach(c => {
      if (c.header == null && c.key != null) c.header = c.key;
      c.header = c.header == null ? '' : String(c.header);
      if (c.key == null) c.key = c.header;
    });
    hasHeader = sh.header !== false && cols.some(c => c.header !== '');
  } else if (rows.length) {
    const first = rows[0];
    if (first && typeof first === 'object' && !Array.isArray(first) && !(first instanceof Date)) {
      const keys = [];
      rows.forEach(r => Object.keys(r || {}).forEach(k => { if (!keys.includes(k)) keys.push(k); }));
      cols = keys.map(k => ({ header: k, key: k }));
      hasHeader = sh.header !== false;
    } else {
      const n = Math.max(...rows.map(r => (Array.isArray(r) ? r.length : 1)));
      cols = Array.from({ length: n }, (_, i) => ({ header: '', key: 'c' + i }));
      hasHeader = false;
    }
  } else if (cols.length) {
    // header-only sheet
  } else {
    fail('sheet ' + (si + 1) + ' has no columns/headers/rows');
  }

  const N = cols.length;
  const dataStart = hasHeader ? 2 : 1;

  const cellVal = (row, c, idx) => {
    if (Array.isArray(row)) return row[idx];
    if (row && typeof row === 'object' && !(row instanceof Date)) {
      if (Object.prototype.hasOwnProperty.call(row, c.key)) return row[c.key];
      if (Object.prototype.hasOwnProperty.call(row, c.header)) return row[c.header];
      return null;
    }
    return idx === 0 ? row : null;
  };

  // resolve column types and number formats
  cols.forEach((c, ci) => {
    c.vals = rows.map(r => cellVal(r, c, ci));
    let t = c.type ? String(c.type).toLowerCase() : '';
    if (t === 'money' || t === 'currency') t = 'currency';
    if (t === 'int') t = 'integer';
    if (!t) {
      const vals = c.vals.filter(v => v != null && v !== '');
      if (vals.length && vals.every(v => typeof v === 'number')) t = 'number';
      else if (vals.length && vals.every(v => v instanceof Date)) t = 'date';
      else t = 'text';
    }
    c.type = t;
    c.numeric = NUM_TYPES.includes(t);
  });

  const sym = sh.currency || spec.currency || '$';
  cols.forEach(c => {
    if (c.format) c.numFmt = c.format;
    else if (c.type === 'currency') c.numFmt = sym + '#,##0.00';
    else if (c.type === 'percent') c.numFmt = '0.0%';
    else if (c.type === 'integer') c.numFmt = '#,##0';
    else if (c.type === 'number') {
      const allInt = c.vals.every(v => v == null || v === '' || (typeof v === 'number' && Number.isInteger(v)));
      c.numFmt = allInt ? '#,##0' : '#,##0.##';
    } else if (c.type === 'date') c.numFmt = 'yyyy-mm-dd';
  });

  const prepVal = (v, c) => {
    if (v == null || v === '') return null;
    if (c.type === 'date') {
      const d = toDate(v);
      return d instanceof Date && !isNaN(d.getTime()) ? d : String(v);
    }
    if (c.numeric) {
      if (typeof v === 'number') return v;
      const s = String(v).trim();
      const pct = c.type === 'percent' && /%\s*$/.test(s);
      const n = Number(s.replace(/[$€£,\s]/g, '').replace(/%$/, ''));
      if (Number.isFinite(n)) return pct ? n / 100 : n;
      return v;
    }
    return v;
  };

  // widths / wrapping
  cols.forEach(c => {
    if (!(Number(c.width) > 0)) {
      let mx = Math.max(8, c.header.length);
      c.vals.forEach(v => {
        const s = v instanceof Date ? '2000-00-00' : String(v == null ? '' : v);
        s.split('\n').forEach(line => { mx = Math.max(mx, line.length); });
      });
      c.width = Math.max(9, Math.min(46, mx + 3));
    } else c.width = Number(c.width);
    c.wrap = c.wrap != null ? !!c.wrap
      : (c.width >= 42 || c.vals.some(v => typeof v === 'string' && v.length > c.width * 1.05));
  });

  const name = String(sh.name || ('Sheet' + (si + 1))).replace(/[\\/?*\[\]:]/g, ' ').trim().slice(0, 31) || ('Sheet' + (si + 1));
  const views = [{ showGridLines: sh.gridlines === true }];
  const wantFreeze = sh.freeze !== false && (hasHeader || Number(sh.freeze_columns) > 0);
  if (wantFreeze) {
    views[0].state = 'frozen';
    views[0].ySplit = hasHeader && sh.freeze !== false ? 1 : 0;
    views[0].xSplit = Number(sh.freeze_columns) || 0;
  }
  const ws = wb.addWorksheet(name, { views, properties: { tabColor: { argb: 'FF' + accent } } });
  cols.forEach((c, ci) => { ws.getColumn(ci + 1).width = c.width; });

  // header
  if (hasHeader) {
    const hr = ws.getRow(1);
    hr.height = 24;
    cols.forEach((c, ci) => {
      const cell = hr.getCell(ci + 1);
      cell.value = c.header;
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + accent } };
      cell.alignment = { vertical: 'middle', horizontal: c.numeric ? 'right' : 'left', indent: c.numeric ? 0 : 1 };
      cell.border = { bottom: { style: 'thin', color: { argb: 'FF' + accent } } };
    });
  }

  // data
  let r = dataStart;
  rows.forEach((row, ri) => {
    const er = ws.getRow(r);
    let maxLines = 1;
    cols.forEach((c, ci) => {
      const cell = er.getCell(ci + 1);
      const val = prepVal(cellVal(row, c, ci), c);
      if (val !== null) cell.value = val;
      if (c.numeric && typeof val === 'number') cell.numFmt = c.numFmt;
      else if (c.type === 'date' && val instanceof Date) cell.numFmt = c.numFmt;
      cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF1F2937' } };
      cell.alignment = { vertical: 'middle', horizontal: c.numeric ? 'right' : 'left', wrapText: c.wrap, indent: c.numeric ? 0 : 1 };
      cell.border = { bottom: { style: 'hair', color: { argb: 'FF' + borderColor } } };
      if (sh.banded !== false && ri % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + bandFill } };
      }
      if (c.wrap && typeof val === 'string') {
        maxLines = Math.max(maxLines, val.split('\n').reduce((a, ln) => a + Math.max(1, Math.ceil(ln.length / Math.max(8, c.width * 1.05))), 0));
      }
    });
    er.height = Math.max(19, 15 * maxLines + 4);
    r++;
  });
  const dataEnd = r - 1;

  // totals row
  if (sh.totals && rows.length) {
    let picks = [];
    if (sh.totals === true) picks = cols.map((c, i) => ({ c, i })).filter(x => x.c.numeric);
    else if (Array.isArray(sh.totals)) {
      picks = sh.totals.map(t => {
        const i = typeof t === 'number' ? t - 1 : cols.findIndex(c => c.key === t || c.header === t);
        return i >= 0 && i < cols.length ? { c: cols[i], i } : null;
      }).filter(Boolean).filter(x => x.c.numeric);
    }
    if (picks.length) {
      let labelIdx = cols.findIndex((c, i) => !picks.some(p => p.i === i));
      if (labelIdx < 0) { labelIdx = 0; picks = picks.filter(p => p.i !== 0); }
      const tr = ws.getRow(r);
      tr.height = 22;
      cols.forEach((c, ci) => {
        const cell = tr.getCell(ci + 1);
        const pick = picks.find(p => p.i === ci);
        if (pick) {
          const L = colLetter(ci + 1);
          const sum = pick.c.vals.reduce((a, v) => a + (Number(prepVal(v, pick.c)) || 0), 0);
          cell.value = { formula: `SUM(${L}${dataStart}:${L}${dataEnd})`, result: sum };
          cell.numFmt = pick.c.numFmt;
          cell.alignment = { vertical: 'middle', horizontal: 'right' };
        } else if (ci === labelIdx) {
          cell.value = sh.total_label || spec.total_label || 'Total';
          cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
        }
        cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF111827' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2F7' } };
        cell.border = { top: { style: 'medium', color: { argb: 'FF' + accent } } };
      });
    }
  }

  if (hasHeader && sh.autofilter !== false) {
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: N } };
  }
  ws.pageSetup = {
    orientation: N > 5 ? 'landscape' : 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
  };
}

module.exports = { buildXlsx };
