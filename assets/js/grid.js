/* GridToSheet — matrix helpers and text exporters (CSV / TSV / Markdown / HTML) */
(function (root) {
  'use strict';

  const Num = root.GTSNumbers || (typeof require === 'function' ? require('./numbers.js') : null);

  function cleanCell(v) {
    return String(v == null ? '' : v)
      .replace(/\u00a0/g, ' ')
      .split(/\r?\n/)
      .map(function (line) { return line.replace(/[ \t]+/g, ' ').trim(); })
      .filter(Boolean)
      .join('\n');
  }

  function columnName(i) {
    let s = '';
    let n = i + 1;
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function columnCount(rows) {
    let n = 0;
    for (let i = 0; i < rows.length; i++) n = Math.max(n, rows[i].length);
    return n;
  }

  function normalizeRows(rows) {
    const cols = columnCount(rows);
    return rows.map(function (r) {
      const out = r.slice();
      while (out.length < cols) out.push('');
      return out;
    });
  }

  /** Merge multi-row headers into one label per column ("2024 / Q1 / Revenue"). */
  function headerLabels(rows, headerRowCount) {
    const cols = columnCount(rows);
    const hc = Math.max(1, Math.min(headerRowCount || 1, rows.length || 1));
    const labels = [];
    for (let c = 0; c < cols; c++) {
      const parts = [];
      for (let r = 0; r < hc; r++) {
        const v = cleanCell((rows[r] || [])[c] || '');
        if (v && parts[parts.length - 1] !== v) parts.push(v.replace(/\s*\n\s*/g, ' '));
      }
      labels.push(parts.join(' / ') || ('Column ' + (c + 1)));
    }
    return labels;
  }

  function applyColumns(rows, keepIndices) {
    if (!Array.isArray(keepIndices) || !keepIndices.length) return rows;
    const keep = keepIndices.slice().sort(function (a, b) { return a - b; });
    return rows.map(function (r) {
      return keep.map(function (c) { return r[c] == null ? '' : r[c]; });
    });
  }

  function applyFilter(rows, query, headerRowCount) {
    const q = String(query || '').trim().toLowerCase();
    if (!q) return rows;
    const hc = Math.max(0, Math.min(headerRowCount || 0, rows.length));
    const head = rows.slice(0, hc);
    const body = rows.slice(hc).filter(function (r) {
      return r.some(function (c) { return String(c || '').toLowerCase().indexOf(q) !== -1; });
    });
    return head.concat(body);
  }

  function isNumericCell(text) {
    return !!(Num && Num.parseNumeric(text));
  }

  function looksNumericColumn(bodyRows, col) {
    let seen = 0;
    for (let i = 0; i < bodyRows.length; i++) {
      const v = cleanCell((bodyRows[i] || [])[col] || '');
      if (!v) continue;
      seen++;
      if (!isNumericCell(v)) return false;
    }
    return seen > 0;
  }

  /* ---------- CSV / TSV ---------- */

  function guardFormula(s) {
    // Stop spreadsheet formula injection (cell starting with = + - @) while keeping
    // real negative numbers like -4,250 as plain values.
    if (/^[=+\-@\t\r]/.test(s) && !isNumericCell(s)) return "'" + s;
    return s;
  }

  function csvCell(v, opts) {
    let s = String(v == null ? '' : v);
    if (!opts || opts.guardFormula !== false) s = guardFormula(s);
    if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function rowsToCSV(rows, opts) {
    opts = opts || {};
    const delimiter = opts.delimiter || ',';
    const body = rows.map(function (r) {
      return r.map(function (c) {
        return delimiter === ',' ? csvCell(c, opts) : (function () {
          let s = String(c == null ? '' : c);
          if (opts.guardFormula !== false) s = guardFormula(s);
          if (/["\r\n]/.test(s) || s.indexOf(delimiter) !== -1) return '"' + s.replace(/"/g, '""') + '"';
          return s;
        })();
      }).join(delimiter);
    }).join('\r\n');
    return (opts.bom === false ? '' : '\uFEFF') + body + '\r\n';
  }

  function tsvEscape(v, opts) {
    let s = String(v == null ? '' : v);
    if (!opts || opts.guardFormula !== false) s = guardFormula(s);
    // Tabs and line breaks would break the grid on paste, so collapse them.
    return s.replace(/\t/g, ' ').replace(/\r?\n/g, ' ');
  }

  function rowsToTSV(rows, opts) {
    return rows.map(function (r) { return r.map(function (c) { return tsvEscape(c, opts); }).join('\t'); }).join('\r\n');
  }

  /* ---------- Markdown ---------- */

  function mdEscape(v) {
    return String(v == null ? '' : v)
      .replace(/\|/g, '\\|')
      .replace(/\r?\n/g, '<br>')
      .trim();
  }

  function rowsToMarkdown(rows, opts) {
    opts = opts || {};
    if (!rows.length) return '';
    const hc = Math.max(1, Math.min(opts.headerRowCount || 1, rows.length));
    const cols = columnCount(rows);
    const header = headerLabels(rows, hc);
    const body = rows.slice(hc);
    const aligns = [];
    for (let c = 0; c < cols; c++) {
      aligns.push(opts.alignNumeric !== false && looksNumericColumn(body, c) ? '---:' : '---');
    }
    const lines = [];
    lines.push('| ' + header.map(mdEscape).join(' | ') + ' |');
    lines.push('| ' + aligns.join(' | ') + ' |');
    body.forEach(function (r) {
      const cells = [];
      for (let c = 0; c < cols; c++) cells.push(mdEscape(r[c] == null ? '' : r[c]));
      lines.push('| ' + cells.join(' | ') + ' |');
    });
    return lines.join('\n');
  }

  /* ---------- HTML (for rich clipboard paste into Excel / Google Sheets) ---------- */

  function htmlEscape(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function rowsToHTML(rows, opts) {
    opts = opts || {};
    const hc = Math.max(0, Math.min(opts.headerRowCount == null ? 1 : opts.headerRowCount, rows.length));
    const parts = ['<meta charset="utf-8"><table border="1" cellspacing="0" cellpadding="4" style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:11pt">'];
    if (hc > 0) {
      parts.push('<thead>');
      for (let r = 0; r < hc; r++) {
        parts.push('<tr>' + rows[r].map(function (c) {
          return '<th style="background:#eef2ff;font-weight:bold;text-align:left;white-space:pre-wrap">' + htmlEscape(c).replace(/\n/g, '<br>') + '</th>';
        }).join('') + '</tr>');
      }
      parts.push('</thead>');
    }
    parts.push('<tbody>');
    for (let r = hc; r < rows.length; r++) {
      parts.push('<tr>' + rows[r].map(function (c) {
        return '<td style="white-space:pre-wrap">' + htmlEscape(c).replace(/\n/g, '<br>') + '</td>';
      }).join('') + '</tr>');
    }
    parts.push('</tbody></table>');
    return parts.join('');
  }

  /* ---------- filenames ---------- */

  function slugify(s, fallback) {
    const out = String(s || '').toLowerCase().normalize('NFKD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 48);
    return out || (fallback || 'table');
  }

  function timestamp(d) {
    const x = d || new Date();
    const p = function (n) { return String(n).padStart(2, '0'); };
    return x.getFullYear() + p(x.getMonth() + 1) + p(x.getDate()) + '-' + p(x.getHours()) + p(x.getMinutes());
  }

  function filename(base, ext, date) {
    return 'gridtosheet-' + slugify(base) + '-' + timestamp(date) + '.' + ext;
  }

  const GTSGrid = {
    cleanCell: cleanCell,
    columnName: columnName,
    columnCount: columnCount,
    normalizeRows: normalizeRows,
    headerLabels: headerLabels,
    applyColumns: applyColumns,
    applyFilter: applyFilter,
    isNumericCell: isNumericCell,
    looksNumericColumn: looksNumericColumn,
    guardFormula: guardFormula,
    rowsToCSV: rowsToCSV,
    rowsToTSV: rowsToTSV,
    rowsToMarkdown: rowsToMarkdown,
    rowsToHTML: rowsToHTML,
    htmlEscape: htmlEscape,
    slugify: slugify,
    filename: filename,
    timestamp: timestamp
  };

  root.GTSGrid = GTSGrid;
  if (typeof module !== 'undefined' && module.exports) module.exports = GTSGrid;
})(typeof globalThis !== 'undefined' ? globalThis : self);
