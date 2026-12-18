/* GridToSheet — Excel (.xlsx) writer built on the locally bundled SheetJS (Apache-2.0).
 * No network access, no CDN: xsx.full.min.js lives inside the extension. */
(function (root) {
  'use strict';

  const Grid = root.GTSGrid;
  const Num = root.GTSNumbers;

  function getXLSX() {
    const X = root.XLSX;
    if (!X) throw new Error('SheetJS bundle is not loaded');
    return X;
  }

  function displayWidth(v) {
    let w = 0;
    const s = String(v == null ? '' : v);
    for (let i = 0; i < s.length; i++) {
      const code = s.charCodeAt(i);
      w += (code >= 0x1100 && (code <= 0x115f || (code >= 0x2e80 && code <= 0xa4cf) || (code >= 0xac00 && code <= 0xd7a3) || (code >= 0xf900 && code <= 0xfaff) || (code >= 0xfe30 && code <= 0xfe6f) || (code >= 0xff00 && code <= 0xff60) || (code >= 0xffe0 && code <= 0xffe6))) ? 2 : 1;
    }
    return w;
  }

  function sanitizeSheetName(name, used) {
    let n = String(name || 'Table').replace(/[\[\]\*\/\\\?:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31) || 'Table';
    if (!used.has(n.toLowerCase())) { used.add(n.toLowerCase()); return n; }
    for (let i = 2; i < 1000; i++) {
      const suffix = ' (' + i + ')';
      const candidate = n.slice(0, 31 - suffix.length) + suffix;
      if (!used.has(candidate.toLowerCase())) { used.add(candidate.toLowerCase()); return candidate; }
    }
    return n.slice(0, 26) + '-' + Date.now().toString(36);
  }

  /**
   * Turn one matrix into an xlsx worksheet:
   *  - unambiguous numbers become numeric cells with number formats (1,420 -> #,##0)
   *  - percentages -> 0.1425 with "0.00%", currency -> "$"#,##0.00
   *  - column widths fitted to content, header row frozen via auto-filter header
   */
  function buildSheet(rows, opts) {
    const XLSX = getXLSX();
    opts = opts || {};
    const data = Grid.normalizeRows(rows);
    const ws = XLSX.utils.aoa_to_sheet(data);
    if (!data.length) return ws;

    const hc = Math.max(0, Math.min(opts.headerRowCount == null ? 1 : opts.headerRowCount, data.length));
    const locale = opts.locale;
    const cols = Grid.columnCount(data);
    const widths = new Array(cols).fill(8);

    for (let r = 0; r < data.length; r++) {
      for (let c = 0; c < cols; c++) {
        const text = data[r][c];
        widths[c] = Math.min(60, Math.max(widths[c], displayWidth(text) + 3));
        const addr = XLSX.utils.encode_cell({ r: r, c: c });
        const cell = ws[addr];
        if (!cell) continue;
        if (r >= hc) {
          const p = Num.parseNumeric(text, { locale: locale });
          if (p) {
            const ex = Num.excelValue(p);
            cell.t = 'n';
            cell.v = ex.v;
            cell.z = ex.z;
            delete cell.w;
          }
        }
      }
    }

    ws['!cols'] = widths.map(function (w) { return { wch: w }; });

    if (opts.autofilter !== false && hc > 0 && data.length > hc) {
      ws['!autofilter'] = {
        ref: XLSX.utils.encode_range({ s: { r: hc - 1, c: 0 }, e: { r: data.length - 1, c: cols - 1 } })
      };
    }
    return ws;
  }

  /**
   * @param {Array<{name:string, rows:string[][], headerRowCount?:number}>} tables
   */
  function buildWorkbook(tables, opts) {
    const XLSX = getXLSX();
    const wb = XLSX.utils.book_new();
    const used = new Set();
    (tables || []).forEach(function (t, i) {
      const ws = buildSheet(t.rows, {
        headerRowCount: t.headerRowCount,
        locale: opts && opts.locale
      });
      XLSX.utils.book_append_sheet(wb, ws, sanitizeSheetName(t.name || ('Table ' + (i + 1)), used));
    });
    if (!wb.SheetNames.length) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['']]), 'Sheet1');
    }
    return wb;
  }

  function writeWorkbook(wb) {
    const XLSX = getXLSX();
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
    return new Uint8Array(out);
  }

  const GTSExporters = { buildSheet: buildSheet, buildWorkbook: buildWorkbook, writeWorkbook: writeWorkbook, sanitizeSheetName: sanitizeSheetName };
  root.GTSExporters = GTSExporters;
  if (typeof module !== 'undefined' && module.exports) module.exports = GTSExporters;
})(typeof globalThis !== 'undefined' ? globalThis : self);
