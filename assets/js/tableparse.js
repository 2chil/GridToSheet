/* GridToSheet web tools — turn pasted clipboard content (HTML table, CSV, TSV) into matrices. */
(function (root) {
  'use strict';

  function clean(v) {
    return String(v == null ? '' : v)
      .replace(/\u00a0/g, ' ')
      .replace(/\r\n?/g, '\n')
      .split('\n')
      .map(function (l) { return l.replace(/[ \t]+/g, ' ').trim(); })
      .filter(Boolean)
      .join('\n');
  }

  function cellText(el) {
    // keep line structure for <br> and block children
    const clone = el.cloneNode(true);
    clone.querySelectorAll('script,style,noscript,template,svg').forEach(function (n) { n.remove(); });
    clone.querySelectorAll('br').forEach(function (b) { b.replaceWith('\n'); });
    return clean(clone.textContent || '');
  }

  function extractTable(tableEl) {
    const trs = Array.from(tableEl.querySelectorAll('tr')).filter(function (tr) { return tr.closest('table') === tableEl; });
    const grid = [];
    let maxCols = 0;
    trs.forEach(function (tr, r) {
      grid[r] = grid[r] || [];
      const inHead = !!tr.closest('thead');
      let c = 0;
      Array.from(tr.children).forEach(function (cell) {
        if (!/^(TD|TH)$/.test(cell.tagName)) return;
        while (grid[r][c] !== undefined) c++;
        const cs = Math.max(1, Math.min(60, parseInt(cell.getAttribute('colspan') || '1', 10) || 1));
        const rs = Math.max(1, Math.min(500, parseInt(cell.getAttribute('rowspan') || '1', 10) || 1));
        const text = cellText(cell);
        const isHeader = cell.tagName === 'TH' || inHead;
        for (let dr = 0; dr < rs && r + dr < trs.length; dr++) {
          grid[r + dr] = grid[r + dr] || [];
          for (let dc = 0; dc < cs; dc++) {
            const cc = c + dc;
            if (grid[r + dr][cc] !== undefined) continue;
            grid[r + dr][cc] = { text: text, isHeader: isHeader };
          }
        }
        c += cs;
        if (c > maxCols) maxCols = c;
      });
    });
    const rows = [];
    for (let r = 0; r < grid.length; r++) {
      const row = grid[r] || [];
      const out = [];
      for (let c = 0; c < maxCols; c++) out.push(row[c] || { text: '', isHeader: false });
      rows.push(out);
    }
    while (rows.length && rows[rows.length - 1].every(function (x) { return !x.text; })) rows.pop();
    let cols = maxCols;
    while (cols > 0 && rows.every(function (r) { return !r[cols - 1].text; })) cols--;
    const trimmed = rows.map(function (r) { return r.slice(0, cols); });
    let hc = 0;
    for (let r = 0; r < trimmed.length; r++) {
      const filled = trimmed[r].filter(function (x) { return x.text; });
      if (!filled.length) continue;
      const th = filled.filter(function (x) { return x.isHeader; }).length;
      if (th >= Math.ceil(filled.length * 0.6)) hc = r + 1; else break;
    }
    if (hc > trimmed.length) hc = trimmed.length;
    return {
      matrix: trimmed.map(function (r) { return r.map(function (x) { return x.text; }); }),
      headerRowCount: hc,
      rows: trimmed.length,
      cols: cols
    };
  }

  function parseHTMLTables(html) {
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    doc.querySelectorAll('script,style,noscript,template').forEach(function (n) { n.remove(); });
    const all = Array.from(doc.querySelectorAll('table'));
    const top = all.filter(function (t) { return !(t.parentElement && t.parentElement.closest('table')); });
    return top.map(extractTable).filter(function (r) { return r.rows >= 1 && r.cols >= 1; });
  }

  function detectDelimiter(text) {
    const firstLines = String(text || '').split(/\r?\n/).filter(function (l) { return l.trim(); }).slice(0, 5).join('\n');
    const tabs = (firstLines.match(/\t/g) || []).length;
    const commas = (firstLines.match(/,/g) || []).length;
    const semis = (firstLines.match(/;/g) || []).length;
    const pipes = (firstLines.match(/\|/g) || []).length;
    if (tabs && tabs >= commas && tabs >= semis) return '\t';
    if (semis > commas) return ';';
    if (!commas && pipes > 3) return '|';
    return ',';
  }

  function parseDelimited(text, delimiter) {
    const src = String(text || '').replace(/^\uFEFF/, '');
    const delim = delimiter || detectDelimiter(src);
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;
    for (let i = 0; i < src.length; i++) {
      const ch = src[i];
      if (inQuotes) {
        if (ch === '"') {
          if (src[i + 1] === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else field += ch;
      } else if (ch === '"' && field === '') {
        inQuotes = true;
      } else if (ch === delim) {
        row.push(field); field = '';
      } else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && src[i + 1] === '\n') i++;
        row.push(field); field = '';
        rows.push(row); row = [];
      } else field += ch;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    // drop trailing empty rows
    const cleaned = rows.map(function (r) { return r.map(clean); }).filter(function (r) { return r.some(Boolean); });
    if (!cleaned.length) return { matrix: [], headerRowCount: 0, rows: 0, cols: 0 };
    const cols = Math.max.apply(null, cleaned.map(function (r) { return r.length; }));
    const matrix = cleaned.map(function (r) { while (r.length < cols) r.push(''); return r; });

    // Markdown pipe table? strip separator row (| --- | ---: |)
    if (!delimiter && delim === '|') {
      const isSep = function (r) { return r.every(function (c) { return /^:?-{2,}:?$/.test(c.trim()); }); };
      const idx = matrix.findIndex(isSep);
      if (idx >= 0) matrix.splice(idx, 1);
    }
    return { matrix: matrix, headerRowCount: 1, rows: matrix.length, cols: cols };
  }

  /** Parse whatever the user pasted. HTML wins when it contains a <table>. */
  function parseInput(text, opts) {
    const src = String(text || '');
    const mode = (opts && opts.mode) || 'auto';
    if (mode !== 'text' && /<table[\s>]/i.test(src)) {
      const tables = parseHTMLTables(src);
      if (tables.length) return { kind: 'html', tables: tables };
    }
    if (mode === 'html') return { kind: 'html', tables: [] };
    if (!src.trim()) return { kind: 'none', tables: [] };
    return { kind: 'text', tables: [parseDelimited(src)] };
  }

  /** Read clipboard HTML + text (requires a user gesture, e.g. a Paste button click). */
  async function readClipboard() {
    if (navigator.clipboard && navigator.clipboard.read) {
      try {
        const items = await navigator.clipboard.read();
        let html = '', text = '';
        for (const it of items) {
          if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text();
          if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text();
        }
        return { html: html, text: text };
      } catch (_) {}
    }
    if (navigator.clipboard && navigator.clipboard.readText) {
      try { return { html: '', text: await navigator.clipboard.readText() }; } catch (_) {}
    }
    return { html: '', text: '' };
  }

  const GSTParse = { parseInput: parseInput, parseHTMLTables: parseHTMLTables, parseDelimited: parseDelimited, readClipboard: readClipboard, detectDelimiter: detectDelimiter, extractTable: extractTable };
  root.GSTParse = GSTParse;
  if (typeof module !== 'undefined' && module.exports) module.exports = GSTParse;
})(typeof globalThis !== 'undefined' ? globalThis : self);
