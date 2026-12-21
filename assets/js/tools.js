/* GridToSheet free web tools — shared controller (runs entirely in the browser). */
(function () {
  'use strict';

  if (typeof document === 'undefined') return;
  const tool = document.body && document.body.dataset ? document.body.dataset.tool : '';
  if (!tool) return;

  const Grid = window.GTSGrid;
  const Num = window.GTSNumbers;
  const Parse = window.GSTParse;

  const $ = function (id) { return document.getElementById(id); };
  const input = $('toolInput');
  const statusEl = $('toolStatus');
  const previewWrap = $('previewWrap');
  const previewMeta = $('previewMeta');
  const previewTable = $('previewTable');
  const actionsEl = $('resultActions');
  const tablePicker = $('tablePicker');

  const locale = function () { return (navigator.language || 'en').toLowerCase().slice(0, 2); };

  function track(name, params) {
    if (typeof window.gtag !== 'function') return;
    try { window.gtag('event', name, params || {}); } catch (err) { /* analytics must never break the page */ }
  }

  function stamp() {
    const d = new Date();
    const p = function (n) { return String(n).padStart(2, '0'); };
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '-' + p(d.getHours()) + p(d.getMinutes());
  }

  function effectiveHeader(t) {
    return Math.max(1, Math.min(t.headerRowCount || 1, t.matrix.length || 1));
  }

  function tableToJSON(t) {
    const hc = effectiveHeader(t);
    const labels = Grid.headerLabels(t.matrix, hc).map(function (l, i) { return l || ('Column ' + (i + 1)); });
    const seen = {};
    const keys = labels.map(function (l) {
      let k = l; let n = 2;
      while (seen[k]) { k = l + ' (' + n + ')'; n++; }
      seen[k] = true;
      return k;
    });
    const out = [];
    for (let r = hc; r < t.matrix.length; r++) {
      const obj = {};
      keys.forEach(function (k, c) { obj[k] = t.matrix[r][c] == null ? '' : t.matrix[r][c]; });
      out.push(obj);
    }
    return JSON.stringify(out, null, 2) + '\n';
  }

  function xlsxBytes(t) {
    const wb = window.GTSExporters.buildWorkbook([{
      name: t.label || 'Table 1',
      rows: t.matrix,
      headerRowCount: effectiveHeader(t)
    }], { locale: locale() });
    return window.GTSExporters.writeWorkbook(wb);
  }

  const TOOLS = {
    csv: {
      inputMode: 'auto',
      stem: 'table',
      download: {
        label: 'Download CSV', ext: 'csv', mime: 'text/csv;charset=utf-8',
        build: function (t) { return Grid.rowsToCSV(t.matrix); }
      },
      copy: { label: 'Copy CSV', build: function (t) { return Grid.rowsToCSV(t.matrix).replace(/^\uFEFF/, ''); } }
    },
    excel: {
      inputMode: 'auto',
      stem: 'table',
      download: {
        label: 'Download Excel (.xlsx)', ext: 'xlsx',
        mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        build: function (t) { return xlsxBytes(t); }
      },
      copy: { label: 'Copy for Excel / Google Sheets', rich: true, build: function (t) { return Grid.rowsToTSV(t.matrix); }, html: function (t) { return Grid.rowsToHTML(t.matrix, { headerRowCount: effectiveHeader(t) }); } }
    },
    markdown: {
      inputMode: 'auto',
      stem: 'table',
      download: {
        label: 'Download Markdown (.md)', ext: 'md', mime: 'text/markdown;charset=utf-8',
        build: function (t) { return Grid.rowsToMarkdown(t.matrix, { headerRowCount: effectiveHeader(t) }) + '\n'; }
      },
      copy: { label: 'Copy Markdown', build: function (t) { return Grid.rowsToMarkdown(t.matrix, { headerRowCount: effectiveHeader(t) }); } }
    },
    json: {
      inputMode: 'auto',
      stem: 'table',
      download: {
        label: 'Download JSON', ext: 'json', mime: 'application/json;charset=utf-8',
        build: function (t) { return tableToJSON(t); }
      },
      copy: { label: 'Copy JSON', build: function (t) { return tableToJSON(t); } }
    },
    'csv-to-markdown': {
      inputMode: 'text',
      stem: 'table',
      download: {
        label: 'Download Markdown (.md)', ext: 'md', mime: 'text/markdown;charset=utf-8',
        build: function (t) { return Grid.rowsToMarkdown(t.matrix, { headerRowCount: 1 }) + '\n'; }
      },
      copy: { label: 'Copy Markdown', build: function (t) { return Grid.rowsToMarkdown(t.matrix, { headerRowCount: 1 }); } }
    }
  };

  const cfg = TOOLS[tool];
  if (!cfg) return;

  let tables = [];
  let active = 0;
  let lastExtractSig = '';

  function setStatus(text, kind) {
    statusEl.textContent = text || '';
    statusEl.className = 'status' + (kind ? ' ' + kind : '');
  }

  function renderPreview() {
    const t = tables[active];
    if (!t || !t.matrix.length) {
      previewWrap.hidden = true;
      actionsEl.hidden = true;
      return;
    }
    previewWrap.hidden = false;
    actionsEl.hidden = false;
    const hc = effectiveHeader(t);
    const cols = Grid.columnCount(t.matrix);
    const labels = Grid.headerLabels(t.matrix, hc);
    const maxRows = 8, maxCols = 12;
    const shownCols = Math.min(cols, maxCols);
    const body = t.matrix.slice(hc, hc + maxRows);

    previewMeta.textContent = 'Preview: ' + t.rows + ' rows × ' + t.cols + ' columns' +
      (t.rows > hc + maxRows ? ' — showing the first ' + maxRows + ' data rows' : '');

    previewTable.innerHTML = '';
    const thead = document.createElement('thead');
    const htr = document.createElement('tr');
    for (let c = 0; c < shownCols; c++) {
      const th = document.createElement('th');
      th.textContent = labels[c] || Grid.columnName(c);
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    previewTable.appendChild(thead);
    const tbody = document.createElement('tbody');
    body.forEach(function (r) {
      const tr = document.createElement('tr');
      for (let c = 0; c < shownCols; c++) {
        const td = document.createElement('td');
        const text = r[c] == null ? '' : String(r[c]);
        td.textContent = text;
        if (Grid.isNumericCell(text)) td.className = 'num';
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    });
    previewTable.appendChild(tbody);

    if (tablePicker) {
      if (tables.length > 1) {
        tablePicker.hidden = false;
        tablePicker.innerHTML = '';
        tables.forEach(function (tb, i) {
          const b = document.createElement('button');
          b.type = 'button';
          b.className = 'btn btn-sm' + (i === active ? ' btn-primary' : '');
          b.textContent = (tb.label || 'Table ' + (i + 1)) + ' · ' + tb.rows + '×' + tb.cols;
          b.addEventListener('click', function () { active = i; renderPreview(); });
          tablePicker.appendChild(b);
        });
      } else {
        tablePicker.hidden = true;
      }
    }
    updateActions();
  }

  function activeTable() { return tables[active]; }

  function buildActions() {
    actionsEl.innerHTML = '';
    const dl = document.createElement('button');
    dl.type = 'button'; dl.className = 'btn btn-primary'; dl.id = 'toolDownload'; dl.textContent = cfg.download.label;
    dl.addEventListener('click', function () {
      const t = activeTable(); if (!t) return;
      const data = cfg.download.build(t);
      const name = 'gridtosheet-' + Grid.slugify(t.label || cfg.stem) + '-' + stamp() + '.' + cfg.download.ext;
      const blob = new Blob([data], { type: cfg.download.mime });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = name;
      document.body.appendChild(a); a.click(); a.remove();
      setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
      setStatus('Saved ' + name + ' to your downloads.', 'ok');
      track('tool_download', { tool: tool, format: cfg.download.ext, rows: t.rows, cols: t.cols });
      if (tool === 'excel') {
        track('excel_export', { tool: tool, method: 'download', rows: t.rows, cols: t.cols });
      }
    });
    actionsEl.appendChild(dl);

    if (cfg.copy) {
      const cp = document.createElement('button');
      cp.type = 'button'; cp.className = 'btn'; cp.id = 'toolCopy'; cp.textContent = cfg.copy.label;
      cp.addEventListener('click', async function () {
        const t = activeTable(); if (!t) return;
        const text = cfg.copy.build(t);
        let ok = false;
        if (cfg.copy.rich && navigator.clipboard && window.ClipboardItem) {
          try {
            await navigator.clipboard.write([new ClipboardItem({
              'text/html': new Blob([cfg.copy.html(t)], { type: 'text/html' }),
              'text/plain': new Blob([text], { type: 'text/plain' })
            })]);
            ok = true;
          } catch (_) { ok = false; }
        }
        if (!ok) {
          try { await navigator.clipboard.writeText(text); ok = true; } catch (_) {
            try {
              const ta = document.createElement('textarea');
              ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
              document.body.appendChild(ta); ta.select();
              ok = document.execCommand('copy'); ta.remove();
            } catch (__) { ok = false; }
          }
        }
        setStatus(ok ? 'Copied to your clipboard.' : 'Could not access the clipboard — use the download button instead.', ok ? 'ok' : 'err');
        track('tool_copy', { tool: tool, format: cfg.download.ext, rows: t.rows, cols: t.cols, success: ok });
        if (tool === 'excel') {
          track('excel_export', { tool: tool, method: 'copy', rows: t.rows, cols: t.cols });
        }
      });
      actionsEl.appendChild(cp);
    }
  }

  function updateActions() { /* actions are rebuilt once in buildActions */ }

  function parseNow() {
    const raw = input.value;
    if (!raw.trim()) {
      tables = []; active = 0;
      lastExtractSig = '';
      setStatus('');
      renderPreview();
      return;
    }
    const res = Parse.parseInput(raw, { mode: cfg.inputMode });
    if (res.kind === 'html') {
      tables = res.tables.map(function (t, i) { t.label = 'Table ' + (i + 1); return t; });
      if (!tables.length) {
        lastExtractSig = '';
        setStatus('No <table> found in the pasted HTML. Copy the table from the page (select it and press Ctrl+C) and paste again.', 'err');
        active = 0; renderPreview(); return;
      }
      active = 0;
      setStatus(tables.length > 1 ? 'Found ' + tables.length + ' tables — pick one below.' : 'Table detected — ready to export.', 'ok');
    } else {
      const t = res.tables[0];
      tables = (t && t.matrix && t.matrix.length) ? [Object.assign(t, { label: 'Table 1' })] : [];
      active = 0;
      if (!tables.length) {
        lastExtractSig = '';
        setStatus('Nothing to convert yet — paste a table, CSV or TSV text.', 'err');
      }
      else setStatus('Parsed ' + t.rows + ' rows × ' + t.cols + ' columns.', 'ok');
    }
    const sig = tool + ':' + tables.map(function (tb) { return tb.rows + 'x' + tb.cols; }).join(',');
    if (tables.length && sig !== lastExtractSig) {
      lastExtractSig = sig;
      track('table_extract', { tool: tool, tables: tables.length, rows: tables[0].rows, cols: tables[0].cols });
    }
    renderPreview();
  }

  let timer = null;
  input.addEventListener('input', function () {
    clearTimeout(timer);
    timer = setTimeout(parseNow, 180);
  });

  async function pasteFromClipboard() {
    setStatus('Reading clipboard…');
    const clip = await Parse.readClipboard();
    let inserted = false;
    if (clip.html && /<table[\s>]/i.test(clip.html)) {
      input.value = clip.html;
      inserted = true;
    } else if (clip.text) {
      input.value = clip.text;
      inserted = true;
    }
    if (!inserted) {
      setStatus('Clipboard is empty or access was blocked — click inside the box and press Ctrl+V (⌘V) instead.', 'err');
      return;
    }
    parseNow();
  }

  const pasteBtn = $('toolPasteBtn');
  if (pasteBtn) pasteBtn.addEventListener('click', function () {
    if (navigator.clipboard && navigator.clipboard.read) pasteFromClipboard();
    else { input.focus(); setStatus('Press Ctrl+V (⌘V) to paste into the box.', ''); }
  });
  const clearBtn = $('toolClearBtn');
  if (clearBtn) clearBtn.addEventListener('click', function () { input.value = ''; parseNow(); input.focus(); });
  const fileInput = $('toolFile');
  if (fileInput) fileInput.addEventListener('change', function () {
    const f = fileInput.files && fileInput.files[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = function () { input.value = String(reader.result || ''); parseNow(); };
    reader.readAsText(f);
    fileInput.value = '';
  });
  if (input) {
    ['dragenter', 'dragover'].forEach(function (ev) {
      input.addEventListener(ev, function (e) { e.preventDefault(); input.classList.add('drag'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      input.addEventListener(ev, function (e) { e.preventDefault(); input.classList.remove('drag'); });
    });
    input.addEventListener('drop', function (e) {
      const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) {
        const reader = new FileReader();
        reader.onload = function () { input.value = String(reader.result || ''); parseNow(); };
        reader.readAsText(f);
      }
    });
    input.addEventListener('paste', function () { setTimeout(parseNow, 30); });
  }

  buildActions();
  if (input && input.value.trim()) parseNow();
})();
