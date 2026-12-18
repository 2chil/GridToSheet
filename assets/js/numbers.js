/* GridToSheet — locale-aware number parsing
 *
 * Web tables show numbers in many formats: 1,420 · 1.420,50 · 1 420,50 · $1,240.50 ·
 * 12,5 % · (450.00) · 1,420원. When GridToSheet writes a real .xlsx it turns
 * unambiguous numbers into numeric cells with the matching Excel number format.
 *
 * The rules below are deliberately conservative — anything ambiguous or code-like
 * (leading zeros, long IDs, phone numbers, dates, ranges) stays text.
 *
 * "1,420"-style values: a single comma followed by exactly three digits is ALWAYS
 * read as a thousands separator (1,420 -> 1420), never as the decimal comma 1.42.
 * A single dot followed by three digits is decimal in en/ko/ja and a thousands
 * separator in de/es (1.420 -> 1.42 in English, 1420 in German).
 */
(function (root) {
  'use strict';

  const CURRENCY_PREFIX = /^(US\$|CA\$|AU\$|HK\$|NT\$|NZ\$|R\$|S\$|CHF|kr\.?|zł|Kč|[$€£¥₩₹₽₺₪₫฿₱₴₦₲₵₡₸₼₾])\s*/;
  const CURRENCY_SUFFIX = /\s*(US\$|CA\$|AU\$|HK\$|NT\$|NZ\$|R\$|[$€£¥₩₹₽₺₪₫฿₱₴₦₲₵₡₸₼₾]|원|円|元|kr)$/;

  function stripSpaces(s) {
    // group separators that are whitespace (regular, NBSP, narrow NBSP, thin space, apostrophe)
    return s.replace(/[ '\u2019\u00a0\u202f\u2009]/g, '');
  }

  function validGroups(intPart, grp) {
    const parts = intPart.split(grp);
    if (parts.length < 2) return false;
    if (!/^\d{1,3}$/.test(parts[0])) return false;
    for (let i = 1; i < parts.length; i++) {
      if (!/^\d{3}$/.test(parts[i])) return false;
    }
    return true;
  }

  /**
   * Parse a displayed cell value as a number.
   * @param {string} raw
   * @param {{locale?: string}} [opts] locale hint such as "en", "de", "ko"
   * @returns {null | {value:number, kind:'number'|'percent'|'currency', currency:string,
   *   prefix:string, suffix:string, decimals:number, grouped:boolean, negative:boolean, raw:string}}
   */
  function parseNumeric(raw, opts) {
    if (raw == null) return null;
    const original = String(raw);
    let s = original.replace(/\u00a0|\u202f|\u2009/g, ' ').trim();
    if (!s || s.length > 64) return null;

    let negative = false;
    if (/^\(.*\)$/.test(s)) { negative = true; s = s.slice(1, -1).trim(); }
    if (/^[-−]/.test(s)) { negative = !negative; s = s.slice(1).trim(); }
    else if (/^\+/.test(s)) { s = s.slice(1).trim(); }
    if (!s) return null;

    let percent = false;
    if (/\s*%\s*$/.test(s)) { percent = true; s = s.replace(/\s*%\s*$/, '').trim(); }
    else if (/^%\s*/.test(s)) { percent = true; s = s.replace(/^%\s*/, '').trim(); }

    let prefix = '';
    let suffix = '';
    const pre = s.match(CURRENCY_PREFIX);
    if (pre) { prefix = pre[1]; s = s.slice(pre[0].length).trim(); }
    if (!s) return null;
    if (!prefix) {
      const suf = s.match(CURRENCY_SUFFIX);
      if (suf) { suffix = suf[1]; s = s.slice(0, s.length - suf[0].length).trim(); }
    }
    if (!s) return null;

    // Only digits and separators may remain. Anything else (letters, slashes, dates) stays text.
    if (!/^\d[\d.,'’ \u2019\u00a0\u202f\u2009]*$/.test(s)) return null;
    if (!/\d$/.test(s)) return null;

    s = stripSpaces(s);
    if (!/^\d[\d.,]*$/.test(s)) return null;

    const commas = (s.match(/,/g) || []).length;
    const dots = (s.match(/\./g) || []).length;
    const locale = String((opts && opts.locale) || (root.GTS_I18N && root.GTS_I18N.lang && root.GTS_I18N.lang()) || 'en').toLowerCase();
    const dotGroups = /^(de|es|fr|it|pt|nl|tr|pl|cs|sv|da|fi|nb|ru|uk|vi|id)/.test(locale);

    let intStr = '';
    let decStr = '';
    let grouped = false;

    if (commas && dots) {
      const decSepIsDot = s.lastIndexOf('.') > s.lastIndexOf(',');
      const grp = decSepIsDot ? ',' : '.';
      const dec = decSepIsDot ? '.' : ',';
      const idx = s.lastIndexOf(dec);
      const intPart = s.slice(0, idx);
      const decPart = s.slice(idx + 1);
      if (!/^\d+$/.test(decPart)) return null;
      if (!validGroups(intPart, grp)) return null;
      intStr = intPart.split(grp).join('');
      decStr = decPart;
      grouped = true;
    } else if (commas || dots) {
      const sep = commas ? ',' : '.';
      const count = commas || dots;
      if (count > 1) {
        if (!validGroups(s, sep)) return null;
        intStr = s.split(sep).join('');
        grouped = true;
      } else {
        const idx = s.indexOf(sep);
        const a = s.slice(0, idx);
        const b = s.slice(idx + 1);
        if (!/^\d+$/.test(a) || !/^\d+$/.test(b)) return null;
        const looksGrouped = b.length === 3 && a.length >= 1 && a.length <= 3 && a[0] !== '0';
        let isGrouping = false;
        if (looksGrouped) {
          if (sep === ',') isGrouping = true; // 1,420 -> 1420 (always)
          else isGrouping = dotGroups;          // 1.420 -> 1420 in de/es, 1.42 otherwise
        }
        if (isGrouping) { intStr = a + b; grouped = true; }
        else { intStr = a; decStr = b; }
      }
    } else {
      intStr = s;
    }

    if (!/^\d+$/.test(intStr)) return null;
    if (decStr && !/^\d+$/.test(decStr)) return null;
    // Leading zeros (codes, ZIPs, product IDs) and very long IDs stay text.
    if (intStr.length > 1 && intStr[0] === '0') return null;
    if (intStr.length + decStr.length > 15) return null;

    const value = Number(intStr + (decStr ? '.' + decStr : ''));
    if (!Number.isFinite(value)) return null;

    return {
      value: negative ? -value : value,
      kind: percent ? 'percent' : (prefix || suffix ? 'currency' : 'number'),
      currency: prefix || suffix || '',
      prefix: prefix || '',
      suffix: suffix || '',
      decimals: decStr.length,
      grouped,
      negative,
      raw: original
    };
  }

  function escapeFormatSymbol(sym) {
    return String(sym).replace(/"/g, '""');
  }

  /**
   * Excel number format + numeric value for a parsed number.
   * Percent values are stored as fractions (14.25 -> 0.1425 with "0.00%"), like Excel expects.
   */
  function excelValue(p) {
    const zeros = p.decimals > 0 ? '.' + '0'.repeat(Math.min(p.decimals, 10)) : '';
    const base = (p.grouped || p.decimals > 0 || Math.abs(p.value) >= 1000 ? '#,##0' : '0') + zeros;
    if (p.kind === 'percent') {
      return { v: p.value / 100, z: '0' + zeros + '%' };
    }
    if (p.kind === 'currency') {
      let z = base;
      if (p.prefix) z = '"' + escapeFormatSymbol(p.prefix) + '"' + z;
      if (p.suffix) z = z + '"' + escapeFormatSymbol(p.suffix) + '"';
      return { v: p.value, z: z };
    }
    return { v: p.value, z: base };
  }

  const GTSParseResult = { parseNumeric, excelValue };
  root.GTSNumbers = GTSParseResult;
  if (typeof module !== 'undefined' && module.exports) module.exports = GTSParseResult;
})(typeof globalThis !== 'undefined' ? globalThis : self);
