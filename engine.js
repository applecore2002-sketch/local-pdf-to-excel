/**
 * engine.js — Local-First PDF Table -> Excel (.xlsx) & CSV engine.
 * Zero dependencies. Pure browser JavaScript (ES module).
 *
 * Exports:
 *   reconstructTablesFromPages(pages, options)
 *   parseAccountingNumber(cell)
 *   toAccountingRows(headers, rows)
 *   buildCsvString(headers, rows)
 *   buildXlsxUint8Array(sheets)
 *   buildSampleBankStatementPdfBytes()
 */

/* ------------------------------------------------------------------ */
/* Small helpers                                                       */
/* ------------------------------------------------------------------ */

const DEFAULT_OPTIONS = {
  rowTolerance: 4,
  colGapMultiplier: 1.4,
  mergePages: true,
  stripRepeatedHeaders: true,
  normalizeNumbers: true
};

function median(values) {
  if (!values.length) return 0;
  const s = values.slice().sort((a, b) => a - b);
  const mid = s.length >> 1;
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}

function isFiniteNumber(v) {
  return typeof v === 'number' && Number.isFinite(v);
}

function cleanText(str) {
  return String(str == null ? '' : str).replace(/\s+/g, ' ').trim();
}

const PAGE_MARKER_RE = /^(page\s*\d+(\s*(of|\/)\s*\d+)?|continued(\s+on\s+next\s+page)?|statement\s+period.*page\s*\d+)$/i;

function isPageMarkerRow(cells) {
  const joined = cells.map(cleanText).filter(Boolean).join(' ').trim();
  if (!joined) return true;
  return PAGE_MARKER_RE.test(joined);
}

function rowKey(cells) {
  return cells.map((c) => cleanText(c).toLowerCase().replace(/[^a-z0-9]+/g, '')).filter(Boolean).join('|');
}

function rowSimilarity(a, b) {
  const sa = new Set(a.map((c) => cleanText(c).toLowerCase().replace(/[^a-z0-9]+/g, '')).filter(Boolean));
  const sb = new Set(b.map((c) => cleanText(c).toLowerCase().replace(/[^a-z0-9]+/g, '')).filter(Boolean));
  if (!sa.size || !sb.size) return 0;
  let inter = 0;
  for (const v of sa) if (sb.has(v)) inter++;
  return inter / (sa.size + sb.size - inter);
}

/* ------------------------------------------------------------------ */
/* 1. Accounting number parsing                                        */
/* ------------------------------------------------------------------ */

/**
 * Recognizes: "$1,234.56", "-45.20", "(450.00)" -> -450,
 * "1,200.00 CR" -> 1200, "1,200.00 DR" -> -1200.
 * Returns a finite Number, or null when the cell is not an accounting number.
 */
export function parseAccountingNumber(cell) {
  if (typeof cell === 'number') return Number.isFinite(cell) ? cell : null;
  if (cell == null) return null;
  let s = String(cell).trim();
  if (!s) return null;

  let negative = false;

  // Parenthesised negative: (450.00)
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1).trim();
  }

  // Trailing CR / DR markers
  const suffix = s.match(/^(.*?)[\s\u00A0]*(CR|DR)\.?$/i);
  if (suffix) {
    if (/^dr$/i.test(suffix[2])) negative = !negative;
    s = suffix[1].trim();
  }

  // Currency symbols anywhere (leading or trailing)
  s = s.replace(/[$€£¥₹₽¢]/g, '').replace(/\u00A0/g, ' ').trim();

  // Unicode minus / en-dash / trailing minus
  s = s.replace(/[\u2212\u2013\u2014]/g, '-');
  if (/^-\s*/.test(s)) {
    negative = !negative;
    s = s.replace(/^-\s*/, '');
  } else if (/\s*-$/.test(s)) {
    negative = !negative;
    s = s.replace(/\s*-$/, '');
  }
  if (/^\+\s*/.test(s)) s = s.replace(/^\+\s*/, '');

  s = s.replace(/\s+/g, '');
  if (!s || !/\d/.test(s)) return null;
  if (/[A-Za-z]/.test(s)) return null;

  const grouped = /^\d{1,3}(,\d{3})+(\.\d+)?$/;
  const plain = /^\d+(\.\d+)?$/;
  const leadingDot = /^\.\d+$/;
  if (!grouped.test(s) && !plain.test(s) && !leadingDot.test(s)) return null;

  const value = Number(s.replace(/,/g, ''));
  if (!Number.isFinite(value)) return null;
  const out = negative ? -value : value;
  return out === 0 ? 0 : out;
}

function looksNumericish(cell) {
  const s = cleanText(cell);
  if (!s) return false;
  // Reject dates, times, ids with leading zeros, phone-like values
  if (/\d\s*[\/\-]\s*\d/.test(s) && /\d\s*[\/\-]\s*\d{2,}/.test(s)) return false;
  if (/^\d{1,2}:\d{2}/.test(s)) return false;
  if (/^0\d+$/.test(s)) return false;
  return true;
}

function isCurrencyHeader(header) {
  return /(amount|amnt|debit|credit|balance|total|price|net|gross|fee|charge|payment|withdrawal|deposit|value|sum)/i.test(
    String(header || '')
  );
}

/* ------------------------------------------------------------------ */
/* 2. Row clustering + cell segmentation                               */
/* ------------------------------------------------------------------ */

function buildPageRows(page, tolerance) {
  const items = (page && page.items ? page.items : []).filter(
    (it) =>
      it &&
      typeof it.str === 'string' &&
      cleanText(it.str) !== '' &&
      Number.isFinite(it.x) &&
      Number.isFinite(it.y)
  );
  items.sort((a, b) => b.y - a.y || a.x - b.x);

  const rows = [];
  for (const it of items) {
    let best = null;
    let bestDist = Infinity;
    for (const row of rows) {
      const dist = Math.abs(row.ySum / row.n - it.y);
      if (dist <= tolerance && dist < bestDist) {
        best = row;
        bestDist = dist;
      }
    }
    if (best) {
      best.items.push(it);
      best.ySum += it.y;
      best.n += 1;
    } else {
      rows.push({ items: [it], ySum: it.y, n: 1, y: it.y });
    }
  }
  for (const row of rows) {
    row.y = row.ySum / row.n;
    row.items.sort((a, b) => a.x - b.x);
  }
  rows.sort((a, b) => b.y - a.y);
  return rows;
}

function segmentRow(row, gapThreshold) {
  const cells = [];
  let cur = null;
  for (const token of row.items) {
    const start = token.x;
    const end = token.x + Math.max(Number(token.w) || 0, 0.01);
    if (!cur) {
      cur = { x: start, end, parts: [token] };
      continue;
    }
    if (start - cur.end > gapThreshold) {
      cells.push(cur);
      cur = { x: start, end, parts: [token] };
    } else {
      cur.parts.push(token);
      if (end > cur.end) cur.end = end;
    }
  }
  if (cur) cells.push(cur);
  return cells.map((c) => ({
    x: c.x,
    end: c.end,
    text: c.parts.map((p) => cleanText(p.str)).filter(Boolean).join(' ')
  }));
}

function detectBands(allCells, gapThreshold) {
  if (!allCells.length) return [];

  let minX = Infinity;
  let maxX = -Infinity;
  for (const c of allCells) {
    if (c.x < minX) minX = c.x;
    if (c.end > maxX) maxX = c.end;
  }
  const offset = Math.floor(minX) - 2;
  const size = Math.ceil(maxX) - offset + 3;
  if (!(size > 0) || size > 200000) return anchorBands(allCells, gapThreshold);

  const occ = new Int32Array(size);
  for (const c of allCells) {
    const a = Math.max(0, Math.floor(c.x) - offset);
    const b = Math.min(size - 1, Math.ceil(c.end) - offset);
    for (let i = a; i <= b; i++) occ[i]++;
  }

  const gutterMax = Math.floor(allCells.length * 0.06);

  const segments = [];
  let i = 0;
  while (i < size) {
    const low = occ[i] <= gutterMax;
    let j = i;
    while (j < size && (occ[j] <= gutterMax) === low) j++;
    segments.push({ low, from: i, to: j - 1 });
    i = j;
  }

  const bands = [];
  let cur = null;
  for (const seg of segments) {
    const width = seg.to - seg.from + 1;
    const isGutter = seg.low && width >= gapThreshold;
    if (isGutter) {
      if (cur) {
        bands.push(cur);
        cur = null;
      }
    } else if (!cur) {
      cur = { start: seg.from + offset, end: seg.to + offset };
    } else {
      cur.end = seg.to + offset;
    }
  }
  if (cur) bands.push(cur);

  if (bands.length < 2) return anchorBands(allCells, gapThreshold);
  return bands;
}

function anchorBands(allCells, gapThreshold) {
  const xs = allCells.map((c) => c.x).sort((a, b) => a - b);
  const clusters = [];
  const tol = Math.max(gapThreshold, 4);
  for (const x of xs) {
    const last = clusters[clusters.length - 1];
    if (last && x - last.max <= tol) {
      last.max = x;
      last.n += 1;
      if (x < last.min) last.min = x;
    } else {
      clusters.push({ min: x, max: x, n: 1 });
    }
  }
  const kept = clusters.filter((c) => c.n >= 2);
  const use = (kept.length >= 2 ? kept : clusters).sort((a, b) => a.min - b.min);
  return use.map((c, idx) => ({
    start: c.min,
    end: idx + 1 < use.length ? use[idx + 1].min - 0.01 : Infinity
  }));
}

function assignCellsToBands(cells, bands) {
  if (!bands.length) return [cells.map((c) => c.text).join(' ').trim()];
  const out = new Array(bands.length).fill('');
  for (const cell of cells) {
    let best = -1;
    let bestOverlap = 0;
    for (let i = 0; i < bands.length; i++) {
      const ov = Math.min(cell.end, bands[i].end) - Math.max(cell.x, bands[i].start);
      if (ov > bestOverlap) {
        bestOverlap = ov;
        best = i;
      }
    }
    if (best < 0) {
      let bestDist = Infinity;
      for (let i = 0; i < bands.length; i++) {
        const d = cell.x < bands[i].start ? bands[i].start - cell.x : cell.x - bands[i].end;
        if (d < bestDist) {
          bestDist = d;
          best = i;
        }
      }
    }
    if (best < 0) best = 0;
    out[best] = out[best] ? out[best] + ' ' + cell.text : cell.text;
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* 3. Table reconstruction                                             */
/* ------------------------------------------------------------------ */

export function reconstructTablesFromPages(pages, options) {
  const opts = Object.assign({}, DEFAULT_OPTIONS, options || {});
  const inputPages = Array.isArray(pages) ? pages : [];

  const charWidths = [];
  for (const page of inputPages) {
    for (const it of (page && page.items) || []) {
      const text = cleanText(it && it.str);
      const w = Number(it && it.w);
      if (text && Number.isFinite(w) && w > 0) charWidths.push(w / text.length);
    }
  }
  const medianCharWidth = charWidths.length ? median(charWidths) : 5;
  const gapThreshold = Math.max(medianCharWidth * (opts.colGapMultiplier || 1.4), 2);

  // Per-page row + cell extraction
  const pageData = [];
  for (let p = 0; p < inputPages.length; p++) {
    const page = inputPages[p] || {};
    const rows = buildPageRows(page, opts.rowTolerance);
    const rowCells = rows.map((r) => segmentRow(r, gapThreshold));
    pageData.push({
      pageNum: Number.isFinite(page.pageNum) ? page.pageNum : p + 1,
      rows,
      rowCells,
      cells: rowCells.reduce((acc, rc) => acc.concat(rc), [])
    });
  }

  // Column bands: global when merging pages, per-page otherwise
  const bandsFor = [];
  if (opts.mergePages) {
    const allCells = pageData.reduce((acc, pd) => acc.concat(pd.cells), []);
    const bands = detectBands(allCells, gapThreshold);
    for (let i = 0; i < pageData.length; i++) bandsFor.push(bands);
  } else {
    for (const pd of pageData) bandsFor.push(detectBands(pd.cells, gapThreshold));
  }

  const colCount = Math.max(
    1,
    bandsFor.reduce((m, b) => Math.max(m, b.length), 0)
  );

  const pageRows = pageData.map((pd, i) =>
    pd.rowCells
      .map((cells) => {
        const assigned = assignCellsToBands(cells, bandsFor[i]);
        while (assigned.length < colCount) assigned.push('');
        return assigned.slice(0, colCount);
      })
      .filter((row) => !isPageMarkerRow(row))
  );

  // Locate the header row on the first page that has content
  let headers = null;
  let headerRowIdx = -1;
  for (let i = 0; i < pageRows.length; i++) {
    const rows = pageRows[i];
    if (!rows.length) continue;
    let idx = rows.findIndex((row) => {
      const filled = row.filter((c) => cleanText(c)).length;
      return filled >= Math.max(2, Math.ceil(colCount * 0.6));
    });
    if (idx < 0) idx = 0;
    headers = rows[idx].map((c, ci) => cleanText(c) || `Column ${ci + 1}`);
    headerRowIdx = idx;
    break;
  }
  if (!headers) headers = new Array(colCount).fill('').map((_, i) => `Column ${i + 1}`);

  const headerKey = rowKey(headers);
  const rows = [];
  const pageSummaries = [];

  for (let i = 0; i < pageRows.length; i++) {
    const rowsOnPage = pageRows[i];
    let skippedHeader = false;
    let start = 0;

    if (i === 0) {
      start = headerRowIdx + 1;
    } else if (opts.mergePages && opts.stripRepeatedHeaders && headerKey) {
      for (let k = 0; k < Math.min(3, rowsOnPage.length); k++) {
        const candidate = rowsOnPage[k];
        if (rowKey(candidate) === headerKey || rowSimilarity(candidate, headers) >= 0.8) {
          skippedHeader = true;
          start = k + 1;
          break;
        }
      }
    }

    const kept = rowsOnPage.slice(start);
    for (const row of kept) {
      if (row.every((c) => cleanText(c) === '')) continue;
      rows.push(row);
    }

    pageSummaries.push({
      pageNum: pageData[i].pageNum,
      rowCount: kept.length,
      colCount: bandsFor[i].length || colCount,
      skippedRepeatedHeader: skippedHeader
    });
  }

  // Currency column detection + optional number normalization
  const detectedCurrencyCols = [];
  const finalRows = rows.map((r) => r.slice());

  for (let c = 0; c < colCount; c++) {
    let nonEmpty = 0;
    let numeric = 0;
    for (const row of finalRows) {
      const cell = cleanText(row[c]);
      if (!cell) continue;
      nonEmpty++;
      if (looksNumericish(cell) && parseAccountingNumber(cell) !== null) numeric++;
    }
    const headerHint = isCurrencyHeader(headers[c]);
    const ratio = nonEmpty ? numeric / nonEmpty : 0;
    const isCurrency =
      nonEmpty >= 2 && numeric >= 2 && (headerHint ? ratio >= 0.4 : ratio >= 0.85);
    if (isCurrency) {
      detectedCurrencyCols.push(c);
      if (opts.normalizeNumbers) {
        for (const row of finalRows) {
          const raw = cleanText(row[c]);
          if (!raw) {
            row[c] = '';
            continue;
          }
          const parsed = looksNumericish(raw) ? parseAccountingNumber(raw) : null;
          row[c] = parsed === null ? raw : parsed;
        }
      }
    } else if (opts.normalizeNumbers) {
      for (const row of finalRows) row[c] = cleanText(row[c]);
    }
  }

  return {
    headers,
    rows: finalRows,
    pageSummaries,
    stats: {
      totalPages: inputPages.length,
      totalRows: finalRows.length,
      totalCols: colCount,
      detectedCurrencyCols
    }
  };
}

/* ------------------------------------------------------------------ */
/* 4. QuickBooks / Xero 3-column mapper                                */
/* ------------------------------------------------------------------ */

function parseDateish(value) {
  const s = cleanText(value);
  if (!s) return null;
  const iso = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(s);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  const us = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/.exec(s);
  if (us) {
    let y = Number(us[3]);
    if (y < 100) y += y < 70 ? 2000 : 1900;
    return new Date(y, Number(us[1]) - 1, Number(us[2]));
  }
  const textual = /^(\d{1,2})[\s\-]?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[\s\-,]*(\d{2,4})?$/i.exec(s);
  if (textual) {
    const months = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    const m = months.indexOf(textual[2].toLowerCase().slice(0, 3));
    let y = textual[3] ? Number(textual[3]) : new Date().getFullYear();
    if (y < 100) y += 2000;
    return new Date(y, m, Number(textual[1]));
  }
  return null;
}

function columnStats(headers, rows, idx) {
  let nonEmpty = 0;
  let dates = 0;
  let numbers = 0;
  let length = 0;
  for (const row of rows) {
    const cell = cleanText(row[idx]);
    if (!cell) continue;
    nonEmpty++;
    length += cell.length;
    if (parseDateish(cell)) dates++;
    if (parseAccountingNumber(cell) !== null && looksNumericish(cell)) numbers++;
  }
  return {
    nonEmpty,
    dateRatio: nonEmpty ? dates / nonEmpty : 0,
    numRatio: nonEmpty ? numbers / nonEmpty : 0,
    avgLength: nonEmpty ? length / nonEmpty : 0
  };
}

/**
 * Produces [['Date','Description','Amount'], ...] rows ready for
 * QuickBooks Online / Xero import.
 */
export function toAccountingRows(headers, rows) {
  const head = Array.isArray(headers) ? headers : [];
  const data = Array.isArray(rows) ? rows : [];
  const colCount = Math.max(
    head.length,
    data.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0)
  );
  if (!colCount) return [['Date', 'Description', 'Amount']];

  const stats = [];
  for (let c = 0; c < colCount; c++) stats.push(columnStats(head, data, c));

  const findCol = (re) => head.findIndex((h) => re.test(String(h || '')));

  // Date column
  let dateCol = findCol(/(^|\b)(date|posting|transaction\s*date|value\s*date)(\b|$)/i);
  if (dateCol < 0) {
    let best = -1;
    let bestRatio = 0.5;
    for (let c = 0; c < colCount; c++) {
      if (stats[c].dateRatio > bestRatio) {
        bestRatio = stats[c].dateRatio;
        best = c;
      }
    }
    dateCol = best;
  }

  // Amount columns
  let debitCol = findCol(/(debit|withdrawal|outflow|charge|paid\s*out|money\s*out)/i);
  let creditCol = findCol(/(credit|deposit|inflow|paid\s*in|money\s*in)/i);
  let amountCol = findCol(/(amount|amt|value|net|total)/i);

  const numericCols = [];
  for (let c = 0; c < colCount; c++) {
    if (c === dateCol) continue;
    if (stats[c].numRatio >= 0.6 && stats[c].nonEmpty > 0) numericCols.push(c);
  }

  const balanceCol = findCol(/(balance|running\s*balance|ledger)/i);
  if (balanceCol >= 0) {
    if (amountCol === balanceCol) amountCol = -1;
    if (debitCol === balanceCol) debitCol = -1;
    if (creditCol === balanceCol) creditCol = -1;
  }

  if (debitCol < 0 && creditCol < 0 && amountCol < 0) {
    const candidate = numericCols.find((c) => c !== balanceCol);
    if (candidate !== undefined) amountCol = candidate;
  }
  if (debitCol >= 0 && creditCol < 0 && amountCol < 0 && stats[debitCol].numRatio < 0.3) debitCol = -1;
  if (creditCol >= 0 && debitCol < 0 && amountCol < 0 && stats[creditCol].numRatio < 0.3) creditCol = -1;
  if (amountCol >= 0 && (debitCol >= 0 || creditCol >= 0)) amountCol = -1;

  // Description column
  const used = new Set([dateCol, debitCol, creditCol, amountCol, balanceCol]);
  let descCol = findCol(/(description|payee|memo|details|narration|particulars|reference|merchant|vendor|narrative)/i);
  if (descCol >= 0 && used.has(descCol) && descCol !== dateCol) descCol = -1;
  if (descCol < 0) {
    let best = -1;
    let bestScore = -1;
    for (let c = 0; c < colCount; c++) {
      if (used.has(c)) continue;
      const s = stats[c];
      if (!s.nonEmpty) continue;
      const score = s.avgLength * (1 - Math.min(1, s.numRatio)) * (1 - Math.min(1, s.dateRatio));
      if (score > bestScore) {
        bestScore = score;
        best = c;
      }
    }
    descCol = best;
  }
  if (descCol < 0) descCol = dateCol === 0 ? 1 : 0;

  const out = [['Date', 'Description', 'Amount']];
  for (const row of data) {
    const date = dateCol >= 0 ? cleanText(row[dateCol]) : '';
    const desc = cleanText(row[descCol]);
    let amount = null;
    if (debitCol >= 0 || creditCol >= 0) {
      const d = debitCol >= 0 ? parseAccountingNumber(cleanText(row[debitCol])) : null;
      const c = creditCol >= 0 ? parseAccountingNumber(cleanText(row[creditCol])) : null;
      if (d !== null && d !== 0) amount = -Math.abs(d);
      else if (c !== null && c !== 0) amount = Math.abs(c);
      else if (d !== null || c !== null) amount = 0;
    } else if (amountCol >= 0) {
      amount = parseAccountingNumber(cleanText(row[amountCol]));
    }
    if (!date && !desc && amount === null) continue;
    if (amount === null && !desc) continue;
    out.push([date, desc, amount === null ? '' : amount]);
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* 5. RFC-4180 CSV                                                     */
/* ------------------------------------------------------------------ */

function csvField(value) {
  if (value == null) return '';
  if (typeof value === 'number') return Number.isFinite(value) ? String(value) : '';
  const s = String(value);
  if (s === '') return '';
  if (/[",\r\n]/.test(s) || /^\s|\s$/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

export function buildCsvString(headers, rows) {
  const head = Array.isArray(headers) ? headers : [];
  const data = Array.isArray(rows) ? rows : [];
  const lines = [];
  if (head.length) lines.push(head.map(csvField).join(','));
  for (const row of data) lines.push((Array.isArray(row) ? row : [row]).map(csvField).join(','));
  return '\uFEFF' + lines.join('\r\n') + '\r\n';
}

/* ------------------------------------------------------------------ */
/* 6. Native OOXML .xlsx builder (PKZIP store + CRC-32)                */
/* ------------------------------------------------------------------ */

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

const textEncoder = typeof TextEncoder !== 'undefined' ? new TextEncoder() : null;

function encodeUtf8(str) {
  if (textEncoder) return textEncoder.encode(str);
  const out = [];
  for (let i = 0; i < str.length; i++) {
    let c = str.charCodeAt(i);
    if (c < 0x80) out.push(c);
    else if (c < 0x800) out.push(0xc0 | (c >> 6), 0x80 | (c & 0x3f));
    else if (c >= 0xd800 && c <= 0xdbff && i + 1 < str.length) {
      const c2 = str.charCodeAt(++i);
      const cp = 0x10000 + ((c - 0xd800) << 10) + (c2 - 0xdc00);
      out.push(0xf0 | (cp >> 18), 0x80 | ((cp >> 12) & 0x3f), 0x80 | ((cp >> 6) & 0x3f), 0x80 | (cp & 0x3f));
    } else out.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f));
  }
  return Uint8Array.from(out);
}

function escapeXml(value) {
  return String(value == null ? '' : value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function columnLetter(index) {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function sanitizeSheetName(name, used) {
  let base = String(name == null ? 'Sheet' : name).replace(/[\[\]:*?\/\\]/g, ' ').trim();
  if (!base) base = 'Sheet';
  base = base.slice(0, 31);
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ' (' + n++ + ')';
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function buildStylesXml() {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="2">' +
    '<numFmt numFmtId="164" formatCode="#,##0.00;[Red](#,##0.00)"/>' +
    '<numFmt numFmtId="165" formatCode="0.00"/>' +
    '</numFmts>' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>' +
    '</fonts>' +
    '<fills count="3">' +
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="2">' +
    '<border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border>' +
    '<left style="thin"><color rgb="FFBFBFBF"/></left>' +
    '<right style="thin"><color rgb="FFBFBFBF"/></right>' +
    '<top style="thin"><color rgb="FFBFBFBF"/></top>' +
    '<bottom style="thin"><color rgb="FFBFBFBF"/></bottom>' +
    '<diagonal/>' +
    '</border>' +
    '</borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="4">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">' +
    '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '</cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>'
  );
}

function buildSheetXml(sheet) {
  const headers = Array.isArray(sheet.headers) ? sheet.headers : [];
  const rows = Array.isArray(sheet.rows) ? sheet.rows : [];
  const colCount = Math.max(
    headers.length,
    rows.reduce((m, r) => Math.max(m, Array.isArray(r) ? r.length : 0), 0),
    1
  );

  // Determine which columns should get the currency style
  const currencyCols = new Array(colCount).fill(false);
  for (let c = 0; c < colCount; c++) {
    if (isCurrencyHeader(headers[c])) {
      currencyCols[c] = true;
      continue;
    }
    let nonEmpty = 0;
    let numeric = 0;
    for (const row of rows) {
      const v = row && row[c];
      if (v == null || v === '') continue;
      nonEmpty++;
      if (typeof v === 'number' ? Number.isFinite(v) : parseAccountingNumber(v) !== null) numeric++;
    }
    if (nonEmpty >= 2 && numeric / nonEmpty >= 0.85) currencyCols[c] = true;
  }

  const widths = [];
  for (let c = 0; c < colCount; c++) {
    let max = String(headers[c] == null ? '' : headers[c]).length;
    for (const row of rows) {
      const v = row && row[c];
      const len = v == null ? 0 : String(v).length;
      if (len > max) max = len;
    }
    widths.push(Math.min(Math.max(max + 3, 10), 62));
  }

  const lastCol = columnLetter(colCount - 1);
  const lastRow = rows.length + (headers.length ? 1 : 0);
  const dimRef = 'A1:' + lastCol + Math.max(lastRow, 1);

  let colsXml = '<cols>';
  for (let c = 0; c < colCount; c++) {
    colsXml += `<col min="${c + 1}" max="${c + 1}" width="${widths[c]}" customWidth="1"/>`;
  }
  colsXml += '</cols>';

  let sheetData = '<sheetData>';
  let r = 0;

  if (headers.length) {
    r += 1;
    sheetData += `<row r="${r}" ht="28" customHeight="1">`;
    for (let c = 0; c < colCount; c++) {
      const ref = columnLetter(c) + r;
      const text = escapeXml(headers[c] == null ? '' : headers[c]);
      sheetData += `<c r="${ref}" s="1" t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`;
    }
    sheetData += '</row>';
  }

  for (const row of rows) {
    r += 1;
    const cells = Array.isArray(row) ? row : [row];
    let rowXml = `<row r="${r}">`;
    for (let c = 0; c < colCount; c++) {
      const value = cells[c];
      if (value == null || value === '') continue;
      const ref = columnLetter(c) + r;
      if (typeof value === 'number' && Number.isFinite(value)) {
        rowXml += `<c r="${ref}" s="${currencyCols[c] ? 2 : 3}" t="n"><v>${value}</v></c>`;
      } else {
        rowXml += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
      }
    }
    sheetData += rowXml + '</row>';
  }
  sheetData += '</sheetData>';

  const autoFilter = headers.length
    ? `<autoFilter ref="A1:${lastCol}${Math.max(lastRow, 1)}"/>`
    : '';

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<dimension ref="${dimRef}"/>` +
    '<sheetViews><sheetView workbookViewId="0">' +
    (headers.length
      ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
      : '') +
    '</sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    colsXml +
    sheetData +
    autoFilter +
    '</worksheet>'
  );
}

function zipStore(files) {
  const now = new Date();
  const dosTime =
    ((now.getHours() & 0x1f) << 11) | ((now.getMinutes() & 0x3f) << 5) | ((now.getSeconds() >> 1) & 0x1f);
  const dosDate =
    (((Math.max(now.getFullYear(), 1980) - 1980) & 0x7f) << 9) |
    (((now.getMonth() + 1) & 0x0f) << 5) |
    (now.getDate() & 0x1f);

  const entries = files.map((f) => {
    const nameBytes = encodeUtf8(f.name);
    const data = f.data instanceof Uint8Array ? f.data : encodeUtf8(String(f.data));
    return { nameBytes, data, crc: crc32(data), offset: 0 };
  });

  let localSize = 0;
  let centralSize = 0;
  for (const e of entries) {
    e.offset = localSize;
    localSize += 30 + e.nameBytes.length + e.data.length;
    centralSize += 46 + e.nameBytes.length;
  }

  const total = localSize + centralSize + 22;
  const out = new Uint8Array(total);
  const view = new DataView(out.buffer);
  let p = 0;

  for (const e of entries) {
    view.setUint32(p, 0x04034b50, true);
    view.setUint16(p + 4, 20, true);
    view.setUint16(p + 6, 0x0800, true); // UTF-8 names
    view.setUint16(p + 8, 0, true); // store
    view.setUint16(p + 10, dosTime, true);
    view.setUint16(p + 12, dosDate, true);
    view.setUint32(p + 14, e.crc, true);
    view.setUint32(p + 18, e.data.length, true);
    view.setUint32(p + 22, e.data.length, true);
    view.setUint16(p + 26, e.nameBytes.length, true);
    view.setUint16(p + 28, 0, true);
    p += 30;
    out.set(e.nameBytes, p);
    p += e.nameBytes.length;
    out.set(e.data, p);
    p += e.data.length;
  }

  const centralStart = p;
  for (const e of entries) {
    view.setUint32(p, 0x02014b50, true);
    view.setUint16(p + 4, 20, true);
    view.setUint16(p + 6, 20, true);
    view.setUint16(p + 8, 0x0800, true);
    view.setUint16(p + 10, 0, true);
    view.setUint16(p + 12, dosTime, true);
    view.setUint16(p + 14, dosDate, true);
    view.setUint32(p + 16, e.crc, true);
    view.setUint32(p + 20, e.data.length, true);
    view.setUint32(p + 24, e.data.length, true);
    view.setUint16(p + 28, e.nameBytes.length, true);
    view.setUint16(p + 30, 0, true);
    view.setUint16(p + 32, 0, true);
    view.setUint16(p + 34, 0, true);
    view.setUint16(p + 36, 0, true);
    view.setUint32(p + 38, 0, true);
    view.setUint32(p + 42, e.offset, true);
    p += 46;
    out.set(e.nameBytes, p);
    p += e.nameBytes.length;
  }

  view.setUint32(p, 0x06054b50, true);
  view.setUint16(p + 4, 0, true);
  view.setUint16(p + 6, 0, true);
  view.setUint16(p + 8, entries.length, true);
  view.setUint16(p + 10, entries.length, true);
  view.setUint32(p + 12, centralSize, true);
  view.setUint32(p + 16, centralStart, true);
  view.setUint16(p + 20, 0, true);

  return out;
}

/**
 * Builds a real OOXML .xlsx file.
 * @param {Array<{name:string, headers:string[], rows:Array<Array<string|number>>}>} sheets
 * @returns {Uint8Array}
 */
export function buildXlsxUint8Array(sheets) {
  const input = Array.isArray(sheets) && sheets.length ? sheets : [{ name: 'Sheet1', headers: [], rows: [] }];
  const used = new Set();
  const normalized = input.map((s, i) => ({
    name: sanitizeSheetName((s && s.name) || `Sheet${i + 1}`, used),
    headers: (s && s.headers) || [],
    rows: (s && s.rows) || []
  }));

  const files = [];
  const sheetOverrides = normalized
    .map(
      (_, i) =>
        `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('');

  files.push({
    name: '[Content_Types].xml',
    data: encodeUtf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        sheetOverrides +
        '</Types>'
    )
  });

  files.push({
    name: '_rels/.rels',
    data: encodeUtf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'
    )
  });

  const sheetEntries = normalized
    .map((s, i) => `<sheet name="${escapeXml(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
    .join('');

  files.push({
    name: 'xl/workbook.xml',
    data: encodeUtf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<workbookPr/>' +
        `<sheets>${sheetEntries}</sheets>` +
        '</workbook>'
    )
  });

  const relEntries = normalized
    .map(
      (_, i) =>
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`
    )
    .join('');
  const styleRelId = normalized.length + 1;

  files.push({
    name: 'xl/_rels/workbook.xml.rels',
    data: encodeUtf8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        relEntries +
        `<Relationship Id="rId${styleRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
        '</Relationships>'
    )
  });

  files.push({ name: 'xl/styles.xml', data: encodeUtf8(buildStylesXml()) });

  normalized.forEach((sheet, i) => {
    files.push({
      name: `xl/worksheets/sheet${i + 1}.xml`,
      data: encodeUtf8(buildSheetXml(sheet))
    });
  });

  return zipStore(files);
}

/* ------------------------------------------------------------------ */
/* 7. Sample 2-page bank statement PDF generator                       */
/* ------------------------------------------------------------------ */

function pdfEscapeText(str) {
  return String(str).replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
}

function money(value) {
  return value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

const SAMPLE_TRANSACTIONS = [
  ['03/03/2025', 'ACME OFFICE SUPPLY CO', 'Office Supplies', 'D', 248.75],
  ['03/04/2025', 'CLIENT PAYMENT - INV 2041', 'Sales Revenue', 'C', 4250.0],
  ['03/05/2025', 'CITY POWER & LIGHT', 'Utilities', 'D', 412.38],
  ['03/06/2025', 'CLOUDHOST INC', 'Software', 'D', 189.0],
  ['03/07/2025', 'STRIPE TRANSFER', 'Sales Revenue', 'C', 1875.42],
  ['03/10/2025', 'NORTHWIND LOGISTICS', 'Freight', 'D', 640.5],
  ['03/11/2025', 'GLOBAL TRAVEL AIRLINES', 'Travel', 'D', 823.16],
  ['03/12/2025', 'PAYROLL ADP', 'Payroll', 'D', 6420.0],
  ['03/13/2025', 'CLIENT PAYMENT - INV 2044', 'Sales Revenue', 'C', 7390.0],
  ['03/14/2025', 'BLUE RIDGE INSURANCE', 'Insurance', 'D', 356.2],
  ['03/17/2025', 'SQUARE DEPOSIT', 'Sales Revenue', 'C', 1264.88],
  ['03/18/2025', 'GREENFIELD PRINTING', 'Marketing', 'D', 512.0],
  ['03/19/2025', 'AMAZON MARKETPLACE', 'Office Supplies', 'D', 147.63],
  ['03/20/2025', 'CLIENT PAYMENT - INV 2047', 'Sales Revenue', 'C', 2980.0],
  ['03/21/2025', 'VERIZON WIRELESS', 'Utilities', 'D', 289.45],
  ['03/24/2025', 'HARBOR LEGAL LLP', 'Professional Fees', 'D', 1250.0],
  ['03/25/2025', 'STRIPE TRANSFER', 'Sales Revenue', 'C', 3412.19],
  ['03/26/2025', 'MIDTOWN RENT LLC', 'Rent', 'D', 3200.0],
  ['03/27/2025', 'CLIENT PAYMENT - INV 2051', 'Sales Revenue', 'C', 5120.0],
  ['03/28/2025', 'ATLAS FUEL & FLEET', 'Vehicle', 'D', 214.87],
  ['03/31/2025', 'BANK SERVICE CHARGE', 'Bank Fees', 'D', 35.0],
  ['04/01/2025', 'SQUARE DEPOSIT', 'Sales Revenue', 'C', 1688.34],
  ['04/02/2025', 'CLOUDHOST INC', 'Software', 'D', 189.0],
  ['04/03/2025', 'CLIENT PAYMENT - INV 2053', 'Sales Revenue', 'C', 6240.0],
  ['04/04/2025', 'PACIFIC OFFICE LEASE', 'Equipment', 'D', 478.9],
  ['04/07/2025', 'PAYROLL ADP', 'Payroll', 'D', 6420.0],
  ['04/08/2025', 'STRIPE TRANSFER', 'Sales Revenue', 'C', 2215.6],
  ['04/09/2025', 'MERIDIAN MARKETING', 'Marketing', 'D', 895.25]
];

const COLUMN_X = { date: 50, desc: 118, category: 318, debit: 418, credit: 470, balance: 524 };

/**
 * Generates a real, valid 2-page PDF bank statement (28 transactions)
 * with positioned Helvetica text so pdf.js can extract it.
 * @returns {Uint8Array}
 */
export function buildSampleBankStatementPdfBytes() {
  let balance = 12480.55;
  const entries = SAMPLE_TRANSACTIONS.map(([date, desc, category, type, amount]) => {
    if (type === 'D') balance = Math.round((balance - amount) * 100) / 100;
    else balance = Math.round((balance + amount) * 100) / 100;
    return { date, desc, category, type, amount, balance };
  });

  const perPage = 14;
  const pageCount = Math.ceil(entries.length / perPage);
  const headerRow = [
    [COLUMN_X.date, 'Date'],
    [COLUMN_X.desc, 'Description'],
    [COLUMN_X.category, 'Category'],
    [COLUMN_X.debit, 'Debit'],
    [COLUMN_X.credit, 'Credit'],
    [COLUMN_X.balance, 'Balance']
  ];

  const streams = [];
  for (let p = 0; p < pageCount; p++) {
    const ops = [];
    const text = (x, y, size, str) => {
      ops.push(`BT /F1 ${size} Tf 1 0 0 1 ${x} ${y} Tm (${pdfEscapeText(str)}) Tj ET`);
    };

    text(50, 748, 16, 'FIRST MERIDIAN BANK');
    text(50, 730, 12, 'Business Checking Statement');
    text(50, 712, 9, 'Account Number: ****-4417    Statement Period: 03/03/2025 - 04/09/2025');
    text(380, 748, 9, 'LocaFact Demo Company LLC');
    text(380, 736, 9, '742 Evergreen Terrace');

    headerRow.forEach(([x, label]) => text(x, 684, 9, label));
    ops.push('0.5 w 50 676 m 572 676 l S');

    const slice = entries.slice(p * perPage, (p + 1) * perPage);
    let y = 660;
    slice.forEach((e) => {
      text(COLUMN_X.date, y, 9, e.date);
      text(COLUMN_X.desc, y, 9, e.desc);
      text(COLUMN_X.category, y, 9, e.category);
      if (e.type === 'D') text(COLUMN_X.debit, y, 9, money(e.amount));
      else text(COLUMN_X.credit, y, 9, money(e.amount));
      text(COLUMN_X.balance, y, 9, money(e.balance));
      y -= 22;
    });

    ops.push('0.5 w 50 ' + (y + 8) + ' m 572 ' + (y + 8) + ' l S');
    text(50, y - 8, 9, `Ending Balance: ${money(balance)}`);
    text(50, 42, 8, `Page ${p + 1} of ${pageCount}`);
    text(420, 42, 8, 'Generated by LocaFact sample data');

    streams.push(ops.join('\n'));
  }

  const objects = [];
  const add = (body) => {
    objects.push(body);
    return objects.length;
  };

  const catalogId = add('<< /Type /Catalog /Pages 2 0 R >>');
  const pagesId = add(''); // placeholder, filled below
  const fontId = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');

  const pageIds = [];
  const contentIds = [];
  for (let p = 0; p < pageCount; p++) {
    const content = streams[p];
    const contentId = add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
    contentIds.push(contentId);
    const pageId = add(
      `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 612 792] ` +
        `/Resources << /Font << /F1 ${fontId} 0 R >> >> /Contents ${contentId} 0 R >>`
    );
    pageIds.push(pageId);
  }
  objects[pagesId - 1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageCount} >>`;

  let pdf = '%PDF-1.4\n';
  const offsets = [0];
  objects.forEach((body, i) => {
    offsets.push(pdf.length);
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`;
  });

  const xrefOffset = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += '0000000000 65535 f \n';
  for (let i = 1; i <= objects.length; i++) {
    pdf += String(offsets[i]).padStart(10, '0') + ' 00000 n \n';
  }
  pdf += `trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;

  return encodeUtf8(pdf);
}
