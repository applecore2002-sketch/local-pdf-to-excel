# local-pdf-to-excel

**Zero-dependency 2D coordinate PDF table reconstruction + native OOXML `.xlsx` writer for JavaScript.**
Works in the browser and in Node.js 18+. No SheetJS, no JSZip, no npm runtime dependencies — just one ES module: `engine.js`.

> ### Free live zero-upload web app: **<https://uselocafact.com/pdf-to-excel>**
> Drop a bank statement, credit card statement, or invoice PDF and get a clean `.xlsx` / `.csv` right in your browser.
> Every byte stays local — **0 bytes uploaded** (verify in DevTools → Network).

Companion pages on the same engine:

| Use case | Link |
| --- | --- |
| Bank statements → Excel | <https://uselocafact.com/bank-statement-to-excel> |
| Invoices → Excel | <https://uselocafact.com/invoice-pdf-to-excel> |
| QuickBooks / Xero CSV | <https://uselocafact.com/pdf-to-csv> |

---

## Why this exists

Most "PDF to Excel" tools force you to upload private financial statements to a remote server, or ship a heavy dependency tree. This module solves the core table-reconstruction problem in one zero-dependency ES module, plus a hand-rolled OOXML `.xlsx` writer built on PKZIP 2.0 + IEEE CRC-32.

- **Zero upload** — runs 100% locally in your browser or Node.js process.
- **Zero npm dependencies** — `dependencies: {}`.
- **Accounting-aware numbers & strict reconciliation** — US `$1,234.56`, `(450.00)`, `1,200.00 DR`, `1,200.00 CR` normalize cleanly into real signed numbers, while ambiguous locale amounts (`1.234`, `50,00`) and unverified split debit/credit rows are isolated to `needsReview` instead of silently guessed.
- **Native `.xlsx`** — valid OOXML Excel 2007+ workbook (multi-sheet supported) plus RFC-4180 UTF-8 BOM CSV.

---

## Quick start (Node.js 18+ or Browser)

```bash
git clone https://github.com/applecore2002-sketch/local-pdf-to-excel.git
cd local-pdf-to-excel
```

```js
import { writeFile } from 'node:fs/promises';
import {
  reconstructTablesFromPages,
  toAccountingRows,
  buildXlsxUint8Array,
  buildCsvString,
} from './engine.js';

// `pages` built from pdf.js page.getTextContent():
// [{ pageNum: 1, width: 612, height: 792, items: [{ str, x, y, w, h }] }]
const { headers, rows } = reconstructTablesFromPages(pages, {
  rowTolerance: 4,            // px tolerance for grouping items on one row
  colGapMultiplier: 1.4,      // x-gap multiplier for splitting columns
  mergePages: true,           // combine multi-page statements
  stripRepeatedHeaders: true, // drop repeated page headers
  normalizeNumbers: true,     // normalize accounting currency formats
});

// Map to QuickBooks Online / Xero 3-column shape: ['Date', 'Description', 'Amount']
const qb = toAccountingRows(headers, rows);

// Native multi-sheet .xlsx binary (zero SheetJS/JSZip)
const xlsx = buildXlsxUint8Array([
  { name: 'Statement', headers, rows },
  { name: 'QuickBooks', headers: qb[0], rows: qb.slice(1) },
]);

await writeFile('statement.xlsx', xlsx);
await writeFile('statement-quickbooks.csv', buildCsvString(qb[0], qb.slice(1)));
```

---

## Exported API (`engine.js`)

| Function | Purpose |
| --- | --- |
| `reconstructTablesFromPages(pages, opts)` | 2D coordinate row/column clustering + multi-page header stripping |
| `parseAccountingNumber(str)` | Parses `$1,234.56`, `(450.00)`, `1,200.00 DR/CR` into signed numbers (`null` if non-numeric) |
| `analyzeStatementTransactions(headers, rows)` | Classifies verified transactions vs `needsReview` rows, computes inflows/outflows/net, flags suspected duplicates without auto-deleting, and reconciles balances only when opening & closing exist |
| `toAccountingRows(headers, rows)` | Maps verified transactions to 3-column QuickBooks / Xero `['Date', 'Description', 'Amount']` with zero leaked header rows |
| `buildCsvString(headers, rows)` | RFC-4180 CSV with UTF-8 BOM |
| `buildXlsxUint8Array(sheets)` | Native OOXML `.xlsx` via pure-JS PKZIP 2.0 + IEEE CRC-32 |
| `buildSampleBankStatementPdfBytes()` | Generates a valid 2-page `%PDF-1.4` test bank statement |

---

## Honest limitations

- **Text-layer PDFs only.** Works on digitally exported bank statements (Chase, BofA, Amex, Wells Fargo, Citi, Capital One, US Bank, Stripe, PayPal, QuickBooks, vendor invoices). **Scanned image-only PDFs require OCR first.**
- **US number format (`1,234.56`) for auto-reconciliation (`PDF-GUARD v1.1`).** Ambiguous dot-thousands (`1.234`) and European decimal-comma (`50,00`) amounts are preserved as raw strings (`inlineStr` in `.xlsx`) and routed to `needsReview` so QuickBooks/Xero imports are never corrupted by silent locale guessing.
- **Bring your own PDF text extractor** (e.g., `pdf.js`) — `engine.js` consumes extracted text coordinates and writes `.xlsx`/`.csv`.

---

## Hosted Web Studio

Prefer a ready-to-use UI with visual row/column tuning sliders and 1-click sample statement preview?

**<https://uselocafact.com/pdf-to-excel>**

- **Free**: Full local balance check & table preview on-screen + first 15 verified rows `.xlsx`/`.csv` download (zero signup)
- **Unlimited Export Pass**: **$19 one-time (current version)** (no recurring subscription)
- **Bookkeeper Pro**: **$29 / month (subscription)**

---

## License

MIT — see [LICENSE](./LICENSE).
