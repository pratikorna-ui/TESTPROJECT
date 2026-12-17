# Project Space — PDF Remark

Static browser application for GitHub Pages. Ten independent PDF inputs and ten remark fields are visible immediately. Fill any subset of slots, enter a separate remark and output filename for each, choose a page, click a blank location, then Run to download a ZIP. The browser processes documents locally; no upload server is used.

## Development

Use the existing checkout; no separate worktree is needed. No dependency installation or build is required.

```sh
python -m http.server 8000
```

Serve the repository root over HTTP (ES modules do not work reliably when opening index.html directly). Requires a current browser supporting ES modules and PDF.js 5.4.

## Behavior and limits

- 10 PDFs, 20 MB each, 80 MB total. One selected page per file receives a remark; other pages remain.
- A click explicitly confirms placement. Users must check the preview for overlap; the app does not detect blank space.
- Default remarks are real PDF text in standard Helvetica, searchable/selectable for English and numbers. Existing document pages/content remain. The optional legacy image mode uses transparent PNG overlays and supports Thai via browser fonts; image remarks are not searchable. Unsupported characters in text mode produce an explicit error instead of silently rasterizing.
- Remarks wrap within remaining page width. Text mode wraps at word boundaries; a single oversized token/amount blocks export so it is not split into unsearchable fragments. Out-of-page remarks block export.
- Duplicate output filenames receive numeric suffixes. The original files are never overwritten.
- Password-protected PDFs and PDFs with digital-signature fields are unsupported. Any batch failure prevents ZIP download.
- PDF rendering loads on demand, and dependency failures show an actionable message without hiding the form.
- Edit a remark or placement after export to invalidate the previous download.

## Dependencies

Vendored files and license notices in `vendor/`: PDF.js 5.4.624 legacy browser build (Apache-2.0), pdf-lib 1.17.1 (MIT), JSZip 3.10.1 (MIT / GPL-3.0 dual license; used under MIT). Files downloaded from the versioned jsDelivr npm distribution over verified HTTPS.

## Validation

Browser integration checks performed with Chromium: 10-file export, valid ZIP containing readable PDFs, Thai/English remarks, 0/90/180/270-degree pages, original page count and text preservation, placement validation, duplicate filenames, batch limit, and download invalidation.


## Project 02 — CSV to Excel

Open `csv-excel.html` from the navigation. Select up to 50 CSV files (10 MB each / 80 MB total), inspect each preview and download one ZIP containing one XLSX per CSV. No server uploads or build step.

Encoding defaults to strict UTF-8, UTF-16 BOM detection, then a tentative Thai Windows-874 fallback. Users can override encoding and delimiters per file. Optional explicit repair reverses Windows-1252 or Windows-874 mojibake into UTF-8; users must inspect the preview. Already lost characters cannot be reconstructed.

Column types are inferred conservatively from header names and all data rows, with per-file/per-column Auto/Text/Number selectors. ID/account/date-like headers, leading zeros, long integers and mixed values default to text; wholly numeric amount/quantity columns or clear decimals default to numbers. Ambiguous integer-only columns default to text. Users can override each column and preview the resulting display before export. Headers remain text. Explicit numeric overrides can remove leading zeros; invalid or unsafe numeric values remain text and are counted in the completion message. There is no longer a fixed G–I conversion. Numeric formats preserve original decimal places. CSV has no original Excel formatting to restore. Blank records and quoted embedded newlines are retained; the final CSV record terminator is not treated as an extra blank record. Workbook columns get readable widths.

Limits: 500,000 cells per file, 1,000,000 cells per conversion batch, plus Excel's row/column and 32,767-character-per-cell limits. Invalid decoding, malformed CSV, empty files or exceeded limits block export with an error. Duplicate filenames receive suffixes. Library licenses: Papa Parse 5.4.1 (MIT), SheetJS-compatible @e965/xlsx 0.20.3 (Apache-2.0), JSZip (MIT).

Chromium integration validation covered multi-file ZIP and XLSX round-trip, Windows-874 Thai, UTF-8 BOM, UTF-16 tab-delimited data, explicit mojibake repair, semicolon/comma/tab delimiters, leading zeros and long IDs, formula-like strings, quoted commas/newlines, blank rows, empty-file/encoding errors and invalidation of old downloads.


## Project 03 — Transaction ACQ splitter

Open `acq-split.html` from any project's navigation. Select one daily MASTER (`.xlsx`, `.xls`, or `.csv`), choose the sheet and last header row (default 1; 0 means no headers), configure groups and check results before downloading a ZIP.

- Rules use physical Excel column positions: AC is column 29, irrespective of header labels. Preview displays column letters.
- Defaults: WeChat = AC in WC/WQ; Diners = AC in DI/DN; Mastercard = AC MA AND P contains either `2C2P ACQ -` or `2C2P MC`; EQ PP = AC EQ AND E blank; Alipay NEW THB = P equals `Alipay - THB (NEW)`; EQ Mastercard = AC EQ AND E starts with 5; UPOP = AC UP/CP AND P contains any of `2C2P ACQ -`, `2C2P UPI`, `UPOP`. Each matched Mastercard row is exported once even when both descriptions match. Each group supports up to 20 conditions joined with AND or OR, with in/not-in/contains/not-contains/starts-with/blank/not-blank operators. Values within one condition are alternatives. Matching trims whitespace and ignores case by default; this is configurable. Match values use displayed cell text.
- Every matched row is exported with all columns and in original order, preceded by the configured header rows. Entirely empty rows are ignored. A row matching multiple groups appears in every matching group; counts report overlaps separately.
- ZIP includes workbooks only for ACQs with matched transactions plus Summary. Unmatched data and zero-match workbooks are not exported; only unmatched counts remain. Sanitized duplicate filenames receive suffixes. Summary accounts for unique matched + unmatched = input transactions.
- Excel cell types, values and number formats are retained where supported by SheetJS. Formulas are exported as cached results; formulas without cached values block export. CSV values remain strings to preserve leading zeros. Charts, conditional formatting, macros and complete source-document styling are not preserved. Header merges and available column widths are copied; row visibility metadata is not retained.
- No settlement-date filter is implied: use the daily MASTER, or explicitly add a rule for the appropriate date column. Preview shows actual values for setting date rules.
- On load, missing named presets are appended to saved rules; existing user rules are preserved. Rules and normalization settings can be explicitly saved to localStorage in the current browser; transaction data is never saved there. Reset restores defaults.
- All matched transactions are exported. Input size and ACQ group count have no application cap. Large-file performance depends on browser memory, and each output worksheet follows the Excel row and column limits. CSV supports UTF-8, UTF-16 BOM and Windows-874 fallback, with an encoding override.

Chromium end-to-end validation used synthetic 31-column MASTER data to verify physical AC matching, WC/WQ and DI/DN defaults, multiple-column AND/OR, overlaps/unmatched accounting, valid ZIP/XLSX full-row export, Thai and leading zeros, decimal values and number formatting, rule persistence, missing-column validation and CSV input. No production MASTER was supplied; confirm header rows and rules against the real-file preview before operational use.

Additional Project 03 validation: all seven ACQ presets, Mastercard union without duplicate rows, EQ blank and numeric/string prefix 5, exact Alipay matching, UPOP alternatives, source-column retention and number formats, saved-rule migration and starts-with persistence. The initial >20 MB branch check used simulated file-size metadata. A subsequent real 34 MB / 400,000-row test is documented below.


### Large MASTER processing

Project 03 now uses a dedicated worker (`acq-worker.js`). The main page receives only bounded preview/count results; cancellation terminates the worker and releases its data. Use **Read file again** after cancellation. Failed or changed input/rules invalidates export.

For `.xlsx`, `acq-xlsx-reader.js` uses fflate 0.8.2 and sax 1.4.1 to inflate and parse worksheet XML in chunks. This avoids allocating a complete worksheet XML string or a cell object for every source value. Compact row arrays store primitive values, with sparse typed style indices; shared strings, inline strings, booleans, errors, cached formulas and numeric formats are handled. Date-1904 workbooks retain that epoch. Preview stops after the configured headers plus 20 data rows, with at most 60 visible columns. Every source column is still exported. Old `.xls` files use SheetJS dense parsing in the worker.

CSV uses streaming TextDecoder and Papa's incremental parser, preserving multibyte Thai characters and quoted multiline fields across chunk boundaries. UTF-8 auto-detection validates the entire file before falling back to Windows-874; no guessing from just an ASCII header. All CSV cell values remain strings.

Checking reads the complete chosen sheet and reports progress while matching compiled rules. The UI stays responsive during XML parsing and XLSX writing. Compressed-byte progress is stage-specific, not a percentage of overall completion. Some legacy-format stages have indeterminate progress.

Output defaults to one XLSX per matched ACQ and splits automatically at the Excel row limit, including headers. Optional part sizes of 10,000, 25,000 and 50,000 reduce memory pressure. Headers repeat in every part. Large ACQs get `_part001`, `_part002`, etc.; Summary lists every filename and row count. XLSX files are created/compressed one part at a time, and the outer ZIP stores the already-compressed files. Source data and compressed outputs still use browser memory; this is not an unlimited-size or low-memory guarantee. Charts, images, complete styling and row visibility metadata are not copied.

Validation: a real generated XLSX containing **400,000 data rows × 31 columns**, approximately 34 MB, was loaded in Chromium. Preview and cancel/reload worked; the page heartbeat remained responsive. All 400,000 rows were classified in about 43 seconds; ZIP generation took about 22 seconds on this machine. An independent Python XML/ZIP check verified all 400,000 IDs exactly once, correct ACQ membership, all 31 columns, Thai content and exact numeric decimal values across 22 output workbooks (including Summary and a zero-match ACQ). These timings are observations, not guarantees for other devices/files. Small browser checks also covered all seven presets, migration of saved rules and shared-string/cached-formula input.

Additional licenses in `vendor/`: fflate 0.8.2 (MIT), sax 1.4.1 (ISC). No build step or backend service is required.

CSV stream-boundary validation used 7-byte input chunks to force splits inside Thai UTF-8 characters, quoted cells and CRLF separators. All 120 rows, quoted commas and embedded newlines round-tripped correctly.

XML namespace regression: SAX open-tag objects belong to the parser's internal stack and must not be renamed. Reader callbacks now derive local names without mutating those objects, and workbook relationship IDs accept namespace aliases. A valid prefixed XLSX previously reproduced a closing-tag error; metadata, preview, full read and browser ZIP export now pass with Thai, leading-zero IDs and decimal formats intact. Parsing stays strict, with failing ZIP-entry paths included in errors. Run the self-contained regression suite with `node tests/acq-xml.cjs` (Node 20+).

Project 02 numeric-column regression: `node tests/csv-numbers.cjs` checks amounts, decimal formats, negatives, headers, ID preservation and unsafe-value fallback. A browser CSV→ZIP→XLSX check also verified G–I cell types and retained text.


Project 01 searchable remarks: default export uses `drawText` with Helvetica, preserving original PDF content and page rotations. Preview uses the same PDF font widths for wrapping and positioning. A global mode selector retains the prior image workflow for Thai or fallback use. Browser validation exported 10 PDFs over all four page rotations and verified English/amount extraction, original text/page counts, no new image objects in text mode, explicit unsupported-character errors, and legacy image export. Git baseline before this change: `befc870`; revert the searchable-remark commit to roll back only this feature while preserving later work.

## Project 04 — Merge Excel files into one table

Open `merge-excel.html`. Select or drag/drop up to 50 `.xlsx`/`.xls`/`.csv` files (100 MB each, 500 MB combined), choose one sheet per file and a merge mode, then inspect counts. The default **append all rows** mode places every source sheet beneath the previous one by physical column position (A→A, B→B). It includes each file’s headings and internal blank rows, trims unused trailing rows/columns, and creates no synthetic header. A header-aware mode remains available; in that mode, choose the header row per file and inspect schemas/counts. Columns align by trimmed, NFC-normalized, case-insensitive header name. First occurrence determines output labels/order. In header-aware mode, duplicate named headers reject analysis; empty headers with data receive positional labels and entirely empty columns are skipped.

Select output columns and optionally add `Source File (ต้นทาง)`. Missing columns are reported and exported as blank cells. Source rows retain input-file order, excluding fully empty rows; no deduplication is performed. Changing source sheet/header invalidates analysis and prior downloads. The source-name column receives a unique name on collision.

A worker reads sources sequentially using the existing compact XLSX reader (legacy XLS uses SheetJS). Preview is capped at 20 rows. Export rereads one source at a time and incrementally writes one XLSX worksheet using fflate: it does not accumulate a worksheet cell object for every output row. XLSX styles preserve available numeric formats; values and cell types remain, formulas use cached results, unsafe formula references are not copied. Date-1904 inputs normalize to the output's 1900 epoch. Charts, images, complete styling and original layout are not merged. Header-aware output holds a single header and at most 1,048,575 data rows; append-all-rows output allows up to 1,048,576 total rows; exceeding that blocks export without dropping rows. The final compressed output and current source still use browser memory.

Cancellation terminates the worker. Canceling while inspecting a file can leave that file marked incomplete; remove that entry and reselect it. After canceling analysis/export, inspect again before downloading.

Validation: `node tests/merge-workbook.cjs` covers incremental XLSX writing across buffer flushes, 5,000 rows, precise numeric values/formats, text IDs, Thai/XML escapes, reordered columns, Source File, duplicate-header rejection and date-1904 normalization. Browser checks covered per-file sheet/header choice, missing-column notices, output column selection, source on/off and stale-download invalidation. The output also opened independently with openpyxl, preserving ID, amount and decimal format.


Project 04 CSV and drag/drop update: the drop region accepts incremental batches from different folders without replacing existing files. Files dropped during processing are queued; cancellation clears queued batches. The ordinary file picker remains available. CSV has per-file encoding (UTF-8, Windows-874, UTF-16) and delimiter controls, streaming decoding/parsing and strict malformed-quote validation. CSV cell values remain text, preserving leading zeros and decimal spelling; Excel source types remain unchanged. Mixed CSV/Excel files align through the same header schema and Source File option. Browser validation checked repeated and queued drops, mixed formats, comma/semicolon detection, selected output and preservation of existing files on invalid drops. `node tests/merge-workbook.cjs` additionally validates Thai Windows-874, UTF-16 CSV and malformed CSV rejection.


### MCP Project / JCB and matched-only export

Project 03 includes two additional presets. MCP Project is the union of five branches: B contains `MCP`; B contains `(MCC` AND P contains `BBL`; B equals `Bangkok Airways - 1A [USD]` AND P contains `BBL` AND G is not `USD`; P contains `onyx` AND G is not `THB`; P contains `vfs` AND G is not `THB`. Default trimming/case normalization applies. JCB requires AC = `JC` and P containing either `2C2P ACQ -` or `2C2P JCB`.

The rule editor supports OR alternative branches inside one ACQ, with independent AND/OR conditions inside each branch. A transaction matching multiple branches is added only once to that ACQ. Saved old rules load as before, with missing named presets appended; new alternatives persist through save/reload. Column/condition validation includes every branch. Summary records the complete parenthesized OR expression.

Unmatched transactions are now counted, not retained as row lists, previewed or exported. ZIP contains only nonempty ACQ outputs and Summary; a zero-match run produces Summary only. Historical 400k benchmark counts above describe the earlier export layout, which still included Unmatched/zero-match files.

Run `node tests/acq-mcp.cjs` for branch positives/exclusions, MCP union deduplication, JCB restrictions, count accounting and archive-membership checks. Browser validation also checked the nine-preset editor, OR-branch persistence, worker processing and actual matched-only ZIP download.

Project 02 type inference checks: `node tests/csv-column-types.cjs`. Browser export checks verified auto inference, per-column overrides, protected IDs/dates/formula-like strings, decimal formatting and download invalidation after type changes.

## Project 06 — Reconcile result dashboard

Open `reconcile.html` and upload a Result Reconcile `.xlsx` (up to 100 MB). Choose the last header row, common to all four sheets. A worker reads and summarizes exactly **Matched Transactions**, **Missing in Acquirer**, **Unexpected Acquirer**, and **Variance Summary**; the other sheets are not summarized. Results stay in the browser; no upload server, output file or source modification is involved.

- Matched: extract a valid YYYYMMDD date from column A SourceFileName (prefer the date immediately before `.xls`/`.xlsx`; the sample `...20261007.xlsx_000...` is supported). Group strictly **bank-file date → O settlement date → H bank profile**. SUM Q, R, S, AC and AA independently. Header labels are shown with physical column letters. Invalid dates exclude the row from grouped sums with a counted warning.
- Missing: restrict to D = Settled (trimmed/case-insensitive) and O belonging to bank-file dates seen in Matched A. Compare G's underlying string representation, trimmed and case-sensitive, against G from all Matched rows. Found references are counted as found, not displayed in the pending table. Unfound references and empty G are displayed as requiring review; absence is not proof of nonpayment. Empty G is explicitly flagged. Invalid O dates are reported, not guessed.
- Unexpected: show all nonempty rows and all original columns, paginated 50 at a time. Pagination rereads/cache-switches the source worksheet in the worker rather than putting all raw rows in the page.
- Variance: extract bank-file date from B, sum AO into date/Bank Line A groups, then show one exact total per date with the bank lines listed and an expandable Bank Line breakdown.
- Excel serial dates (including 1904 epoch), ISO dates and explicit DD/MM/YYYY text are supported. Ambiguous filename dates and invalid calendar dates are reported. Text date parsing assumes day/month/year as documented in the UI.
- Decimal totals use BigInt scaled arithmetic; no binary floating-point accumulation artifacts. Blank amount cells count as zero. Non-numeric amounts are counted/excluded individually; affected totals show warnings. A capped list of 100 issue locations appears with an uncapped issue count. Do not treat warned sums as complete without checking the input.

Run `node tests/reconcile-core.cjs` and `node tests/reconcile-workbook.cjs`. Browser integration validation covered the actual four-sheet worker pipeline, hierarchical grouping, the five independent totals, scoped Missing lookup/empty IDs, Unexpected pagination, daily/Bank Line variance totals, ignored extra sheets and invalid-data warnings. A production reconcile file was not supplied; confirm real header rows and results before operational use.

Project 06 compact dashboard update: every profile now has six metric cards (row count + five separate sums). Bank-file dates start collapsed, with exact day totals and day count visible in the summary. Expand/collapse-all controls and collapsible settlement dates reduce scrolling. Daily sums reuse scaled decimal arithmetic and propagate invalid-value warnings; they include only rows admitted into the Matched date groups.

Variance now explicitly filters trimmed/case-insensitive **A = `Bank line`**, before date parsing or AO aggregation. Other line types (including subtotal/total rows) are counted as excluded and do not affect sums or date-error warnings. Eligible date-error rows are still reported. Workbook regression coverage includes a non-Bank-line total with an invalid filename and large amount to confirm it is excluded; browser checks verify six cards, default collapse, expand/collapse controls, exact daily totals and the variance filter.

## Project 05 — Positional append into an existing Output workbook

Open `append-excel.html`. Choose Input and Output `.xlsx` files (100 MB each), their sheets and the last Input header row. Preview the A→A/B→B mapping and append position, then download a new Output. Original files remain unchanged. Input header/preamble rows are skipped; entirely empty Input data rows are skipped. A completely empty destination receives one Input header row automatically. Output row and Excel Table bounds are checked before writing.

The worker preserves the workbook package rather than round-tripping it through a new SheetJS workbook. A streaming ZIP rewrite copies unmodified members with identical uncompressed bytes, transforms only the selected worksheet, and patches related metadata. Existing Output cells/formulas remain; appended Input formulas use saved results and fail if uncached. New cells inherit available last-row Output styles or mapped Input number formats, with date-epoch normalization. New text is inline-string OOXML, preserving IDs and avoiding formula injection. The worksheet transformer handles namespace prefixes and XML/chunk boundaries without allocating its entire XML string.

Supported related sources are expanded for the appended rows: a single contiguous Excel Table starting at A and ending on the destination's last row; direct Pivot cache worksheet references; and direct named ranges used by a Pivot. Related cache definitions enable refresh-on-load; Pivot table definitions/cache records and other sheets remain. The browser does **not** calculate Pivot results. Users must open in Excel, use **Data → Refresh All**, and verify totals. General SUM/formula reference ranges are preserved, not automatically widened, and new-row formulas are not synthesized. Dynamic/external Pivot source formulas are not rewritten.

Reject encrypted/signed files, protected destination sheets, destination sheets containing Pivot tables, multiple target Excel Tables, tables with Total rows, unsafe table alignment, excess columns or Excel row-limit overflow. These cases need a separate data sheet or manual workbook preparation instead of risking Pivot/data overwrite. Metadata parts over 8 MB reject rather than loading arbitrary large metadata strings. Worker cancellation is available; use the reload-sheet-list button after a canceled metadata read.

Validation: `node tests/append-workbook.cjs` covers data/ID/decimal append, source-range refresh, unrelated package byte preservation including formula sheet and opaque binary content, table expansion, empty-output headers, protected/signed rejection and prefixed XML chunk boundaries. A separate browser test used an actual openpyxl-created Pivot workbook, appended two rows, downloaded the result and reopened it independently with openpyxl: Pivot definition and old formula remained, source expanded A1:B2→A1:B4, refresh-on-load was enabled, and only data-sheet/workbook/cache-definition parts changed. Actual Excel Pivot refresh was not automated or claimed.

Project 06 **Export diff found** exports Matched Transactions only when the bank date extracted from SourceFileName A differs from settlement O. Summary groups use both dates, Bank Profile H and transaction type D, combining transactions across SourceFileNames. The Sourcefile cell lists distinct original names; a Sourcefiles sheet also lists all names by group (used as fallback if the cell exceeds Excel’s 32,767-character limit). The 13 output columns contain source, dates (DD/MM/YYYY), profile, count, sums Q/R/S/AC/AA, Net amount, transaction type D and a blank Remark. Net amount is the signed sum R + S + AC + AA, as requested. Invalid dates are excluded with a status count; invalid amounts block export rather than silently exporting partial totals. Decimal totals that cannot round-trip to Excel numbers remain exact text. Export runs in the existing worker. Tests: `node tests/reconcile-workbook.cjs`.

Project 03 output filenames copy the unique valid DDMMYYYY date from the MASTER filename, e.g. `detail 01102026.xlsx` → `WeChat 01102026.xlsx` (or `_part001.xlsx`). No additional date selection is needed. A missing, invalid or ambiguous date blocks export with a rename instruction, rather than inventing a date. Summary.xlsx records the date and actual output filenames.

## Project 07 — Combine files into Excel

Open `statements.html`. Drop files into the box or use the file picker, enter the output filename and click **รวมไฟล์**. Add files in multiple batches or remove individual files before combining. Each input file becomes one Excel worksheet in input order. Sheet names come from filenames and receive suffixes on collision. The browser processes all files locally. PDF files are excluded. Limits are 30 files, 30 MB per file and 150 MB overall.

- Spreadsheets use the first sheet. XLSX preserves supported original formatting and worksheet parts. If original sheet parts cannot be merged, the app falls back to the cell values and supported number formats and reports that in the status. Other supported workbook formats (XLS, XLSM, XLSB, ODS) use values and supported number formats.
- Delimited text uses separate columns when the delimiter can be detected. Other text uses one column. Text identifiers and amounts remain text to preserve their original spelling and leading zeros.
- Other files, including unreadable spreadsheets, use a worksheet with the filename, type, size and Base64 content. Join the cells below the Base64 header in row order, then decode the result to recover the original bytes.

Serve this directory and run `node tests/statements-browser.cjs` (default localhost:8165, override `STATEMENT_TEST_URL`) to check multi-file input, output naming, first-sheet selection, mixed formats, PDF exclusion and binary recovery.

Project 04 blank headers: columns with no header and no data below the selected header row are skipped (including formatted empty columns and empty merged-header cells). If a header is blank but the column contains data, including zero or a formula, it is retained under a positional label such as `Column P (ไม่มีหัวตาราง)` and explicitly warned about in the column-selection preview. Unnamed columns align by physical position across inputs; they are not guessed to correspond to named columns. Existing duplicate named headers still fail. Header merges and original visual layout are not reproduced in the combined data table. Regression coverage: `tests/merge-workbook.cjs` includes merged B:P headers, populated blank P, zeros and empty trailing columns.

Project 06 KTC and transaction types: SourceFileName matching `006_9818508483_261101_RMer-02` (optional extension) is read as YYMMDD → 01/11/2026; YY is mapped to 2000–2099 with strict calendar validation. Existing SCB YYYYMMDD extraction remains supported. Matched summaries and Diff found now separate D transaction types, normalizing Settled and Refund Calculated (RC), while retaining other/blank types separately. Diff found includes a type column; its Sourcefiles mapping includes the type too. Daily totals still aggregate the visible subgroups.

Missing retains the original scope (D=Settled, O in Matched bank-file dates, G not found in any Matched G; blank G remains flagged). It now also summarizes pending counts by H Bank Profile on the page. Export Missing produces Summary (profile/count/total) and Missing in Acquirer (all scoped pending rows, all original columns and header rows). Export Unexpected includes all nonempty source rows, not only the current 50-row preview. Both preserve readable cell values/types/number formats and date epoch; formulas use saved results rather than formulas that might reference excluded rows. No layouts/charts are copied. Tests cover KTC dates and invalid dates, separate Settled/RC groups, profile summary, Missing exclusions, Unexpected >50 records, text identifiers and numeric values. Chromium smoke validation also covered the four-sheet run and all three export buttons.

Project 04 file order: before analysis, choose original upload order, natural filename ascending/descending (file1, file2, file10), or move individual files with ↑/↓. The numbered list is the export order. Reordering invalidates analysis/download and requires checking files again. Later upload batches respect the selected sort mode; original order can be restored. Append-all-rows mode hides header-row and output-column filtering; the preview’s A/B/C labels are interface labels only and are not written as a header. Optional Source File adds the source filename on every copied row, including internal blank rows, without introducing a new header. Merge layout/images remain outside Project 04 scope. Tests: `node tests/merge-workbook.cjs` covers raw positional rows, internal blanks, duplicate headings, mixed widths, CSV and Source File; serve locally and run `node tests/merge-order-browser.cjs` (default localhost:8205, override `MERGE_TEST_URL`) for natural/manual/original ordering, downloaded XLSX row order, preview invalidation and backward-compatible header mode.

Project 04 preview formatting fallback: SSF rejects some valid/custom number-format strings such as `#,0`. Such a display failure now falls back to the underlying value in the preview with a visible format warning, rather than aborting analysis/merge. The XLSX writer still preserves the original numeric values, types and format code. Both raw and header-aware modes are regression-tested with `#,0`, decimal/negative values and leading-zero IDs; the browser download test also includes this format.

## Project 08 — VISA bank text totals to Excel

Open `bank-text.html`. Select/drop up to 50 TXT/TEXT files (10 MB each, 100 MB total), or paste an entire report into the optional text input. Multiple batches from different folders are supported. Choose automatic UTF-8/UTF-16-BOM/Windows-874 detection or an explicit encoding per file, then read reports in a worker; cancellation terminates it. Results are paginated at 50 rows and all reports are initially selected. Export all selected reports, including incomplete ones, or use “เลือกเฉพาะที่อ่านครบ” to select only complete reports. Unreadable fields export as blank cells and Remark lists the missing or invalid fields.

The initial parser targets **VISA VSS-110** layouts supplied as screenshots, not arbitrary bank TXT formats. It extracts REPORT DATE (not PROC DATE), the full left-hand REPORTING FOR value, SETTLEMENT CURRENCY, and the rightmost TOTAL AMOUNT from TOTAL INTERCHANGE VALUE, TOTAL REIMBURSEMENT FEES, TOTAL VISA CHARGES and NET SETTLEMENT AMOUNT. NET SETTLEMENT AMOUNT is the final Total, not FUNDS TRANSFER AMOUNT or a TOTAL ACQUIRER row. CR is positive and DB negative; unsigned values keep their numeric sign. Rows must contain complete credit/debit/total fields (optionally a count), with strict grouping/number validation. Missing fields are not treated as zero. DDMMMYY dates use 2000–2099 and validate actual calendar dates.

Report headers delimit records, with currency sub-blocks kept separate. Matching keys on increasing numbered pages continue the same report and take the last occurrence of each total without adding repeated page summaries. Page numbering restarting creates a new report. Different Reporting for/date/currency/report identities stay separate. Conflicting repeated total values are noted, with source lines available to inspect. Missing/mixed headers, unsupported report IDs and unsafe Excel numeric precision are reported rather than guessed. A mismatch between interchange + fee + charges and net produces a review note, without replacing the reported net.

The exported workbook contains **Summary**: Source File, Report date (DD/MM/YYYY text), Reporting for (text), Settlement currency, Total interchange value, Total fee, Visa charges, Total and Remark. Amount cells are signed numbers with decimal formats and can be summed in Excel; currencies are never silently aggregated. **Source lines** contains report identity, original line number and text, and parsed signed amount for an audit trail. Text identifiers remain text. Text file contents remain local; no Gmail or other bank connection is involved.

Validation: `node tests/bank-text-core.cjs` covers both screenshot-derived totals (4.94 and 24.79), rightmost-column selection, CR/DB, date precedence, report identities, currencies, continuation pages, last totals and invalid/missing fields. `node tests/bank-text-worker.cjs` tests multiple files, UTF-8/UTF-16, incomplete-record export with blank cells and Remark, signed numeric Excel output and source audit. Serve this directory and run `node tests/bank-text-browser.cjs` (default localhost:8225, override BANK_TEXT_TEST_URL) for multiple upload batches, all/complete-record selection, XLSX download, clearing and pasted reports. Desktop/mobile navigation was checked across all eight pages. Tests use synthetic text based on screenshots; actual customer TXT layout has not been available for validation.

Project 04 bulk sheet selection: “เลือกชีตสำหรับทุกไฟล์” offers the existing individual selection, **all sheets of every file**, or one common sheet name across workbooks. All-sheet mode includes hidden worksheets and follows workbook tab order within the sorted/manual file order; CSV is always one sheet. Common-name mode validates that every Excel file contains the exact selected name and gives a specific error if missing instead of skipping files. CSV remains included as one sheet. Per-file sheet controls are disabled when a bulk mode is active. Changing sheet scope invalidates previous analysis/download. File cards show selected sheet names, counts per sheet and total rows; overall counts distinguish physical files from worksheets. All-sheet input respects the same total Excel row limit and both raw/header-aware merge modes. Optional Source File continues to contain the filename, without an added source-sheet column. Test `node tests/merge-sheets-browser.cjs` with the site at localhost:8235 (or MERGE_TEST_URL): XLSX and XLS multiple tabs plus CSV, hidden sheets, exact output order, counts, common-sheet selection/missing-name errors, raw/header-aware output and original individual controls.

Previous Project 03 large input benchmark: the prior 100 MB gate is now 250 MB (binary MB), checked in both the page and worker. Selecting a file over 100 MB automatically chooses 10,000 output rows per part; users can still change the part size. The compact XLSX/streaming CSV reader and worker cancellation remain unchanged. This raises the input cap, not a guarantee that every 250 MB compressed workbook fits browser memory. Validation used a real 115.2 MB synthetic XLSX ZIP_STORED worksheet with 15,000 rows and 31 columns: Chromium loaded preview, classified all rows (7,500 matched / 7,500 unmatched), exported ZIP and stayed responsive. Independent XML inspection verified every matched ID once, all source columns including the last Thai column, long descriptions and the date filename. A >250 MB sparse fixture was rejected by the browser before parsing. Existing ACQ/XML regression suites passed. Customer 105.4 MB XLSX was not available for direct validation.


## Project 09 — Reference search

Open `reference-search.html` and enter references separated by whitespace. Add one or more XLSX, XLS or CSV files, or select a folder to include supported files from its subfolders. The search checks displayed cell text for case-insensitive substring matches. The default scope includes every worksheet, including hidden sheets. The first-sheet option searches only the first Excel tab per workbook. CSV counts as one sheet and uses logical record numbers, including blank records. Quoted multiline cells stay in one record.

Each source row appears once with all matching references, the filename (relative path for folder uploads), worksheet and 1-based row number. The results list references with no matches. Use the column controls to show and export the source columns you need, labeled by position (A, B, etc.). The export always includes the four source and match columns. Source cell text is exported as displayed, preserving leading zeros and formatting in text. Results and files stay in the browser. The worker reads files in sequence and retains matching rows for pagination and export.

Serve the repository and run `node tests/reference-search-browser.cjs` (default localhost:8000, override REFERENCE_TEST_URL) to test mixed-format search, folder selection, sheet scope, source coordinates, pagination, unmatched references, column visibility and XLSX export.

## Project 10 — Statement PDF

Open `statement-pdf.html` and choose the UOB or TTB tab. Load an Excel (`.xlsx` or `.xls`) or CSV report, choose a sheet when the workbook has multiple sheets, and check the preview. Click **บันทึก PDF** and choose **Save as PDF** in the browser print dialog. The tabs keep their own files and previews while switching banks; report data is processed in the browser.

UOB uses the bank's H1/H2/D1/D2 report structure. TTB uses the bank's named transaction columns and uses the supplied default company name, which you can edit before printing. Existing bank layouts, transaction totals and print styles come from the supplied templates.
