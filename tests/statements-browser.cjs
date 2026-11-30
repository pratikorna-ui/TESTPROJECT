const assert = require('node:assert/strict');
const fs = require('node:fs');
const {chromium} = require('playwright');
const XLSX = require('../vendor/xlsx.full.min.js');

async function run() {
  const workbook = XLSX.utils.book_new();
  const source = XLSX.utils.aoa_to_sheet([['Account', 'Amount'], ['000123', 1234.56]]);
  source.B2.z = '#,##0.00';
  XLSX.utils.book_append_sheet(workbook, source, 'First');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['DO NOT COPY']]), 'Second');
  const legacy = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(legacy, XLSX.utils.aoa_to_sheet([['legacy']]), 'First');
  const payload = (name, content) => ({name, mimeType: 'application/octet-stream', buffer: Buffer.from(content)});
  const binary = Buffer.alloc(30001, 255);
  binary[0] = 0;
  const browser = await chromium.launch({executablePath: '/usr/bin/chromium', args: ['--no-sandbox']});
  try {
    const page = await browser.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.goto((process.env.STATEMENT_TEST_URL || 'http://127.0.0.1:8165') + '/statements.html');
    assert(await page.locator('#run').isDisabled());
    assert.equal(await page.locator('#output-name').inputValue(), '');
    assert.equal(await page.locator('input[type=month]').count(), 0);
    await page.evaluate(bytes => {
      const drop = new DataTransfer();
      drop.items.add(new File([new Uint8Array(bytes)], 'account.xlsx'));
      drop.items.add(new File(['%PDF-1.7'], 'renamed.bin'));
      document.getElementById('drop').dispatchEvent(new DragEvent('drop', {bubbles: true, dataTransfer: drop}));
    }, Array.from(new Uint8Array(XLSX.write(workbook, {type: 'array', bookType: 'xlsx'}))));
    await page.getByRole('status').filter({hasText: 'renamed.bin (ไม่รองรับ PDF)'}).waitFor();
    await page.locator('#files').setInputFiles([
      payload('account.xls', XLSX.write(legacy, {type: 'array', bookType: 'biff8'})),
      payload('bank.dat', 'บัญชี|ยอด\n000987|1234.50'),
      payload('notes.md', '# Notes\nข้อความไทย'),
      payload('archive.bin', binary),
      payload('skip.PDF', 'fake file'),
      payload('remove.txt', 'remove this')
    ]);
    await page.getByRole('status').filter({hasText: 'skip.PDF (ไม่รองรับ PDF)'}).waitFor();
    await page.getByRole('button', {name: 'ลบ remove.txt'}).click();
    await page.locator('#output-name').fill('BAY combined.xlsx');
    const pending = page.waitForEvent('download');
    await page.locator('#run').click();
    const download = await pending;
    assert.equal(download.suggestedFilename(), 'BAY combined.xlsx');
    const book = XLSX.read(fs.readFileSync(await download.path()), {type: 'buffer', cellNF: true});
    assert.deepEqual(book.SheetNames, ['account', 'account_2', 'bank', 'notes', 'archive']);
    assert.equal(book.Sheets.account.A2.v, '000123');
    assert.equal(book.Sheets.account.B2.v, 1234.56);
    assert.equal(book.Sheets.account.B2.z, '#,##0.00');
    assert.equal(book.Sheets.account_2.A1.v, 'legacy');
    assert.equal(book.Sheets.bank.A2.v, '000987');
    assert.equal(book.Sheets.bank.B2.v, '1234.50');
    assert.equal(book.Sheets.notes.A2.v, 'ข้อความไทย');
    assert.equal(book.Sheets.archive.B1.v, 'archive.bin');
    const encoded = book.Sheets.archive.A5.v + book.Sheets.archive.A6.v;
    assert.deepEqual(Buffer.from(encoded, 'base64'), binary);
    await page.locator('#output-name').fill('changed');
    assert.equal(await page.locator('#download').isVisible(), false);
    await page.reload();
    const dateBook = XLSX.utils.book_new();
    dateBook.Workbook = {WBProps: {date1904: true}};
    const datedSheet = XLSX.utils.aoa_to_sheet([[1, 0.5]]);
    datedSheet.A1.z = 'yyyy-mm-dd';
    datedSheet.B1.z = '[h]:mm';
    XLSX.utils.book_append_sheet(dateBook, datedSheet, 'Dates');
    await page.locator('#files').setInputFiles(payload('dates.xlsx', XLSX.write(dateBook, {type: 'array'})));
    await page.locator('#output-name').fill('dates output');
    const fallbackPending = page.waitForEvent('download');
    await page.locator('#run').click();
    const fallback = await fallbackPending;
    const dates = XLSX.read(fs.readFileSync(await fallback.path()), {type: 'buffer'}).Sheets.dates;
    assert.equal(dates.A1.w, '1904-01-02');
    assert.equal(dates.B1.w, '12:00');
    await page.getByRole('status').filter({hasText: 'ใช้ค่าจากชีตแรกของ XLSX'}).waitFor();
    assert.deepEqual(errors, []);
    console.log('PASS: mixed drop/picker, PDF rejection, unique sheets, Excel/Thai/text, binary round-trip, output name and download invalidation');
  } finally {
    await browser.close();
  }
}

run().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
