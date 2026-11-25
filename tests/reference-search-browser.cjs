const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const {chromium} = require('playwright');
const XLSX = require('../vendor/xlsx.full.min.js');

async function run() {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'references-'));
  const browser = await chromium.launch({executablePath: '/usr/bin/chromium', args: ['--no-sandbox']});
  try {
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([
      ['heading'], [], ['abc-77 / xyz', 123, 'same row'], ...Array.from({length: 31}, () => ['abc'])
    ]), 'First');
    book.Sheets.First.B3.z = '00000';
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['only-second'], ['XYZ']]), 'Hidden');
    XLSX.utils.book_set_sheet_visibility(book, 'Hidden', 1);
    const excel = path.join(folder, 'test.xlsx');
    fs.writeFileSync(excel, Buffer.from(XLSX.write(book, {type: 'array', bookType: 'xlsx'})));
    const legacy = path.join(folder, 'old.xls');
    const oldBook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(oldBook, XLSX.utils.aoa_to_sheet([['legacy', 'ABC']]), 'Old');
    fs.writeFileSync(legacy, Buffer.from(XLSX.write(oldBook, {type: 'array', bookType: 'biff8'})));
    const uploads = path.join(folder, 'uploads');
    fs.mkdirSync(path.join(uploads, 'nested'), {recursive: true});
    fs.writeFileSync(path.join(uploads, 'ignore.txt'), 'ABC');
    fs.writeFileSync(path.join(uploads, 'nested', 'sample.csv'), 'Header,Ref\r\n\r\n"two\r\nlines","000ABC"\r\n');

    const page = await browser.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    const base = process.env.REFERENCE_TEST_URL || 'http://127.0.0.1:8000';
    await page.goto(base + '/bank-text.html');
    await page.getByRole('link', {name: '09 · ค้นหา Reference'}).click();
    assert.equal(await page.locator('nav a[aria-current]').textContent(), '09 · ค้นหา Reference');
    await page.locator('#references').fill('ABC xyz\nonly-second MISSING abc');
    await page.locator('#reference-files').setInputFiles([excel, legacy]);
    await page.locator('#reference-folder').setInputFiles(uploads);
    assert.match(await page.locator('#file-count').textContent(), /3 ไฟล์/);
    await page.locator('#search').click();
    await page.locator('#reference-table table').waitFor();
    assert.equal(await page.locator('#match-count').textContent(), 'พบ 36 แถว');
    assert.match(await page.locator('#missing-references').textContent(), /MISSING$/);
    const rows = page.locator('#reference-table tbody tr');
    assert.deepEqual(await rows.first().locator('td').allTextContents(), [
      'ABC xyz', 'test.xlsx', 'First', '3', 'abc-77 / xyz', '00123', 'same row'
    ]);
    assert.equal(await rows.count(), 30);
    await page.locator('#next-results').click();
    await page.waitForFunction(() => document.querySelector('#results-page').textContent === 'หน้า 2 / 2');
    assert.equal(await rows.count(), 6);
    assert.deepEqual((await rows.last().locator('td').allTextContents()).slice(0, 4), [
      'ABC', 'uploads/nested/sample.csv', 'CSV', '3'
    ]);

    await page.locator('#matched-rows summary').click();
    await page.getByRole('checkbox', {name: 'C', exact: true}).uncheck();
    assert.equal(await page.locator('#reference-table th').count(), 6);
    const downloading = page.waitForEvent('download');
    await page.locator('#export-references').click();
    const download = await downloading;
    assert.equal(download.suggestedFilename(), 'reference_matches.xlsx');
    const output = XLSX.read(fs.readFileSync(await download.path()), {type: 'buffer'}).Sheets['Reference matches'];
    const values = XLSX.utils.sheet_to_json(output, {header: 1});
    assert.equal(values.length, 37);
    assert.deepEqual(values[0], ['Reference', 'ชื่อไฟล์', 'ชีต', 'เลขแถว', 'A', 'B']);
    assert.equal(values[1][5], '00123');
    assert.deepEqual(values.slice(-4).map(row => row.slice(0, 4)), [
      ['only-second', 'test.xlsx', 'Hidden', 1],
      ['xyz', 'test.xlsx', 'Hidden', 2],
      ['ABC', 'old.xls', 'Old', 1],
      ['ABC', 'uploads/nested/sample.csv', 'CSV', 3]
    ]);
    assert.deepEqual(values.at(-1).slice(4), ['two\nlines', '000ABC']);

    await page.locator('#sheet-scope').selectOption('first');
    assert.equal(await page.locator('#search-results').isVisible(), false);
    await page.locator('#search').click();
    await page.locator('#match-count').getByText('พบ 34 แถว', {exact: true}).waitFor();
    assert.match(await page.locator('#missing-references').textContent(), /only-second MISSING$/);
    await page.locator('#references').fill('no-result');
    await page.locator('#search').click();
    await page.locator('#match-count').getByText('พบ 0 แถว', {exact: true}).waitFor();
    assert.equal(await page.locator('#export-references').isVisible(), false);
    await page.locator('#reference-files').setInputFiles({
      name: 'broken.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from('invalid workbook')
    });
    await page.locator('#search').click();
    await page.getByRole('status').filter({hasText: 'broken.xlsx · อ่านสมุดงาน Excel ไม่ได้'}).waitFor();
    assert.equal(await page.locator('#search-results').isVisible(), false);
    assert.deepEqual(errors, []);
    console.log('PASS: mixed XLSX/XLS/CSV and folder upload, row matching, scope, unmatched references, pagination, selected columns and Excel download');
  } finally {
    await browser.close();
    fs.rmSync(folder, {recursive: true, force: true});
  }
}

run().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
