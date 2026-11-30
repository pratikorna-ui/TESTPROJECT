'use strict';
const byId = id => document.getElementById(id);
const fields = ['Account number','Currency','Transaction date','Time','Transaction code','Transaction description','Cheque number','Withdrawal','Deposit','Balance','Teller Id'];
const asText = value => String(value ?? '').trim();
const headerKey = value => asText(value).toLowerCase().replace(/[\s_]+/g, '');
const pad = value => String(value).padStart(2, '0');
let workbook;
let loadNumber = 0;

function cents(value, row, field) {
  let input = asText(value);
  if (!input || input === '-' || input === '–') return null;
  if (/^\(.*\)$/.test(input)) input = '-' + input.slice(1, -1);
  const parts = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?$/.exec(input);
  if (!parts) throw new Error(`แถว ${row} คอลัมน์ ${field} มียอดเงินที่อ่านไม่ได้`);
  const fraction = (parts[3] || '').padEnd(3, '0');
  const whole = BigInt(parts[2].replace(/,/g, '')) * 100n;
  const absolute = whole + BigInt(fraction.slice(0, 2)) + (fraction[2] >= '5' ? 1n : 0n);
  return parts[1] === '-' ? -absolute : absolute;
}

function money(value, dashForZero = false) {
  if (value === null || (dashForZero && value === 0n)) return '-';
  const absolute = value < 0n ? -value : value;
  return (value < 0n ? '-' : '') + (absolute / 100n).toLocaleString('en-US') + '.' + pad(absolute % 100n);
}

function dateText(value, date1904) {
  if (typeof value === 'number') {
    const date = XLSX.SSF.parse_date_code(value, {date1904});
    if (date) return `${pad(date.d)}/${pad(date.m)}/${date.y}`;
  }
  const input = asText(value);
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:T.*)?$/.exec(input);
  if (iso) return `${pad(iso[3])}/${pad(iso[2])}/${iso[1]}`;
  const dmy = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(input);
  return dmy ? `${pad(dmy[1])}/${pad(dmy[2])}/${dmy[3]}` : input;
}

function timeText(value) {
  if (typeof value === 'number') {
    const seconds = Math.round((value % 1) * 86400) % 86400;
    return [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60].map(pad).join(':');
  }
  const input = asText(value);
  const clock = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(input);
  return clock ? [pad(clock[1]), clock[2], clock[3] || '00'].join(':') : input;
}

function parseReport(book, sheetName) {
  const sheet = book.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(sheet, {header:1,defval:'',blankrows:true});
  const start = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']).s : {r:0,c:0};
  const keys = fields.map(headerKey);
  const header = data.findIndex(row => row.some(value => headerKey(value) === 'transactiondate') &&
    row.some(value => ['accountnumber','transactioncode','balance'].includes(headerKey(value))));
  if (header < 0) throw new Error('ไม่พบหัวตาราง TTB ในชีตนี้');
  const headings = data[header].map(headerKey);
  const positions = keys.map(key => headings.indexOf(key));
  const missing = fields.filter((_, index) => positions[index] < 0);
  if (missing.length) throw new Error('ไม่พบคอลัมน์ ' + missing.join(', '));

  const rows = [];
  const date1904 = Boolean(book.Workbook?.WBProps?.date1904);
  let account, currency, totalOut = 0n, totalIn = 0n;
  for (let i = header + 1; i < data.length; i++) {
    const row = data[i];
    if (!row.some(value => asText(value))) continue;
    const number = start.r + i + 1;
    const [acct, ccy, date, time, code, description, cheque, out, deposit, balance, teller] =
      positions.map(position => row[position]);
    const displayId = (value, fieldIndex) => {
      const cell = sheet[XLSX.utils.encode_cell({r:start.r + i,c:start.c + positions[fieldIndex]})];
      return typeof value === 'number' && /^0+$/.test(cell?.z || '')
        ? String(value).padStart(cell.z.length, '0') : asText(value);
    };
    const currentAccount = displayId(acct, 0);
    const currentCurrency = asText(ccy);
    if (!currentAccount || !currentCurrency || !asText(date)) {
      throw new Error(`แถว ${number} ต้องมีเลขบัญชี สกุลเงิน และวันที่ทำรายการ`);
    }
    account ??= currentAccount;
    currency ??= currentCurrency;
    if (currentAccount !== account || currentCurrency !== currency) {
      throw new Error(`แถว ${number} มีเลขบัญชีหรือสกุลเงินต่างจากรายการแรก กรุณาใช้หนึ่งบัญชีและหนึ่งสกุลเงินต่อชีต`);
    }
    const withdrawal = cents(out, number, 'Withdrawal');
    const incoming = cents(deposit, number, 'Deposit');
    const closing = cents(balance, number, 'Balance');
    totalOut += withdrawal ?? 0n;
    totalIn += incoming ?? 0n;
    rows.push([dateText(date, date1904),timeText(time),asText(code),asText(description),
      displayId(cheque, 6) || '-',money(withdrawal,true),money(incoming,true),money(closing),displayId(teller,10) || '0']);
  }
  if (!rows.length) throw new Error('ไม่พบรายการธุรกรรมในชีตนี้');
  return {account,currency,rows,totalOut,totalIn};
}

function setStatus(message, error = false) {
  byId('status').textContent = message;
  byId('status').classList.toggle('error', error);
}

function clearReport() {
  byId('rows').replaceChildren();
  byId('preview').hidden = true;
  byId('print').disabled = true;
  document.body.classList.remove('ready');
}

function renderSheet() {
  clearReport();
  try {
    const result = parseReport(workbook, byId('sheet').value);
    const fragment = document.createDocumentFragment();
    function appendRow(values, isTotal = false) {
      const row = document.createElement('tr');
      if (isTotal) row.className = 'total';
      values.forEach((value, index) => {
        const cell = row.insertCell();
        cell.textContent = value;
        if ([0,1,4].includes(index)) cell.className = 'center';
        if ([5,6,7].includes(index)) cell.className = 'amount';
      });
      fragment.append(row);
    }
    result.rows.forEach(row => appendRow(row));
    appendRow(['','','','','',money(result.totalOut,true),money(result.totalIn,true),'',''], true);
    byId('rows').append(fragment);
    byId('account').textContent = result.account;
    byId('currency').textContent = result.currency;
    byId('companyOut').textContent = byId('company').value;
    byId('preview').hidden = false;
    byId('print').disabled = false;
    document.body.classList.add('ready');
    document.title = 'TTB ' + result.account + '_' + result.rows[0][0].replace(/\W/g, '');
    setStatus(`พร้อมบันทึก PDF · ${result.rows.length.toLocaleString('en-US')} รายการ`);
  } catch (error) {
    setStatus(error.message, true);
  }
}

byId('file').addEventListener('change', async event => {
  const currentLoad = ++loadNumber;
  clearReport();
  workbook = undefined;
  byId('sheetField').hidden = true;
  byId('sheet').replaceChildren();
  const file = event.target.files[0];
  if (!file) return setStatus('เลือกไฟล์ Excel หรือ CSV');
  setStatus('กำลังอ่านไฟล์…');
  try {
    const bytes = await file.arrayBuffer();
    if (currentLoad !== loadNumber) return;
    const isCsv = /\.csv$/i.test(file.name);
    if (!/\.(csv|xlsx|xls)$/i.test(file.name)) throw new Error('รองรับไฟล์ .xlsx, .xls และ .csv');
    let input = bytes;
    if (isCsv) {
      try { input = new TextDecoder('utf-8',{fatal:true}).decode(bytes); }
      catch { input = new TextDecoder('windows-874').decode(bytes); }
    }
    workbook = XLSX.read(input, {type:isCsv ? 'string' : 'array',raw:isCsv,cellNF:true});
    if (!workbook.SheetNames.length) throw new Error('ไม่มีชีตในไฟล์นี้');
    for (const name of workbook.SheetNames) byId('sheet').add(new Option(name,name));
    byId('sheetField').hidden = workbook.SheetNames.length < 2;
    renderSheet();
  } catch (error) {
    if (currentLoad === loadNumber) setStatus('เปิดไฟล์ไม่ได้ · ' + error.message, true);
  }
});
byId('sheet').addEventListener('change', renderSheet);
byId('company').addEventListener('input', event => byId('companyOut').textContent = event.target.value);
byId('print').addEventListener('click', () => window.print());
