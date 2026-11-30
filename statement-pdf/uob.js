'use strict';
const $ = id => document.getElementById(id);
const asText = value => String(value ?? '').trim();
const key = value => asText(value).toLowerCase().replace(/[\s_]+/g,'');
const accountKey = value => asText(value).replace(/[\s-]/g,'');
const pad = value => String(value).padStart(2,'0');
let workbook;
let sequence = 0;

function cents(value, row, field) {
  let text = asText(value);
  if (!text || text === '-' || text === '–') return null;
  if (/^\(.*\)$/.test(text)) text = '-' + text.slice(1,-1);
  const parts = /^([+-]?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?$/.exec(text);
  if (!parts) throw new Error(`แถว ${row} คอลัมน์ ${field} มียอดเงินที่อ่านไม่ได้`);
  const fraction = (parts[3] || '').padEnd(3,'0');
  const absolute = BigInt(parts[2].replace(/,/g,''))*100n + BigInt(fraction.slice(0,2)) + (fraction[2] >= '5' ? 1n : 0n);
  return parts[1] === '-' ? -absolute : absolute;
}

function money(value, dash = false) {
  if (value === null || (dash && value === 0n)) return '-';
  const absolute = value < 0n ? -value : value;
  return (value < 0n ? '-' : '') + (absolute / 100n).toLocaleString('en-US') + '.' + pad(absolute % 100n);
}

function displayDate(value, date1904) {
  if (typeof value === 'number') {
    const date = XLSX.SSF.parse_date_code(value,{date1904});
    if (date) return `${pad(date.d)}/${pad(date.m)}/${date.y}`;
  }
  const text = asText(value);
  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:T.*)?$/.exec(text);
  if (iso) return `${pad(iso[3])}/${pad(iso[2])}/${iso[1]}`;
  const date = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(text);
  return date ? `${pad(date[1])}/${pad(date[2])}/${date[3]}` : text;
}

function columns(row, fields) {
  const headings = row.map(key);
  const indices = fields.map(field => headings.indexOf(key(field)));
  const missing = fields.filter((_,index) => indices[index] < 0);
  if (missing.length) throw new Error('ไม่พบคอลัมน์ ' + missing.join(', '));
  return indices;
}

function parseReport(book, sheetName) {
  const sheet = book.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',blankrows:true});
  const start = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']).s : {r:0,c:0};
  const tag = row => asText(row[0]).toUpperCase();
  const header = data.findIndex(row => tag(row) === 'H1' && row.some(value => key(value) === 'accountname'));
  const detail = data.findIndex((row,index) => index > header && tag(row) === 'D1' && row.some(value => key(value) === 'deposit'));
  if (header < 0 || detail < 0) throw new Error('ไม่พบโครงสร้างรายงาน UOB (H1/H2/D1/D2) ในชีตนี้');
  const metadataRows = data.slice(header+1,detail).filter(row => tag(row) === 'H2');
  if (metadataRows.length !== 1) throw new Error('รายงานต้องมีข้อมูลบัญชี H2 หนึ่งรายการต่อชีต');
  const meta = columns(data[header],['Account Number','Type','Account Name']);
  const detailCols = columns(data[detail],['Account Number','Date','Description','Withdrawal','Deposit','Ledger Balance','Your Reference']);
  const accountText = (value, rowIndex, colIndex) => {
    const cell = sheet[XLSX.utils.encode_cell({r:start.r+rowIndex,c:start.c+colIndex})];
    return typeof value === 'number' && /^0+$/.test(cell?.z || '')
      ? String(value).padStart(cell.z.length,'0') : asText(value);
  };
  const metadata = metadataRows[0];
  const account = accountKey(accountText(metadata[meta[0]],data.indexOf(metadata),meta[0]));
  const type = asText(metadata[meta[1]]);
  const name = asText(metadata[meta[2]]);
  if (!account || !name) throw new Error('ข้อมูล H2 ต้องมีเลขบัญชีและชื่อบัญชี');
  let withdrawalTotal = 0n, depositTotal = 0n;
  const rows = [];
  const date1904 = Boolean(book.Workbook?.WBProps?.date1904);
  for (let index = detail+1; index < data.length; index++) {
    const record = data[index];
    if (tag(record) !== 'D2') continue;
    const [acct,date,description,withdrawal,deposit,balance,reference] = detailCols.map(col => record[col]);
    if (key(record[1]) === 'detail' && record.slice(2).every(value => !asText(value))) continue;
    const number = start.r+index+1;
    if (accountKey(accountText(acct,index,detailCols[0])) !== account) throw new Error(`แถว ${number} มีเลขบัญชีไม่ตรงกับข้อมูล H2`);
    const formattedDate = displayDate(date,date1904);
    if (!/^\d{2}\/\d{2}\/\d{4}$/.test(formattedDate)) throw new Error(`แถว ${number} มีวันที่ที่อ่านไม่ได้`);
    const out = cents(withdrawal,number,'Withdrawal');
    const incoming = cents(deposit,number,'Deposit');
    withdrawalTotal += out ?? 0n;
    depositTotal += incoming ?? 0n;
    rows.push([formattedDate,asText(description),money(out,true),money(incoming,true),
      money(cents(balance,number,'Ledger Balance')),asText(reference)]);
  }
  if (!rows.length) throw new Error('ไม่พบรายการธุรกรรม D2 ในชีตนี้');
  const displayAccount = account.replace(/^(\d{3})(\d)(\d{5})(\d)$/,'$1-$2-$3-$4');
  const kind = /^sav(?:ing|ings) accounts?$/i.test(type) ? 'Saving Accounts' : type;
  return {account,displayAccount,name,kind,rows,totals:['','',money(withdrawalTotal,true),money(depositTotal,true),'','']};
}

function status(message,error = false) {
  $('status').textContent = message;
  $('status').classList.toggle('error',error);
}

function clear() {
  $('preview').hidden = true;
  $('print').disabled = true;
  $('rows').replaceChildren();
  document.title = 'UOB Statement PDF';
}

function render() {
  clear();
  try {
    const report = parseReport(workbook,$('sheet').value);
    const fragment = document.createDocumentFragment();
    for (const [index,values] of [...report.rows,report.totals].entries()) {
      const tr = document.createElement('tr');
      if (index === report.rows.length) tr.className = 'total';
      values.forEach((value,column) => {
        const td = tr.insertCell();
        td.textContent = value;
        if (column === 0) td.className = 'center';
        if (column >= 2 && column <= 4) td.className = 'amount';
      });
      fragment.append(tr);
    }
    $('rows').append(fragment);
    $('account').textContent = report.displayAccount;
    $('name').textContent = report.name;
    $('kind').textContent = report.kind;
    $('preview').hidden = false;
    $('print').disabled = false;
    document.title = 'UOB ' + report.rows[0][0].replaceAll('/','');
    status(`พร้อมบันทึก PDF · ${report.rows.length.toLocaleString('en-US')} รายการ`);
  } catch (error) {
    status(error.message,true);
  }
}

$('file').addEventListener('change',async event => {
  const request = ++sequence;
  clear();
  workbook = undefined;
  $('sheetField').hidden = true;
  $('sheet').replaceChildren();
  const file = event.target.files[0];
  if (!file) return status('เลือกไฟล์ Excel หรือ CSV');
  status('กำลังอ่านไฟล์…');
  try {
    if (!/\.(csv|xlsx|xls)$/i.test(file.name)) throw new Error('รองรับไฟล์ .xlsx, .xls และ .csv');
    const bytes = await file.arrayBuffer();
    if (request !== sequence) return;
    const csv = /\.csv$/i.test(file.name);
    let input = bytes;
    if (csv) {
      try { input = new TextDecoder('utf-8',{fatal:true}).decode(bytes); }
      catch { input = new TextDecoder('windows-874').decode(bytes); }
    }
    workbook = XLSX.read(input,{type:csv ? 'string' : 'array',raw:csv,cellNF:true, ...(csv ? {FS:','} : {})});
    for (const name of workbook.SheetNames) $('sheet').add(new Option(name,name));
    if (!workbook.SheetNames.length) throw new Error('ไม่มีชีตในไฟล์นี้');
    $('sheetField').hidden = workbook.SheetNames.length < 2;
    render();
  } catch (error) {
    if (request === sequence) status('เปิดไฟล์ไม่ได้ · ' + error.message,true);
  }
});
$('sheet').addEventListener('change',render);
$('print').addEventListener('click',() => window.print());
