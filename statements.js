'use strict';

const $ = id => document.getElementById(id);
const files = [];
const MAX_FILE = 30 * 1024 ** 2;
const MAX_TOTAL = 150 * 1024 ** 2;
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
let busy = false;
let downloadUrl;

function status(message) {
  $('status').textContent = message;
}

function invalidate() {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = null;
  $('download').hidden = true;
}

function lock(active) {
  busy = active;
  $('run').disabled = active || !files.length;
  $('files').disabled = active;
  $('output-name').disabled = active;
  $('entries').querySelectorAll('button').forEach(button => button.disabled = active);
}

function renderFiles() {
  $('entries').replaceChildren(...files.map((file, index) => {
    const row = document.createElement('li');
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.textContent = 'ลบ';
    remove.setAttribute('aria-label', 'ลบ ' + file.name);
    remove.onclick = () => {
      files.splice(index, 1);
      invalidate();
      renderFiles();
      status(files.length ? `เลือกแล้ว ${files.length} ไฟล์` : 'เลือกไฟล์เพื่อเริ่ม');
    };
    row.append(file.name + ' ', remove);
    return row;
  }));
  lock(busy);
}

async function addFiles(incoming) {
  if (busy || !incoming.length) return;
  lock(true);
  const skipped = [];
  let total = files.reduce((sum, file) => sum + file.size, 0);
  for (const file of incoming) {
    try {
      const start = await file.slice(0, 1024).arrayBuffer();
      if (/\.pdf$/i.test(file.name) || file.type === 'application/pdf' || new TextDecoder().decode(start).includes('%PDF-')) {
        throw Error('ไม่รองรับ PDF');
      }
      if (files.length >= 30 || file.size > MAX_FILE || total + file.size > MAX_TOTAL) {
        throw Error('เกินขีดจำกัดจำนวนหรือขนาดไฟล์');
      }
      files.push(file);
      total += file.size;
      invalidate();
    } catch (error) {
      skipped.push(file.name + ' (' + error.message + ')');
    }
  }
  lock(false);
  renderFiles();
  status(`เลือกแล้ว ${files.length} ไฟล์` + (skipped.length ? ' · ข้าม ' + skipped.join(', ') : ''));
}

function sheetName(filename, used) {
  const base = filename.replace(/\.[^.]+$/, '').replace(/[\\/?*\[\]:\u0000-\u001f]/g, '_').trim().replace(/^'+|'+$/g, '') || 'File';
  let name = base.slice(0, 31).replace(/'+$/, '');
  if (/^history$/i.test(name)) name += '_';
  for (let i = 2; used.has(name.toLowerCase()); i++) {
    const suffix = '_' + i;
    name = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(name.toLowerCase());
  return name;
}

function readText(bytes, file) {
  const encoding = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le'
    : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8';
  let text;
  try {
    text = new TextDecoder(encoding, {fatal: true}).decode(bytes);
  } catch {
    if (encoding !== 'utf-8' || !(/\.(csv|tsv|txt|dat)$/i.test(file.name) || file.type.startsWith('text/'))) return null;
    text = new TextDecoder('windows-874').decode(bytes);
  }
  return /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f]/.test(text) ? null : text;
}

function textRows(text, filename) {
  if (/\.(csv|tsv|dat|txt)$/i.test(filename)) {
    const parsed = Papa.parse(text, {delimitersToGuess: [',', '\t', ';', '|']});
    if (parsed.meta.delimiter && !parsed.errors.length && parsed.data.some(row => row.length > 1)
        && parsed.data.every(row => row.length <= 16384 && row.every(cell => cell.length <= 32767))) {
      return parsed.data;
    }
  }
  const rows = [];
  for (const line of text.split(/\r\n|\r|\n/)) {
    if (!line.length) rows.push(['']);
    for (let start = 0; start < line.length;) {
      let end = Math.min(start + 32766, line.length);
      if (end < line.length && /[\uD800-\uDBFF]/.test(line[end - 1])) end--;
      rows.push([line.slice(start, end)]);
      start = end;
    }
  }
  return rows;
}

function binaryRows(file, bytes) {
  const rows = [['Filename', file.name], ['MIME type', file.type], ['Size (bytes)', file.size], ['Base64 (เรียงตามแถว)']];
  // Each full chunk is divisible by three, so the encoded cells can be joined directly.
  for (let offset = 0; offset < bytes.length; offset += 24000) {
    rows.push([btoa(String.fromCharCode(...bytes.subarray(offset, offset + 24000)))]);
  }
  return rows;
}

function asWorkbook(sheet) {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Source');
  return XLSX.write(book, {type: 'array', bookType: 'xlsx'});
}

function workbookValues(sheet, date1904) {
  const values = {...sheet};
  for (const [address, cell] of Object.entries(values)) {
    if (address.startsWith('!')) continue;
    if (cell.f && cell.v == null) {
      delete values[address];
      continue;
    }
    const {f, F, ...value} = cell;
    if (date1904 && value.t === 'n' && value.z && XLSX.SSF.is_date(value.z)
        && !/^\s*\[(?:h+|m+|s+)\]/i.test(value.z)) value.v += 1462;
    values[address] = value;
  }
  return values;
}

async function prepare(file, name) {
  const bytes = await file.arrayBuffer();
  if (/\.(xlsx|xls|xlsm|xlsb|ods)$/i.test(file.name)) {
    let book;
    try {
      book = XLSX.read(bytes, {type: 'array', cellNF: true, cellStyles: true});
    } catch {
      // An unreadable workbook can still be included as raw data.
    }
    const sheet = book?.SheetNames[0];
    if (book?.Workbook && sheet) {
      const fallback = () => ({
        name, sheet: 'Source',
        bytes: asWorkbook(workbookValues(book.Sheets[sheet], book.Workbook.WBProps?.date1904))
      });
      if (/\.xlsx$/i.test(file.name) && book.bookType === 'xlsx') return {name, sheet, bytes, fallback};
      return {...fallback(), note: file.name + ' (ค่าและรูปแบบตัวเลข)'};
    }
    return binaryEntry(file, name, new Uint8Array(bytes));
  }
  const data = new Uint8Array(bytes);
  const text = readText(data, file);
  if (text !== null) {
    const rows = textRows(text, file.name);
    if (rows.length <= 1048576) {
      return {name, sheet: 'Source', bytes: asWorkbook(XLSX.utils.aoa_to_sheet(rows))};
    }
  }
  return binaryEntry(file, name, data);
}

function binaryEntry(file, name, bytes) {
  return {
    name, sheet: 'Source',
    bytes: asWorkbook(XLSX.utils.aoa_to_sheet(binaryRows(file, bytes))),
    note: file.name + ' (Base64)'
  };
}

$('files').onchange = event => {
  const selection = Array.from(event.target.files);
  event.target.value = '';
  addFiles(selection);
};
const drop = $('drop');
drop.ondragover = event => {
  if (!event.dataTransfer.types.includes('Files')) return;
  event.preventDefault();
  event.dataTransfer.dropEffect = busy ? 'none' : 'copy';
  if (!busy) drop.style.background = 'var(--field)';
};
drop.ondragleave = event => {
  if (!drop.contains(event.relatedTarget)) drop.style.background = '';
};
drop.ondrop = event => {
  event.preventDefault();
  drop.style.background = '';
  addFiles(Array.from(event.dataTransfer.files));
};
$('output-name').oninput = invalidate;

$('run').onclick = async () => {
  const output = $('output-name').value.trim().replace(/\.xlsx$/i, '').trim();
  if (!output) {
    status('ระบุชื่อไฟล์ Output ก่อน');
    $('output-name').focus();
    return;
  }
  lock(true);
  invalidate();
  try {
    const used = new Set();
    const entries = [];
    const notes = [];
    for (const file of files) {
      status('กำลังอ่าน ' + file.name);
      const entry = await prepare(file, sheetName(file.name, used));
      entries.push(entry);
      if (entry.note) notes.push(entry.note);
    }
    let answer;
    try {
      answer = await StatementMerge.merge(entries, status);
    } catch (error) {
      if (!entries.some(entry => entry.fallback)) throw error;
      answer = await StatementMerge.merge(entries.map(entry => entry.fallback ? entry.fallback() : entry), status);
      notes.push('ใช้ค่าจากชีตแรกของ XLSX เนื่องจากรวมรูปแบบต้นฉบับไม่ได้');
    }
    const link = $('download');
    downloadUrl = URL.createObjectURL(new Blob([answer.blob], {type: MIME}));
    link.href = downloadUrl;
    link.download = output.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_') + '.xlsx';
    link.hidden = false;
    link.click();
    status([`รวมเสร็จแล้ว ${entries.length} ชีต`, ...notes, ...answer.warnings].join(' · '));
  } catch (error) {
    status(error.message);
  } finally {
    lock(false);
  }
};
