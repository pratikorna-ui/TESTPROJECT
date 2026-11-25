'use strict';

importScripts('vendor/xlsx.full.min.js', 'vendor/papaparse.min.js');

const PAGE_SIZE = 30;
const METADATA = ['Reference', 'ชื่อไฟล์', 'ชีต', 'เลขแถว'];
let results = [];
let width = 0;

function decodeCSV(buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] === 255 && bytes[1] === 254) return new TextDecoder('utf-16le', {fatal: true}).decode(bytes);
  if (bytes[0] === 254 && bytes[1] === 255) return new TextDecoder('utf-16be', {fatal: true}).decode(bytes);
  try {
    return new TextDecoder('utf-8', {fatal: true}).decode(bytes);
  } catch {
    return new TextDecoder('windows-874').decode(bytes);
  }
}

function csvRows(buffer, visit) {
  const parsed = Papa.parse(decodeCSV(buffer), {
    delimitersToGuess: [',', ';', '\t', '|'],
    dynamicTyping: false
  });
  const error = parsed.errors.find(item => item.code !== 'UndetectableDelimiter');
  if (error) throw Error('CSV: ' + error.message);
  parsed.data.forEach((row, index) => visit('CSV', index + 1, row));
}

function excelRows(buffer, allSheets, visit) {
  const book = XLSX.read(buffer, {type: 'array'});
  if (!book.Workbook || !book.SheetNames.length) throw Error('อ่านสมุดงาน Excel ไม่ได้');
  const names = allSheets ? book.SheetNames : book.SheetNames.slice(0, 1);
  for (const name of names) {
    const rows = new Map();
    for (const [address, cell] of Object.entries(book.Sheets[name])) {
      if (address.startsWith('!') || cell.v == null || cell.t === 'z') continue;
      const {r, c} = XLSX.utils.decode_cell(address);
      if (!rows.has(r)) rows.set(r, []);
      rows.get(r)[c] = XLSX.utils.format_cell(cell);
    }
    for (const index of [...rows.keys()].sort((a, b) => a - b)) {
      visit(name, index + 1, rows.get(index));
    }
  }
}

async function search(files, references, allSheets) {
  results = [];
  width = 0;
  const found = new Set();
  const unique = new Map();
  for (const term of references) {
    const query = term.toLowerCase();
    if (!unique.has(query)) unique.set(query, term);
  }

  for (const [index, {file, filename}] of files.entries()) {
    postMessage({type: 'progress', text: `กำลังค้นหา ${index + 1}/${files.length} · ${filename}`});
    const visit = (sheet, row, cells) => {
      const text = cells.map(cell => cell.toLowerCase());
      const matched = [];
      for (const [query, term] of unique) {
        if (text.some(cell => cell.includes(query))) matched.push(term);
      }
      if (!matched.length) return;
      matched.forEach(term => found.add(term));
      width = Math.max(width, cells.length);
      results.push({matched, filename, sheet, row, cells});
    };
    try {
      const buffer = await file.arrayBuffer();
      if (/\.csv$/i.test(file.name)) csvRows(buffer, visit);
      else excelRows(buffer, allSheets, visit);
    } catch (error) {
      results = [];
      throw Error(filename + ' · ' + error.message);
    }
  }
  return {
    count: results.length,
    columns: Array.from({length: width}, (_, i) => XLSX.utils.encode_col(i)),
    missing: [...unique.values()].filter(term => !found.has(term)),
    rows: results.slice(0, PAGE_SIZE)
  };
}

function exportWorkbook(columns) {
  if (results.length >= 1048576 || METADATA.length + columns.length > 16384) {
    throw Error('ผลการค้นหาเกินขนาดชีต Excel กรุณาลดจำนวนไฟล์หรือคอลัมน์');
  }
  const header = [...METADATA, ...columns.map(i => XLSX.utils.encode_col(i))];
  const rows = results.map(({matched, filename, sheet, row, cells}) => [
    matched.join(' '), filename, sheet, row, ...columns.map(i => cells[i] ?? null)
  ]);
  if (rows.some(row => row.some(cell => typeof cell === 'string' && cell.length > 32767))) {
    throw Error('ข้อมูลบางช่องยาวเกินขีดจำกัด Excel 32,767 ตัวอักษร');
  }
  const sheet = XLSX.utils.aoa_to_sheet([header, ...rows]);
  sheet['!autofilter'] = {ref: sheet['!ref']};
  sheet['!cols'] = [{wch: 26}, {wch: 42}, {wch: 22}, {wch: 12}];
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Reference matches');
  return XLSX.write(book, {type: 'array', bookType: 'xlsx', compression: true});
}

self.onmessage = async ({data}) => {
  try {
    if (data.action === 'search') {
      postMessage({type: 'results', ...await search(data.files, data.references, data.allSheets)});
    } else if (data.action === 'page') {
      const start = data.page * PAGE_SIZE;
      postMessage({type: 'rows', page: data.page, rows: results.slice(start, start + PAGE_SIZE)});
    } else if (data.action === 'export') {
      const bytes = exportWorkbook(data.columns);
      postMessage({type: 'exported', bytes}, [bytes]);
    }
  } catch (error) {
    postMessage({type: 'error', error: error.message});
  }
};
