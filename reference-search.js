'use strict';

const $ = id => document.getElementById(id);
const PAGE_SIZE = 30;
const SUPPORTED = /\.(xlsx|xls|csv)$/i;
const METADATA = ['Reference', 'ชื่อไฟล์', 'ชีต', 'เลขแถว'];
const files = [];
let worker = null;
let busy = false;
let exportPending = false;
let page = 0;
let count = 0;
let rows = [];
let columns = [];
let visible = new Set();

function element(tag, text) {
  const node = document.createElement(tag);
  node.textContent = text;
  return node;
}

function status(text, error = false) {
  $('reference-status').textContent = text;
  $('reference-status').classList.toggle('error', error);
}

function lock(active) {
  busy = active;
  for (const id of ['references', 'reference-files', 'reference-folder', 'sheet-scope']) $(id).disabled = active;
  $('search').disabled = active || !files.length;
  $('clear-files').disabled = active || !files.length;
  $('cancel-search').hidden = !active;
}

function reset() {
  worker?.terminate();
  worker = null;
  exportPending = false;
  $('search-results').hidden = true;
  $('export-references').disabled = false;
}

function showFiles() {
  $('file-count').textContent = files.length ? `เลือกแล้ว ${files.length} ไฟล์` : 'ยังไม่ได้เลือกไฟล์';
  $('file-list').replaceChildren(...files.map(file => element('li', file.webkitRelativePath || file.name)));
  lock(false);
}

function addFiles(input) {
  const selection = Array.from(input.files);
  input.value = '';
  const supported = selection.filter(file => SUPPORTED.test(file.name));
  if (supported.length) {
    reset();
    files.push(...supported);
    showFiles();
  }
  const skipped = selection.length - supported.length;
  status(skipped ? `ข้าม ${skipped} ไฟล์ที่ไม่ได้เป็น .xlsx, .xls หรือ .csv` : '');
}

function renderTable() {
  const table = document.createElement('table');
  const indices = columns.map((_, i) => i).filter(i => visible.has(i));
  const header = table.createTHead().insertRow();
  for (const label of [...METADATA, ...indices.map(i => columns[i])]) {
    const th = element('th', label);
    th.scope = 'col';
    header.append(th);
  }
  const body = table.createTBody();
  for (const row of rows) {
    const tr = body.insertRow();
    for (const value of [row.matched.join(' '), row.filename, row.sheet, row.row, ...indices.map(i => row.cells[i] ?? '')]) {
      tr.insertCell().textContent = value;
    }
  }
  $('reference-table').replaceChildren(table);
  $('results-page').textContent = `หน้า ${page + 1} / ${Math.ceil(count / PAGE_SIZE)}`;
  $('previous-results').disabled = page === 0;
  $('next-results').disabled = (page + 1) * PAGE_SIZE >= count;
}

function renderColumns() {
  const items = columns.map((name, i) => {
    const input = document.createElement('input');
    input.type = 'checkbox';
    input.checked = visible.has(i);
    input.onchange = () => {
      if (input.checked) visible.add(i);
      else visible.delete(i);
      renderTable();
    };
    const label = document.createElement('label');
    label.append(input, ' ' + name);
    return label;
  });
  $('reference-columns').replaceChildren(...items);
}

function download(bytes) {
  const url = URL.createObjectURL(new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  }));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'reference_matches.xlsx';
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function receive({data}) {
  switch (data.type) {
    case 'progress':
      status(data.text);
      break;
    case 'results':
      ({count, rows, columns} = data);
      page = 0;
      visible = new Set(columns.keys());
      $('match-count').textContent = `พบ ${count} แถว`;
      $('missing-references').textContent = data.missing.length
        ? 'Reference ที่ไม่พบ · ' + data.missing.join(' ')
        : 'พบครบทุก Reference';
      $('matched-rows').hidden = !count;
      $('search-results').hidden = false;
      if (count) {
        renderColumns();
        renderTable();
      }
      lock(false);
      status('ค้นหาเสร็จแล้ว');
      break;
    case 'rows':
      ({page, rows} = data);
      renderTable();
      break;
    case 'exported':
      download(data.bytes);
      exportPending = false;
      $('export-references').disabled = false;
      status(`Export ${count} แถวแล้ว`);
      break;
    case 'error':
      if (!exportPending) reset();
      exportPending = false;
      $('export-references').disabled = false;
      lock(false);
      status(data.error, true);
      break;
  }
}

function startSearch() {
  const references = $('references').value.trim().split(/\s+/u).filter(Boolean);
  if (!references.length) {
    status('กรอก Reference ที่ต้องการค้นหา', true);
    $('references').focus();
    return;
  }
  if (busy || !files.length) return;
  reset();
  lock(true);
  status('กำลังเตรียมไฟล์');
  try {
    worker = new Worker('reference-worker.js');
    worker.onmessage = receive;
    worker.onerror = () => {
      reset();
      lock(false);
      status('ค้นหาไม่สำเร็จ กรุณาลองแบ่งไฟล์เป็นชุดเล็กลงแล้วค้นหาใหม่', true);
    };
    const sources = files.map(file => ({file, filename: file.webkitRelativePath || file.name}));
    worker.postMessage({action: 'search', files: sources, references, allSheets: $('sheet-scope').value === 'all'});
  } catch (error) {
    reset();
    lock(false);
    status(error.message, true);
  }
}

for (const id of ['reference-files', 'reference-folder']) $(id).onchange = event => addFiles(event.target);
$('references').oninput = reset;
$('sheet-scope').onchange = reset;
$('search').onclick = startSearch;
$('clear-files').onclick = () => {
  files.length = 0;
  reset();
  showFiles();
  status('');
};
$('cancel-search').onclick = () => {
  reset();
  lock(false);
  status('ยกเลิกการค้นหาแล้ว');
};
$('previous-results').onclick = () => worker.postMessage({action: 'page', page: page - 1});
$('next-results').onclick = () => worker.postMessage({action: 'page', page: page + 1});
for (const [id, all] of [['all-columns', true], ['no-columns', false]]) {
  $(id).onclick = () => {
    visible = new Set(all ? columns.keys() : []);
    renderColumns();
    renderTable();
  };
}
$('export-references').onclick = () => {
  exportPending = true;
  $('export-references').disabled = true;
  status('กำลังสร้างไฟล์ Excel');
  worker.postMessage({action: 'export', columns: columns.map((_, i) => i).filter(i => visible.has(i))});
};
lock(false);
