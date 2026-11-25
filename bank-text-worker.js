'use strict';
importScripts('vendor/xlsx.full.min.js','csv-numbers.js','reconcile-core.js?v=ktc-types-1','bank-text-core.js?v=1');
let records=[];
function numeric(value){const cell=csvNumberCell(value);if(!cell||Math.abs(cell.v)>=1e15)return null;const a=ReconcileCore.accumulator(),b=ReconcileCore.accumulator();ReconcileCore.add(a,value);ReconcileCore.add(b,cell.v);return ReconcileCore.amount(a)===ReconcileCore.amount(b)?{...cell,z:'#,##0.'+'0'.repeat(Math.max(2,value.split('.')[1]?.length||0))}:null;}
function decode(bytes,encoding){if(encoding!=='auto')return new TextDecoder(encoding,{fatal:true}).decode(bytes);if(bytes[0]===255&&bytes[1]===254)return new TextDecoder('utf-16le',{fatal:true}).decode(bytes);if(bytes[0]===254&&bytes[1]===255)return new TextDecoder('utf-16be',{fatal:true}).decode(bytes);try{return new TextDecoder('utf-8',{fatal:true}).decode(bytes);}catch{return new TextDecoder('windows-874',{fatal:true}).decode(bytes);}}
onmessage=async({data})=>{try{let result;if(data.action==='read'){
 records=[];let index=0;for(const entry of data.entries){postMessage({type:'progress',text:`กำลังอ่าน ${++index}/${data.entries.length}: ${entry.file.name}`});let rows;try{const text=decode(new Uint8Array(await entry.file.arrayBuffer()),entry.encoding);if(text.includes('\0')||text.includes('\uFFFD'))throw Error('อ่าน encoding ไม่ตรง หรือเป็นไฟล์ที่ไม่ใช่ข้อความ');rows=BankTextCore.parse(text,entry.file.name);}catch(e){rows=[{file:entry.file.name,number:1,reportId:'',reportDate:null,reportingFor:'',currency:'',metrics:{},audit:[],errors:[e.message],notes:[]}];}
 for(const row of rows){for(const field of Object.keys(BankTextCore.labels))if(row.metrics[field]?.value&&!numeric(row.metrics[field].value))row.errors.push(BankTextCore.labels[field]+': ตัวเลขเกินความแม่นยำ Excel จึงเว้นว่าง');if(!row.errors.length){const total=ReconcileCore.accumulator();for(const field of ['interchange','fee','visa'])ReconcileCore.add(total,row.metrics[field].value);const net=ReconcileCore.accumulator();ReconcileCore.add(net,row.metrics.total.value);if(ReconcileCore.amount(total)!==ReconcileCore.amount(net))row.notes.push('Interchange + Fee + Visa charges ไม่เท่ากับ Net settlement โปรดตรวจบรรทัดต้นทาง');}row.id=records.length;records.push(row);if(records.length>10000)throw Error('เกิน 10,000 รายงาน กรุณาแบ่งไฟล์นำเข้า');}await new Promise(r=>setTimeout(r,0));}
 result=records;
 }else if(data.action==='export'){
 const ids=new Set(data.ids),chosen=records.filter(r=>ids.has(r.id));if(!chosen.length)throw Error('เลือกอย่างน้อย 1 รายงาน');
 const summary=[['Source File','Report date','Reporting for','Settlement currency','Total interchange value','Total fee','Visa charges','Total','Remark']];
 const audit=[['Source File','Report no.','Report ID','Report date','Reporting for','Currency','Field','Line','Source line','Signed total']];
 for(const r of chosen){
  const day=r.reportDate?ReconcileCore.showDate(r.reportDate):null;
  const totals=['interchange','fee','visa','total'].map(key=>{
   const value=r.metrics[key]?.value;
   return value?numeric(value):null;
  });
  summary.push([r.file,day,r.reportingFor||null,r.currency||null,...totals,r.errors.join(' · ')||null]);
  for(const a of r.audit)audit.push([r.file,r.number,r.reportId,ReconcileCore.showDate(r.reportDate),r.reportingFor,r.currency,a.label,a.line,a.raw,a.value?numeric(a.value):a.error||'']);
 }
 const book=XLSX.utils.book_new(),sheet=XLSX.utils.aoa_to_sheet(summary);
 sheet['!cols']=[{wch:45},{wch:18},{wch:38},{wch:22},...Array.from({length:4},()=>({wch:26})),{wch:65}];
 sheet['!autofilter']={ref:sheet['!ref']};
 XLSX.utils.book_append_sheet(book,sheet,'Summary');
 XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(audit),'Source lines');
 result={bytes:XLSX.write(book,{type:'array',bookType:'xlsx',compression:true}),count:chosen.length};
 }else throw Error('ไม่รู้จักคำสั่ง');postMessage({type:'done',id:data.id,result});}catch(e){postMessage({type:'error',id:data.id,error:e.message});}};
