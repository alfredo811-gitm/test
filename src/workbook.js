import {zipSync,strToU8,Zip,ZipPassThrough} from 'fflate';
export const limit=600*1024*1024;
export function parse(text){
 if(new Blob([text]).size>limit) throw Error('JSON must be 600 MiB or smaller.');
 let data;try{data=JSON.parse(text.replace(/^\uFEFF/,''));}catch{throw Error('Invalid JSON. Check the syntax and try again.');}
 return normalize(Array.isArray(data)?data:[data],Array.isArray(data));
}
function normalize(values,isArray=true){
 const rows=values.map(v=>v!==null&&typeof v==='object'&&!Array.isArray(v)?v:{value:v});
 const keys=new Set();
 for(const row of rows) for(const key of Object.keys(row))keys.add(key);
 const columns=[...keys];
 if(!columns.length)throw Error('No data to export. Add at least one value.');
 if(rows.length>1048575||columns.length>16384)throw Error('This data exceeds Excel’s row or column limit.');
 for(const row of rows) for(const v of Object.values(row)){
  if(typeof v==='number'&&!Number.isFinite(v))throw Error('A number exceeds the supported numeric range.');
  if(display(v).length>32767)throw Error('A value exceeds Excel’s 32,767-character cell limit.');
 }
 if(columns.some(c=>c.length>32767))throw Error("A header exceeds Excel’s cell limit.");
 return {rows,columns,sourcePreview:()=>isArray?values.slice(0,4).map(v=>bounded(v)):bounded(values[0])};
}
// Limit preview complexity without changing what gets exported.
function bounded(value,depth=0){
 if(typeof value==='string')return value.length>240?value.slice(0,240)+'…':value;
 if(value===null||typeof value!=='object')return value;
 if(depth===4)return Array.isArray(value)?'[Array…]':'{Object…}';
 if(Array.isArray(value))return value.slice(0,6).map(v=>bounded(v,depth+1));
 const entries=[];
 for(const key in value){if(Object.hasOwn(value,key))entries.push([key,bounded(value[key],depth+1)]);if(entries.length===8)break;}
 return Object.fromEntries(entries);
}
// Decode large top-level arrays incrementally to avoid browser string-size limits.
export async function parseFile(file){
 if(file.size>limit)throw Error('JSON must be 600 MiB or smaller.');
 if(file.size<=64*1024*1024)return parse(await file.text());
 const values=[];
 let started=false, array=false, ended=false, quoted=false, escaped=false, depth=0, pending='';
 const invalid=()=>Error('Invalid JSON. Check the syntax and try again.');
 function push(last){
  if(last&&!pending.trim()&&!values.length)return;
  try{values.push(JSON.parse(pending));}catch{throw invalid();}
  pending='';
 }
 const reader=file.stream().pipeThrough(new TextDecoderStream()).getReader();
 try{
  while(true){
   const {value:chunk,done}=await reader.read();if(done)break;
   let start=0;
   for(let i=0;i<chunk.length;i++){
    const c=chunk[i];
    if(!started){
     if(/[ \t\r\n]/.test(c)){start=i+1;continue;}
     started=true;array=c==='[';
     if(array){start=i+1;continue;}
    }
    if(!array)break;
    if(ended){if(!/[ \t\r\n]/.test(c))throw invalid();start=i+1;continue;}
    if(quoted){if(escaped)escaped=false;else if(c==='\\')escaped=true;else if(c==='"')quoted=false;continue;}
    if(c==='"')quoted=true;
    else if(depth===0&&(c===','||c===']')){
     pending+=chunk.slice(start,i);push(c===']');start=i+1;ended=c===']';
     if(values.length>1048575)throw Error('This data exceeds Excel’s row limit.');
    }else if(c==='{'||c==='[')depth++;
    else if(c==='}'||c===']')depth--;
   }
   pending+=chunk.slice(start);
  }
 }finally{await reader.cancel();}
 if(!array)return parse(pending);
 if(!ended)throw invalid();
 return normalize(values);
}
export const display=v=>v==null?'':typeof v==='object'?JSON.stringify(v):String(v);
const escape=s=>s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu,'�').replace(/[&<>\r]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\r':'&#13;'}[c]));
function letter(i){let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;}
export function workbook({rows,columns}, asBlob=false){
 const ns='http://schemas.openxmlformats.org';
 const cell=(v,ref)=>typeof v==='number'?`<c r="${ref}"><v>${v}</v></c>`:typeof v==='boolean'?`<c r="${ref}" t="b"><v>${+v}</v></c>`:`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escape(display(v))}</t></is></c>`;
 const letters=columns.map((_,i)=>letter(i));
 const header=`<row r="1">${columns.map((c,i)=>cell(c,letters[i]+1)).join('')}</row>`;
 const indexes=new Map(columns.map((c,i)=>[c,i]));
 const rowXml=(row,i)=>{const n=i+2;return `<row r="${n}">${Object.keys(row).sort((a,b)=>indexes.get(a)-indexes.get(b)).filter(k=>row[k]!=null).map(k=>cell(row[k],letters[indexes.get(k)]+n)).join('')}</row>`;};
 const rels=(type,target)=>`<Relationships xmlns="${ns}/package/2006/relationships"><Relationship Id="rId1" Type="${ns}/officeDocument/2006/relationships/${type}" Target="${target}"/></Relationships>`;
 const files={
 '[Content_Types].xml':`<Types xmlns="${ns}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
 '_rels/.rels':rels('officeDocument','xl/workbook.xml'),
 'xl/_rels/workbook.xml.rels':rels('worksheet','worksheets/sheet1.xml'),
 'xl/workbook.xml':`<workbook xmlns="${ns}/spreadsheetml/2006/main" xmlns:r="${ns}/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`};
 const start=`<worksheet xmlns="${ns}/spreadsheetml/2006/main"><sheetData>`;
 const end='</sheetData></worksheet>';
 const path='xl/worksheets/sheet1.xml';
 if(asBlob){
  const chunks=[];
  const zip=new Zip((error,chunk)=>{if(error)throw error;chunks.push(chunk);});
  for(const [name,xml] of Object.entries(files)){
   const entry=new ZipPassThrough(name);zip.add(entry);entry.push(strToU8(xml),true);
  }
  const sheet=new ZipPassThrough(path);zip.add(sheet);
  let batch=start+header;
  rows.forEach((row,i)=>{batch+=rowXml(row,i);if(batch.length>=262144){sheet.push(strToU8(batch));batch='';}});
  sheet.push(strToU8(batch+end),true);zip.end();
  return new Blob(chunks,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
 }
 files[path]=start+header+rows.map(rowXml).join('')+end;
 return zipSync(Object.fromEntries(Object.entries(files).map(([k,v])=>[k,strToU8(v)])));
}
