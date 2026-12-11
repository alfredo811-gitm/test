import {zipSync,strToU8} from 'fflate';
export const limit=10*1024*1024;
export function parse(text){
 if(new Blob([text]).size>limit) throw Error('JSON must be 10 MB or smaller.');
 let data;try{data=JSON.parse(text.replace(/^\uFEFF/,''));}catch{throw Error('Invalid JSON. Check the syntax and try again.');}
 const rows=(Array.isArray(data)?data:[data]).map(v=>v!==null&&typeof v==='object'&&!Array.isArray(v)?v:{value:v});
 const columns=[...new Set(rows.flatMap(Object.keys))];
 if(!columns.length)throw Error('No data to export. Add at least one value.');
 if(rows.length>1048575||columns.length>16384)throw Error('This data exceeds Excel’s row or column limit.');
 for(const row of [...rows,Object.fromEntries(columns.map(c=>[c,c]))]) for(const v of Object.values(row)){
  if(typeof v==='number'&&!Number.isFinite(v))throw Error('A number exceeds the supported numeric range.');
  if(display(v).length>32767)throw Error('A value exceeds Excel’s 32,767-character cell limit.');
 }
 return {rows,columns};
}
export const display=v=>v==null?'':typeof v==='object'?JSON.stringify(v):String(v);
const escape=s=>s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu,'�').replace(/[&<>\r]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\r':'&#13;'}[c]));
function letter(i){let s='';for(i++;i;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;}
export function workbook({rows,columns}){
 const ns='http://schemas.openxmlformats.org';
 const cell=(v,ref)=>typeof v==='number'?`<c r="${ref}"><v>${v}</v></c>`:typeof v==='boolean'?`<c r="${ref}" t="b"><v>${+v}</v></c>`:`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escape(display(v))}</t></is></c>`;
 const letters=columns.map((_,i)=>letter(i));
 const sheet=[`<row r="1">${columns.map((c,i)=>cell(c,letters[i]+1)).join('')}</row>`];
 const indexes=new Map(columns.map((c,i)=>[c,i]));
 rows.forEach((row,i)=>{const n=i+2;sheet.push(`<row r="${n}">${Object.keys(row).sort((a,b)=>indexes.get(a)-indexes.get(b)).filter(k=>row[k]!=null).map(k=>cell(row[k],letters[indexes.get(k)]+n)).join('')}</row>`);});
 const rels=(type,target)=>`<Relationships xmlns="${ns}/package/2006/relationships"><Relationship Id="rId1" Type="${ns}/officeDocument/2006/relationships/${type}" Target="${target}"/></Relationships>`;
 const files={
 '[Content_Types].xml':`<Types xmlns="${ns}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
 '_rels/.rels':rels('officeDocument','xl/workbook.xml'),
 'xl/_rels/workbook.xml.rels':rels('worksheet','worksheets/sheet1.xml'),
 'xl/workbook.xml':`<workbook xmlns="${ns}/spreadsheetml/2006/main" xmlns:r="${ns}/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
 'xl/worksheets/sheet1.xml':`<worksheet xmlns="${ns}/spreadsheetml/2006/main"><sheetData>${sheet.join('')}</sheetData></worksheet>`};
 return zipSync(Object.fromEntries(Object.entries(files).map(([k,v])=>[k,strToU8(v)])));
}
