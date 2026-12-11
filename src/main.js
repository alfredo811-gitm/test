import './style.css';
import {parse,workbook,limit,display} from './workbook.js';
const $=id=>document.getElementById(id);
let mode='file', data, filename, pasted='', fileText='', fileError='', reading=false, revision=0, timer;
function render(message='',error=false){
 $('status').textContent=message;$('status').hidden=!message;$('status').classList.toggle('error',error);
 $('convert').disabled=!data;$('preview').hidden=!data;$('preview').replaceChildren();
 if(!data)return;
 const table=document.createElement('table'), columns=data.columns.slice(0,8);
 const head=table.createTHead().insertRow();
 columns.forEach(c=>{const th=document.createElement('th');th.scope='col';th.textContent=c;head.append(th);});
 const body=table.createTBody();
 data.rows.slice(0,4).forEach(r=>{const tr=body.insertRow();columns.forEach(c=>{tr.insertCell().textContent=Object.hasOwn(r,c)?display(r[c]):'';});});
 $('preview').append(table);
}
function validate(){
 clearTimeout(timer);data=null;
 if(mode==='file'&&(reading||fileError)){render(reading?'Reading file…':fileError,!reading);return;}
 const text=mode==='file'?fileText:pasted;
 if(!text.trim()){render(mode==='file'&&filename?'This file contains no JSON.':'',true);return;}
 try{data=parse(text);const {rows,columns}=data;render(`${rows.length.toLocaleString()} rows · ${columns.length.toLocaleString()} columns${rows.length>4||columns.length>8?' · Preview is limited':''}`);}catch(e){render(e.message,true);}
}
function switchMode(value){mode=value;for(const m of ['file','paste']){const on=m===mode;$(`${m}Tab`).classList.toggle('active',on);$(`${m}Tab`).setAttribute('aria-pressed',on);} $('drop').hidden=mode!=='file';$('paste').hidden=mode!=='paste';validate();}
async function load(file){
 if(!file)return;const ticket=++revision;filename=file.name;fileText='';fileError='';reading=false;
 $('fileTitle').textContent=filename;$('fileHint').textContent=`${(file.size/1024).toFixed(1)} KB`;$('browse').textContent='Replace file';
 if(!/\.json$/i.test(filename))fileError='Choose a file ending in .json.';
 else if(file.size>limit)fileError='JSON must be 10 MB or smaller.';
 else reading=true;
 switchMode('file');if(!reading)return;
 try{const text=await file.text();if(ticket===revision)fileText=text;}catch{if(ticket===revision)fileError='Could not read the file. Try choosing it again.';}
 if(ticket===revision){reading=false;if(mode==='file')validate();}
}
$('fileTab').onclick=()=>switchMode('file');$('pasteTab').onclick=()=>switchMode('paste');
$('browse').onclick=()=>$('file').click();$('file').onchange=e=>{load(e.target.files[0]);e.target.value='';};
const drop=$('drop');drop.ondragover=e=>{e.preventDefault();drop.classList.add('drag');};drop.ondragleave=()=>drop.classList.remove('drag');drop.ondrop=e=>{e.preventDefault();drop.classList.remove('drag');load(e.dataTransfer.files[0]);};
$('json').oninput=e=>{pasted=e.target.value;clearTimeout(timer);data=null;render();timer=setTimeout(validate,220);};
$('sample').onclick=()=>{pasted=JSON.stringify([{name:'Ada Lovelace',team:'Engineering',score:98},{name:'Grace Hopper',team:'Research',score:96},{name:'Katherine Johnson',team:'Analytics',score:100}],null,2);$('json').value=pasted;switchMode('paste');$('json').focus();};
$('convert').onclick=()=>{if(!data)return;try{const blob=new Blob([workbook(data)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=(mode==='file'?filename.replace(/\.json$/i,''):'converted')+'.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);}catch{render('Could not generate the workbook. Try a smaller JSON file.',true);}};
