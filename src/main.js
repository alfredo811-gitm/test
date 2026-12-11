import './style.css';
import {parse,workbook,limit} from './workbook.js';
import {renderViewer} from './viewer.js';
const $=id=>document.getElementById(id);
let mode='file', data, filename, pasted='', fileError='', reading=false, worker, filePreview, exporting=false, timer;
let view='table';
function showViewer(){
 $('viewer').hidden=!data;
 if(!data){$('preview').replaceChildren();return;}
 renderViewer($('preview'),view,{columns:data.columns.slice(0,8),rows:data.rows.slice(0,4),source:data.sourcePreview?data.sourcePreview():data.source});
}
$('viewModes').addEventListener('click',event=>{
 const button=event.target.closest('button[data-view]');if(!button)return;
 view=button.dataset.view;
 for(const b of $('viewModes').querySelectorAll('button'))b.setAttribute('aria-pressed',String(b===button));
 showViewer();
});
function render(message='',error=false){
 $('status').textContent=message;$('status').hidden=!message;$('status').classList.toggle('error',error);
 $('convert').disabled=!data||exporting;
 showViewer();
}
function validate(){
 clearTimeout(timer);data=null;
 if(mode==='file'&&(reading||fileError)){render(reading?'Reading file…':fileError,!reading);return;}
 if(mode==='file'){
  if(filePreview){data=filePreview.preview;render(summary(filePreview.rowCount,filePreview.columnCount));}else render();
  return;
 }
 const text=pasted;
 if(!text.trim()){render(mode==='file'&&filename?'This file contains no JSON.':'',true);return;}
 try{data=parse(text);const {rows,columns}=data;render(`${rows.length.toLocaleString()} rows · ${columns.length.toLocaleString()} columns${rows.length>4||columns.length>8?' · Preview is limited':''}`);}catch(e){render(e.message,true);}
}
function switchMode(value){mode=value;for(const m of ['file','paste']){const on=m===mode;$(`${m}Tab`).classList.toggle('active',on);$(`${m}Tab`).setAttribute('aria-pressed',on);} $('drop').hidden=mode!=='file';$('paste').hidden=mode!=='paste';validate();}
const summary=(rows,columns)=>`${rows.toLocaleString()} rows · ${columns.toLocaleString()} columns${rows>4||columns>8?' · Preview is limited':''}`;
function download(blob,name){const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=name+'.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000);}
function load(file){
 if(!file)return;
 worker?.terminate();worker=null;filePreview=null;exporting=false;filename=file.name;fileError='';reading=false;
 $('fileTitle').textContent=filename;$('fileHint').textContent=`${(file.size/1048576).toFixed(2)} MiB`;$('browse').textContent='Replace file';
 if(!/\.json$/i.test(filename))fileError='Choose a file ending in .json.';
 else if(file.size>limit)fileError='JSON must be 600 MiB or smaller.';
 else reading=true;
 switchMode('file');if(!reading)return;
 const fail=message=>{reading=false;exporting=false;fileError=message;if(mode==='file')validate();};
 try{
  worker=new Worker(new URL('./file-worker.js',import.meta.url),{type:'module'});
  worker.onerror=()=>fail('The browser could not process this file. Try splitting it into smaller files.');
  worker.onmessage=({data:result})=>{
   if(result.error){fail(result.error);return;}
   if(result.blob){exporting=false;download(result.blob,filename.replace(/\.json$/i,''));}
   else {reading=false;filePreview=result;}
   validate();
  };
  worker.postMessage({file});
 }catch{fail('Could not start file conversion. Try reloading the page.');}
}
$('fileTab').onclick=()=>switchMode('file');$('pasteTab').onclick=()=>switchMode('paste');
$('browse').onclick=()=>$('file').click();$('file').onchange=e=>{load(e.target.files[0]);e.target.value='';};
const drop=$('drop');drop.ondragover=e=>{e.preventDefault();drop.classList.add('drag');};drop.ondragleave=()=>drop.classList.remove('drag');drop.ondrop=e=>{e.preventDefault();drop.classList.remove('drag');load(e.dataTransfer.files[0]);};
$('json').oninput=e=>{pasted=e.target.value;clearTimeout(timer);data=null;render();timer=setTimeout(validate,220);};
$('sample').onclick=()=>{pasted=JSON.stringify([{name:'Ada Lovelace',team:'Engineering',score:98},{name:'Grace Hopper',team:'Research',score:96},{name:'Katherine Johnson',team:'Analytics',score:100}],null,2);$('json').value=pasted;switchMode('paste');$('json').focus();};
$('convert').onclick=()=>{
 if(!data||exporting)return;
 if(mode==='file'){exporting=true;render('Building your Excel workbook…');worker.postMessage({export:true});return;}
 try{download(workbook(data,true),'converted');}catch{render('Could not generate the workbook. Try a smaller JSON input.',true);}
};
