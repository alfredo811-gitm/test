import {parseFile,workbook,display} from './workbook.js';
let data;
self.onmessage=async ({data:message})=>{
 try{
  if(message.file){
   data=await parseFile(message.file);
   const columns=data.columns.slice(0,8);
   const rows=data.rows.slice(0,4).map(row=>Object.fromEntries(columns.filter(c=>Object.hasOwn(row,c)).map(c=>[c,display(row[c]).slice(0,240)])));
   self.postMessage({preview:{columns,rows,source:data.sourcePreview()},rowCount:data.rows.length,columnCount:data.columns.length});
  }else if(data){self.postMessage({blob:workbook(data,true)});}
 }catch(error){self.postMessage({error:error.message});}
};
