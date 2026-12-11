import {display} from './workbook.js';
const node=(tag,text,cls)=>{const el=document.createElement(tag);if(text!==undefined)el.textContent=text;if(cls)el.className=cls;return el;};
const branch=v=>v!==null&&typeof v==='object';
const entries=v=>branch(v)?Object.entries(v):[];
const literal=v=>JSON.stringify(v)??'null';
const kind=v=>Array.isArray(v)?'Array':v===null?'Null':typeof v==='object'?'Object':typeof v;
function tree(label,value,depth=0){
 if(!branch(value))return node('div',`${label}: ${literal(value)}`,'tree-leaf');
 const group=node('details');group.open=depth<2;
 group.append(node('summary',`${label} · ${kind(value)} (${entries(value).length})`));
 const children=node('div',undefined,'tree-children');
 for(const [key,child] of entries(value))children.append(tree(Array.isArray(value)?`[${key}]`:key,child,depth+1));
 group.append(children);return group;
}
function graph(label,value,depth=0){
 const item=node('li');const badge=node('div',undefined,'graph-node');
 badge.append(node('strong',label),node('span',branch(value)?kind(value)+(depth===2?' · more in Tree':''):literal(value)));item.append(badge);
 if(depth<2&&entries(value).length){const links=node('ul');for(const [key,child] of entries(value).slice(0,5))links.append(graph(Array.isArray(value)?`[${key}]`:key,child,depth+1));if(entries(value).length>5)links.append(node('li','More in Tree','graph-more'));item.append(links);}
 return item;
}
const cell=(row,key)=>Object.hasOwn(row,key)?display(row[key]).slice(0,240):'';
export function renderViewer(target,mode,{columns,rows,source}){
 target.replaceChildren();
 if(mode==='code'){target.append(node('pre',JSON.stringify(source,null,2),'json-code'));return;}
 if(mode==='tree'){const wrap=node('div',undefined,'json-tree');wrap.append(tree('Root',source));target.append(wrap);return;}
 if(mode==='graph'){const wrap=node('ul',undefined,'json-graph');wrap.append(graph('Root',source));target.append(wrap);return;}
 if(mode==='grid'){
  const grid=node('div',undefined,'json-grid');
  rows.forEach((r,i)=>{const card=node('article');card.append(node('h3',`Row ${i+1}`));const list=node('dl');columns.forEach(c=>list.append(node('dt',c),node('dd',cell(r,c)||'—')));card.append(list);grid.append(card);});target.append(grid);return;
 }
 const table=node('table');const head=table.createTHead().insertRow();
 columns.forEach(c=>{const th=node('th',c);th.scope='col';head.append(th);});
 const body=table.createTBody();rows.forEach(r=>{const tr=body.insertRow();columns.forEach(c=>{const td=tr.insertCell();td.textContent=cell(r,c);});});target.append(table);
}
