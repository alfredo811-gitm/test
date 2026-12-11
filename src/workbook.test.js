import test from 'node:test';
import assert from 'node:assert/strict';
import {unzipSync,strFromU8} from 'fflate';
import {parse,workbook} from './workbook.js';
test('combines keys and supports non-object values',()=>{
 assert.deepEqual(parse('[{"a":1},{"b":true},null,[]]').columns,['a','b','value']);
 assert.deepEqual(parse('42').rows,[{value:42}]);
});
test('rejects invalid and empty input',()=>{
 assert.throws(()=>parse('{'),/Invalid JSON/);
 assert.throws(()=>parse('[]'),/No data/);
 assert.throws(()=>parse(JSON.stringify('x'.repeat(32768))),/cell limit/);
});
test('exports typed cells and keeps formula-like strings as text',()=>{
 const files=unzipSync(workbook(parse('[{"a":1,"b":true,"c":"=1+1<&🙂","d":{"x":2}},{"b":false}]')));
 const xml=strFromU8(files['xl/worksheets/sheet1.xml']);
 assert.match(xml,/<c r="A2"><v>1<\/v>/);
 assert.match(xml,/<c r="B3" t="b"><v>0<\/v>/);
 assert.match(xml,/<c r="C2" t="inlineStr">.*=1\+1&lt;&amp;🙂/);
 assert.match(xml,/\{"x":2\}/);
 assert.ok(files['[Content_Types].xml']);
});
test('reads a large top-level array in chunks and exports a valid ZIP blob',async()=>{
 const {parseFile}=await import('./workbook.js');
 const padding=' '.repeat(1024*1024);
 const file=new Blob(['[',...Array(65).fill(padding),'{"name":"Ada"},{"name":"Grace"}]']);
 const data=await parseFile(file);
 assert.deepEqual(data.rows,[{name:'Ada'},{name:'Grace'}]);
 const zip=unzipSync(new Uint8Array(await workbook(data,true).arrayBuffer()));
 assert.match(strFromU8(zip['xl/worksheets/sheet1.xml']),/Grace/);
});
test('viewer sample preserves nesting and does not alter export data',()=>{
 const input=Array.from({length:6},()=>({nested:{label:'x'.repeat(300)}}));
 const data=parse(JSON.stringify(input));
 const preview=data.sourcePreview();
 assert.equal(preview.length,4);
 assert.ok(preview[0].nested.label.endsWith('…'));
 assert.equal(data.rows[0].nested.label.length,300);
 assert.equal(data.rows.length,6);
});
