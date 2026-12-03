import {rm} from 'node:fs/promises';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {resolve,join} from 'node:path';
import {mkdtempSync,renameSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {execFileSync} from 'node:child_process';
import assert from 'node:assert/strict';
const c=new Client({name:'validation-test',version:'1'});
await c.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
async function call(n,a){const r=await c.callTool({name:n,arguments:a});if(r.isError)throw Error(r.content[0].text);return JSON.parse(r.content[0].text).result}
const js=code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir=mkdtempSync(join(tmpdir(),'validation-test-'));
let id;
try {
 id=await js("return app.documents.add().id");
 const png=join(dir,'image.png');
 execFileSync('python',['-c','from PIL import Image;import sys;Image.new("RGB",(20,20),(25,95,80)).save(sys.argv[1])',png]);
 await js("const d=app.activeDocument;const p=d.pages.item(0);const f=p.textFrames.add({geometricBounds:[10,10,40,120]});f.contents='Тест экспорта EPUB';f.texts.item(0).pointSize=14;const r=p.rectangles.add({geometricBounds:[50,10,80,40]});await r.place("+JSON.stringify(png)+");return true");

 assert.equal((await call('validate_document',{})).isValid,true);
 const path=join(dir,'fixture.indd');
 await js("const d=app.activeDocument;const f=d.pages.item(0).textFrames.item(0);f.contents='Переполнение '.repeat(2000);d.paragraphStyles.add({name:'Unused review'});await d.save("+JSON.stringify(path)+");return true");
 let result=await call('validate_document',{checkStyles:true});
 assert.equal(result.isValid,false);assert.equal(result.findings.filter(x=>x.kind==='overset').length,1);
 assert(result.styleReview.some(x=>x.name==='Unused review'));
 assert.equal((await call('validate_document',{checkOverset:false})).isValid,true);
 await js("await app.activeDocument.close(require('indesign').SaveOptions.NO);return true");id=null;
 const replacement=join(dir,'Замена #1.png');
 renameSync(png,replacement);
 const opened=await call('open_document',{filePath:path});id=opened.documentId;
 const [missing]=opened.linkIssues;
 assert.equal(missing.status,'LINK_MISSING');
 assert.equal(missing.page,'1');
 assert.equal(missing.filePath,png);

 result=await call('validate_document',{checkLinks:false,checkImages:true,checkOverset:false});
 assert(result.findings.some(x=>x.kind==='image' && x.status==='LINK_MISSING'),JSON.stringify(result));
 assert.equal((await call('validate_document',{checkLinks:false,checkImages:false,checkOverset:false})).isValid,true);
 const relink={documentId:id,linkId:missing.id,filePath:replacement};
 assert((await c.callTool({name:'relink_file',arguments:{...relink,filePath:png}})).isError);
 const fixed=await call('relink_file',relink);
 assert.equal(fixed.status,'NORMAL');
 await call('save_document',{});
 await call('close_document',{});id=null;
 const reopened=await call('open_document',{filePath:path});id=reopened.documentId;
 assert.deepEqual(reopened.linkIssues,[]);
 assert.equal(await js('return app.activeDocument.links.item(0).filePath'),replacement);
 console.log('Verified missing asset path, page, relink, and persisted replacement on reopen.');
}finally{try{if(id)await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true')}finally{await c.close();try{await rm(dir,{recursive:true,force:true,maxRetries:6,retryDelay:200})}catch(e){console.error('Cleanup:',e.message)}}}
