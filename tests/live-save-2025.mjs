import {rm} from 'node:fs/promises';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {resolve,join} from 'node:path';
import {mkdtempSync,statSync} from 'node:fs';
import {tmpdir} from 'node:os';
import assert from 'node:assert/strict';
const client=new Client({name:'save-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request=(name,args={})=>client.callTool({name,arguments:args});
async function call(name,args){const reply=await request(name,args);assert(!reply.isError,reply.content[0].text);return JSON.parse(reply.content[0].text).result}
const js=code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir=mkdtempSync(join(tmpdir(),'indesign-save-'));
const path=join(dir,'Правки.indd');
let id;
try {
 id=await js("const d=app.documents.add();d.insertLabel('revision','первый');return d.id");
 assert((await request('save_document')).isError);
 assert((await request('close_document',{saveOptions:'SAVE'})).isError);
 assert.equal(await js("return app.activeDocument.id"),id);
 await call('save_document',{filePath:path});assert(statSync(path).size>0);
 await js("app.activeDocument.insertLabel('revision','второй');return true");
 assert((await request('close_document')).isError);
 await call('save_document');
 await js("app.activeDocument.insertLabel('revision','отбросить');return true");
 await call('close_document',{saveOptions:'DISCARD'});id=null;
 id=(await call('open_document',{filePath:path})).documentId;
 assert.equal(await js("return app.activeDocument.extractLabel('revision')"),'второй');
 await js("app.activeDocument.insertLabel('revision','третий');return true");
 await call('close_document',{saveOptions:'SAVE'});id=null;
 id=(await call('open_document',{filePath:path})).documentId;
 assert.equal(await js("return app.activeDocument.extractLabel('revision')"),'третий');
 await call('close_document');id=null;
 console.log('Verified first save, save in place, ASK, DISCARD and SAVE by reopening the INDD.');
}finally{
 try{if(id)await js('const d=app.documents.itemByID('+id+');if(d.isValid) await d.close(require("indesign").SaveOptions.NO);return true')}
 finally{await client.close();try{await rm(dir,{recursive:true,maxRetries:3,retryDelay:120})}catch(e){console.error(e.message)}}
}
