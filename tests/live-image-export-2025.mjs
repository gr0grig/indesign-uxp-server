import {execFileSync} from 'node:child_process';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {resolve,join} from 'node:path';
import {mkdtempSync,statSync,rmSync} from 'node:fs';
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
 id=await js("return app.documents.add().id"); await js("const d=app.activeDocument;d.documentPreferences.facingPages=false;d.documentPreferences.pageWidth='4 in';d.documentPreferences.pageHeight='3 in';d.pages.add();d.sections.item(0).continueNumbering=false;d.sections.item(0).pageNumberStart=7;d.pages.item(1).rectangles.add({geometricBounds:['0 pt','0 pt','216 pt','288 pt'],fillColor:d.swatches.itemByName('Black')});return d.id");
 for(const format of ['PNG','JPEG','TIFF']) {
 const r=await call('export_images',{outputPath:dir,pages:'1-2',format,resolution:100});
 assert.equal(r.files.length,2);
 for(const [index,file] of r.files.entries()){
 const meta=JSON.parse(execFileSync('python',['-c','from PIL import Image;import sys,json;im=Image.open(sys.argv[1]);print(json.dumps([im.format,im.size,im.convert("RGB").getpixel((100,50))]))',file],{encoding:'utf8'}));
 assert.equal(meta[0],format);assert.deepEqual(meta[1],[400,300]);
 assert(index===0?meta[2].every(v=>v>245):meta[2].every(v=>v<60),JSON.stringify(meta));
 }
 }
 assert((await request('export_images',{outputPath:dir,pages:'1,3'})).isError);
 console.log('Verified JPEG, PNG, TIFF: format, pixel dimensions and content of both numbered pages.');
}finally{
 try{if(id)await js('const d=app.documents.itemByID('+id+');if(d.isValid) d.close(require("indesign").SaveOptions.NO);return true')}
 finally{await client.close();try{rmSync(dir,{recursive:true,maxRetries:3,retryDelay:120})}catch(e){console.error(e.message)}}
}
