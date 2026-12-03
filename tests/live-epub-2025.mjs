import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {resolve,join} from 'node:path';
import {mkdtempSync,writeFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {execFileSync} from 'node:child_process';
import assert from 'node:assert/strict';
const c=new Client({name:'epub-test',version:'1'});
await c.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
async function call(n,a){const r=await c.callTool({name:n,arguments:a});if(r.isError)throw Error(r.content[0].text);return JSON.parse(r.content[0].text).result}
const js=code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir=mkdtempSync(join(tmpdir(),'epub-test-'));
let id;
try {
 id=await js("return app.documents.add().id");
 const png=join(dir,'image.png');
 execFileSync('python',['-c','from PIL import Image;import sys;Image.new("RGB",(20,20),(25,95,80)).save(sys.argv[1])',png]);
 await js("const d=app.activeDocument;const p=d.pages.item(0);const f=p.textFrames.add({geometricBounds:[10,10,40,120]});f.contents='Тест экспорта EPUB';f.texts.item(0).pointSize=14;const r=p.rectangles.add({geometricBounds:[50,10,80,40]});await r.place("+JSON.stringify(png)+");return true");
 for(const [includeImages,includeStyles] of [[true,true],[false,false],[false,true],[true,false]]){
 const filePath=join(dir,'тест.epub');
 await call('export_epub',{filePath,includeImages,includeStyles});
 const check=JSON.parse(execFileSync('python',['-X','utf8','-c',`import sys,json,zipfile,xml.etree.ElementTree as E,posixpath
with zipfile.ZipFile(sys.argv[1]) as z:
 assert z.testzip() is None
 container=E.fromstring(z.read('META-INF/container.xml'))
 path=container.find('.//{*}rootfile').attrib['full-path']
 opf=E.fromstring(z.read(path))
 items=opf.findall('.//{*}manifest/{*}item')
 def has(prefix): return any(i.attrib['media-type'].startswith(prefix) for i in items)
 text=''.join(''.join(E.fromstring(z.read(posixpath.join(posixpath.dirname(path),i.attrib['href']))).itertext()) for i in items if i.attrib['media-type']=='application/xhtml+xml')
 print(json.dumps([has('image/'),has('text/css'),'Тест экспорта EPUB' in text]))
`,filePath],{encoding:'utf8'}));
 assert.deepEqual(check,[includeImages,includeStyles,true]);
 assert.deepEqual(await js('return [app.activeDocument.id,app.activeDocument.allGraphics.length,app.activeDocument.saved]'),[id,1,false]);
 console.log('Verified EPUB',includeImages,includeStyles);
 }
}finally{try{if(id)await js('app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true')}finally{await c.close();rmSync(dir,{recursive:true,force:true,maxRetries:8,retryDelay:150})}}
