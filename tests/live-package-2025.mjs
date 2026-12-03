import assert from 'node:assert/strict';
import {mkdtemp,rm,copyFile,mkdir,readFile,writeFile,rename,readdir} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {dirname,join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'print-package-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-package-test-'));
let id;
try {
    const source=join(dir,'Оригинал.indd'),asset=join(dir,'Источник.png');
    await copyFile(resolve('../preview.png'),asset);
    id=await js('return app.documents.add().id');
    await call('place_image',{filePath:asset,x:12,y:15,width:60,height:40});
    await call('create_text_frame',{content:'Original',x:10,y:65,width:70,height:25,fontName:'Arial\tRegular'});
    await call('save_document',{filePath:source});
    await call('edit_text_frame',{frameIndex:0,content:'Unsaved proof revision'});
    const orig=()=>js('const d=app.documents.itemByID('+id+');return [d.name,d.modified,d.links.item(0).filePath,d.stories.item(0).contents]');
    const before=await orig();
    const out=join(dir,'Комплект');
    await mkdir(out);
    await writeFile(join(out,'keep.txt'),'unrelated');
    const pack=await call('package_document',{outputPath:out,includeIdml:true});
    assert.deepEqual(await orig(),before);
    assert.equal(pack.document,join(out,'Оригинал.indd'));
    assert(pack.files.some(f=>f.endsWith('.idml')));
    assert(pack.files.some(f=>/\.txt$/i.test(f)));
    const fontFile=pack.files.find(f=>/\.(ttf|otf|ttc)$/i.test(f));
    assert(fontFile,JSON.stringify(pack.files));
    assert((await readFile(fontFile)).byteLength>1000);
    const packagedAsset=pack.files.find(f=>f.endsWith('Источник.png'));
    assert(packagedAsset);assert((await readFile(packagedAsset)).equals(await readFile(asset)));
    assert.equal(await readFile(join(out,'keep.txt'),'utf8'),'unrelated');
    const lean=await call('package_document',{outputPath:join(dir,'Без ресурсов'),includeLinks:false,includeFonts:false,includeProfiles:false,includeReport:false});
    assert.deepEqual(lean.files,[lean.document]);
    const conflict=join(dir,'Занято');await mkdir(conflict);await writeFile(join(conflict,'Оригинал.indd'),'preserve');
    assert((await request('package_document',{outputPath:conflict,includeFonts:false})).isError);
    assert.equal(await readFile(join(conflict,'Оригинал.indd'),'utf8'),'preserve');
    assert.deepEqual(await readdir(conflict),['Оригинал.indd']);
    await call('close_document',{saveOptions:'DISCARD'});id=null;
    await rename(asset,join(dir,'Перенесен.png'));
    // Keep the copied font out of automatic activation while testing link portability.
    await rename(dirname(fontFile),join(dir,'Verified fonts'));
    const opened=await call('open_document',{filePath:pack.document});id=opened.documentId;
    assert.deepEqual(opened.linkIssues,[]);
    const check=await js('const d=app.activeDocument;return [d.stories.item(0).contents,d.links.item(0).filePath,String(d.links.item(0).status)]');
    assert.deepEqual(check,['Unsaved proof revision',packagedAsset,'NORMAL']);
    console.log('Verified production INDD, linked graphic, fonts, report and IDML, preserved unsaved source, minimal package, collision rollback and reopening with original graphic moved.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:150});}
}
