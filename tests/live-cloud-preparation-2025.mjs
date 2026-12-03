import {embedCloudAssets,withCloudCopy} from '../src/handlers/cloudDocuments.js';
import assert from 'node:assert/strict';
import {mkdtemp, rm, copyFile, rename, stat, mkdir, writeFile, readFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'cloud-preparation-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-cloud-preparation-'));
const filePath = join(dir,'Образец.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const png=join(dir,'Образец.png');
try {
    assert((await request('open_cloud_document',{cloudDocumentId:'   '})).isError);
    assert((await request('save_document_to_cloud',{cloudName:''})).isError);
    id=(await call('create_document',{})).documentId;
    await copyFile(resolve('../preview.png'),png);
    await call('place_image',{pageIndex:0,filePath:png,x:10,y:15,width:40,height:30});
    await call('save_document',{filePath});
    const es=code=>js('return app.doScript('+JSON.stringify(code)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
    const defs=[embedCloudAssets,withCloudCopy].map(f=>f.toString()).join('\n');
    const runCopy=(path,includeAssets,operation)=>es(defs+'\nwithCloudCopy(app.documents.itemByID('+id+'),Folder('+JSON.stringify(path)+'),'+includeAssets+',function(copy,n){'+operation+'})');
    const initialDocuments=await js('return app.documents.everyItem().id');
    for (const includeAssets of [false,true]) {
        const path=join(dir,'stage-'+includeAssets);
        const result=await runCopy(path,includeAssets,'return [n,String(copy.links[0].status),String(app.documents.itemByID('+id+').links[0].status)];');
        assert.deepEqual(result,[Number(includeAssets),includeAssets?'LINK_EMBEDDED':'NORMAL','NORMAL']);
        await assert.rejects(stat(path),{code:'ENOENT'});
    }
    const interrupted=join(dir,'interrupted');
    await js("app.activeDocument.pages.firstItem().textFrames.add({contents:'Несохранённая правка',geometricBounds:[15,15,40,90]});return true");
    await assert.rejects(runCopy(interrupted,true,"if(copy.textFrames[0].contents!=='Несохранённая правка')throw Error('Missing unsaved edit');throw Error('Simulated service interruption');"),/Simulated service interruption/);
    await assert.rejects(stat(interrupted),{code:'ENOENT'});
    assert.deepEqual(await js('return app.documents.everyItem().id'),initialDocuments);
    assert.deepEqual(await js('const d=app.activeDocument;return [d.id,d.modified,d.textFrames.firstItem().contents,String(d.links.firstItem().status)]'),[id,true,'Несохранённая правка','NORMAL']);
    const collision=join(dir,'existing');
    await mkdir(collision);await writeFile(join(collision,'working.indd'),'preserve');
    await assert.rejects(runCopy(collision,false,'return true'),/Cannot create private/);
    assert.equal(await readFile(join(collision,'working.indd'),'utf8'),'preserve');
    await close();id=null;
    await rename(png,png+'.away');
    id=(await call('open_document',{filePath})).documentId;
    const before=await js('return app.documents.everyItem().id');
    const validate=defs+'\nwithCloudCopy(app.documents.itemByID('+id+'),Folder('+JSON.stringify(interrupted)+'),true,function(){throw Error("Unexpected invocation")})';
    const result=await request('execute_indesign_code',{code:'return app.doScript('+JSON.stringify(validate)+',require("indesign").ScriptLanguage.JAVASCRIPT)',dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
    assert(result.isError);
    assert(result.content[0].text.includes('Cannot include linked asset'),result.content[0].text);
    assert.deepEqual(await js('return app.documents.everyItem().id'),before);
    assert.equal(await js('return app.activeDocument.id'),id);
    await assert.rejects(stat(interrupted),{code:'ENOENT'});
    console.log('Verified native cloud-copy preparation, embedded and linked modes, invalid arguments and missing-file handling before upload.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
