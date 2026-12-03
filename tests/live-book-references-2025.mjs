import assert from 'node:assert/strict';
import {mkdtemp,rm,rename} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'book-reference-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-book-refs-'));
let id,created=false;
const bookPath=join(dir,'Две главы.indb');
const selector={bookPath};
let destinationId,sourceId;
const src=join(dir,'Оглавление.indd'),dst=join(dir,'Раздел.indd');
const close=docId=>js('await app.documents.itemByID('+docId+').close(require("indesign").SaveOptions.NO);return true');
const reopen=async path=>(await call('open_document',{filePath:path})).documentId;
const q=JSON.stringify;
try {
    const initial=await js('return app.documents.everyItem().id');
    destinationId=(await call('create_document',{})).documentId;
    await call('create_text_frame',{pageIndex:0,x:10,y:15,width:110,height:25,content:'Заголовок главы'});
    await call('save_document',{filePath:dst});
    sourceId=(await call('create_document',{})).documentId;
    await call('create_text_frame',{pageIndex:0,x:10,y:15,width:130,height:60,content:'Читайте '});
    await call('save_document',{filePath:src});
    const make=`(function(){var d=app.documents.itemByID(${destinationId}),s=app.documents.itemByID(${sourceId}),f=d.pages[0].textFrames[0],txt=s.pages[0].textFrames[0];
        var anchor=d.paragraphDestinations.add(f.parentStory.paragraphs[0]);
        var fmt=s.crossReferenceFormats.add({name:'Текст главы'});fmt.buildingBlocks.add(BuildingBlockTypes.PARAGRAPH_TEXT_BUILDING_BLOCK);
        var ref=s.crossReferenceSources.add(txt.parentStory.insertionPoints[-1],fmt);s.hyperlinks.add(ref,anchor);d.save();s.save();return ref.sourceText.contents})()`;
    const es=code=>js('return app.doScript('+q(code)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
    const content=await es(make);assert(String(content).includes('Заголовок главы'),String(content));
    await close(sourceId);sourceId=null;await close(destinationId);destinationId=null;
    await call('create_book',{filePath:bookPath});created=true;
    for(const documentPath of [src,dst])await call('add_document_to_book',{...selector,documentPath});
    await call('close_book',selector);
    destinationId=await reopen(dst);
    await es("var d=app.activeDocument;d.pages[0].textFrames[0].parentStory.insertionPoints[-1].contents=' после правки';d.save();true");
    await close(destinationId);destinationId=null;
    const text=docId=>es('var d=app.documents.itemByID('+docId+');String(d.crossReferenceSources[0].sourceText.contents)');
    sourceId=await reopen(src);assert(!(await text(sourceId)).includes('после правки'));
    await close(sourceId);sourceId=null;
    const booksBefore=await call('list_books',{});
    await call('update_all_cross_references',selector);
    assert.deepEqual(await js('return app.documents.everyItem().id'),initial);assert.deepEqual(await call('list_books',{}),booksBefore);
    sourceId=await reopen(src);assert((await text(sourceId)).includes('Заголовок главы после правки'));await close(sourceId);sourceId=null;
    await rename(dst,dst+'.missing');
    try {assert((await request('update_all_cross_references',selector)).isError,'Missing chapter must not report successful update');}
    finally {await rename(dst+'.missing',dst);}
    assert.deepEqual(await js('return app.documents.everyItem().id'),initial);
    console.log('Verified a stale cross-chapter reference updates on disk, closed book and chapter ownership, and missing-chapter reporting.');
}finally{
    try{if(sourceId)await close(sourceId);if(destinationId)await close(destinationId);if(created)await call('close_book',{bookPath,saveOptions:'DISCARD'});}
    finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
