import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'book-workflow-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-book-test-'));
let id,created=false;
const bookPath=join(dir,'Две главы.indb');
const selector={bookPath};
try {
    const initial=(await call('list_books',{})).books;
    const chapters=[];
    for(const [index,count] of [2,3].entries()) {
        id=await js('const d=app.documents.add();d.documentPreferences.facingPages=false;d.documentPreferences.pagesPerDocument='+count+';d.paragraphStyles.add({name:"Shared",pointSize:'+(index===0?18:9)+'});return d.id');
        await call('create_text_frame',{pageIndex:0,x:12,y:12,width:100,height:30,content:'Глава '+(index+1),paragraphStyle:'Shared'});
        const path=join(dir,'Глава '+(index+1)+'.indd');chapters.push(path);
        await call('save_document',{filePath:path});await call('close_document',{});id=null;
    }
    await call('create_book',{filePath:bookPath});created=true;
    for(const documentPath of chapters) await call('add_document_to_book',{bookPath,documentPath});
    await call('add_document_to_book',{bookPath,documentPath:chapters[0]});
    const info=await call('get_book_info',selector);
    assert.deepEqual(info.contents.map(c=>c.filePath),chapters);
    assert.equal((await call('list_books',{})).books.length,initial.length+1);
    await call('set_book_properties',{bookPath,automaticPagination:true,synchronizeParagraphStyle:true});
    await call('synchronize_book',selector);
    await call('repaginate_book',selector);
    await call('update_chapter_and_paragraph_numbers',selector);
    await call('update_all_numbers',selector);
    const paged=await call('get_book_info',selector);
    assert.deepEqual(paged.contents.map(c=>c.pageRange),['1-2','3-5']);
    assert.deepEqual(paged.contents.map(c=>c.pageCount),[2,3]);
    await call('close_book',selector);
    assert.deepEqual((await call('list_books',{})).books,initial);
    assert.equal((await call('get_book_info',selector)).documentCount,2);
    assert.deepEqual((await call('list_books',{})).books,initial);
    const opened=await call('open_book',{filePath:bookPath});
    assert.equal(opened.filePath,bookPath);
    await call('close_book',selector);
    id=(await call('open_document',{filePath:chapters[1]})).documentId;
    assert.equal(await js("return app.activeDocument.paragraphStyles.itemByName('Shared').pointSize"),18);
    assert.equal(await js('return app.activeDocument.pages.item(0).name'),'3');
    console.log('Verified book creation, persisted chapter order, duplicate add, open-book ownership, style synchronization, chapter pagination and closed-book reads.');
} finally {
    try {
        if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
        if(created) await call('close_book',{bookPath,saveOptions:'DISCARD'});
    } finally {await client.close();await rm(dir,{recursive:true,maxRetries:4,retryDelay:150});}
}