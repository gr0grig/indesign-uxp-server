import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'page-order-check',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'page-order-'));
const filePath = join(dir,'Порядок полос.indd');
let id;
const order = ()=>js('const p=app.documents.itemByID('+id+').pages;return Array.from({length:p.length},(_,i)=>p.item(i).id)');
const close = ()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
try {
    id = await js("const d=app.documents.add();d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=4;const p=d.pages.item(1);p.label='Оригинал';p.textFrames.add({geometricBounds:[20,20,45,95],contents:'Текст страницы'});return d.id");
    const original = await order();
    const expected = [...original];
    for (const [position,referencePage] of [['BEFORE',2],['AFTER',1],['AT_BEGINNING',0],['AT_END',0]]) {
        const index = {BEFORE:referencePage,AFTER:referencePage+1,AT_BEGINNING:0,AT_END:expected.length}[position];
        const added = await call('add_page',{position,referencePage});
        assert.equal(added.pageIndex,index);
        expected.splice(index,0,added.pageId);
        assert.deepEqual(await order(),expected);
    }
    for (const position of ['BEFORE','AFTER','AT_BEGINNING','AT_END']) {
        const referencePageIndex = 2;
        const target = {BEFORE:2,AFTER:3,AT_BEGINNING:0,AT_END:expected.length}[position];
        const copy = await call('duplicate_page',{pageIndex:expected.indexOf(original[1]),referencePageIndex,position});
        expected.splice(target,0,copy.pageId);
        assert.equal(copy.newPageIndex,target);
        assert.deepEqual(await order(),expected);
        assert.equal(await js('return app.documents.itemByID('+id+').pages.itemByID('+copy.pageId+').textFrames.item(0).contents'),'Текст страницы');
    }
    for (const [position,binding] of [['BEFORE','DEFAULT_VALUE'],['AFTER','LEFT_ALIGN'],['AT_BEGINNING','RIGHT_ALIGN'],['AT_END','DEFAULT_VALUE']]) {
        const pageIndex = expected.indexOf(original[3]);
        const referencePageIndex = expected.indexOf(original[0]);
        const moved = await call('move_page',{pageIndex,referencePageIndex,position,binding});
        expected.splice(pageIndex,1);
        const index = expected.indexOf(original[0]);
        const target = {BEFORE:index,AFTER:index+1,AT_BEGINNING:0,AT_END:expected.length}[position];
        expected.splice(target,0,original[3]);
        assert.equal(moved.pageIndex,target);
        assert.deepEqual(await order(),expected);
    }
    for (const [name,args] of [['add_page',{position:'BEFORE',referencePage:999}],['move_page',{pageIndex:0,position:'AFTER',referencePageIndex:0}],['duplicate_page',{pageIndex:1,position:'BEFORE'}]]) {
        assert((await request(name,args)).isError);
        assert.deepEqual(await order(),expected);
    }
    await call('delete_page',{pageIndex:3});
    expected.splice(3,1);
    await call('navigate_to_page',{pageIndex:4});
    assert.equal(await js('return app.activeWindow.activePage.id'),expected[4]);
    await call('save_document',{filePath});
    await close(); id=null;
    const reopened=await call('open_document',{filePath}); id=reopened.documentId;
    assert.deepEqual(await order(),expected);
    console.log('Verified four insertion, duplication and move destinations, copied content, binding options, navigation, deletion and saved order.');
} finally {
    try {if(id) await close();} finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
