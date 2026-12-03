import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'session-help-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-session-'));
const filePath = join(dir,'Сеанс.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
let other;
const session=async()=>JSON.parse(await call('get_session_info',{}));
try {
    const tools=(await client.listTools()).tools,overview=await call('help',{});
    const names=tools.map(t=>t.name).sort();
    assert.deepEqual([...overview.matchAll(/^- `([^`]+)`/gm)].map(m=>m[1]).sort(),names);
    for(const t of tools) {
        const help=await call('help',{tool:t.name,format:'detailed'});assert(help.includes(t.description),t.name);
        for(const key of Object.keys(t.inputSchema.properties||{}))assert(help.includes('`'+key+'`'),t.name+' '+key);
    }
    const grouped=tools.find(t=>t.name==='help').inputSchema.properties.category.enum.filter(c=>c!=='all');
    const fromCategories=[];
    for(const category of grouped)for(const m of (await call('help',{category})).matchAll(/^- `([^`]+)`/gm))fromCategories.push(m[1]);
    assert.deepEqual(fromCategories.sort(),names);
    const example=await call('help',{tool:'create_document',format:'examples'});assert(example.includes('client.callTool'));
    assert((await request('help',{tool:'absent-tool'})).isError);
    const before=await js('return app.documents.everyItem().id');
    await call('clear_session',{});
    let s=await session();assert.equal(s.hasActiveDocument,false);assert(s.connected);
    id=(await call('create_document',{width:120,height:180,pages:2})).documentId;
    await call('create_text_frame',{content:'Сеанс',pageIndex:0});
    await call('save_document',{filePath});
    s=await session();assert.equal(s.activeDocument.documentId,id);assert.equal(s.liveDocument.path,filePath);assert(s.hasLastCreatedItem);
    other=await js("const d=app.documents.add();d.documentPreferences.pageWidth='130 mm';return d.id");
    s=await session();assert.equal(s.activeDocument.documentId,other);assert(Math.abs(s.pageDimensions.width-130)<0.001);assert(!s.hasLastCreatedItem);
    await js('app.documents.itemByID('+other+').close(require("indesign").SaveOptions.NO);return true');other=null;
    s=await session();assert.equal(s.liveDocument.documentId,id);assert.equal(s.activeDocument.documentId,id);
    await call('clear_session',{});
    s=await session();assert.equal(s.hasActiveDocument,false);assert.equal(s.hasPageDimensions,false);assert.equal(s.hasLastCreatedItem,false);
    assert.equal(s.liveDocument.documentId,id);assert(s.livePage.id);assert.equal(await js("return app.activeDocument.textFrames.firstItem().contents"),'Сеанс');
    await close();id=null;assert.deepEqual(await js('return app.documents.everyItem().id'),before);
    console.log('Verified help for '+tools.length+' registered tools, every category and parameter, live document switching, saved path and clearing only the MCP session.');
}finally{try{if(other)await js('app.documents.itemByID('+other+').close(require("indesign").SaveOptions.NO);return true');if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
