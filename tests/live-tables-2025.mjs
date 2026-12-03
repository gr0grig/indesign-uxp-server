import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'table-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const message = JSON.parse(reply.content[0].text);
    return message.details ?? message.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-tables-'));
const filePath = join(dir,'Таблица.indd');
let id;
try {
    id = await js("const d=app.documents.add();d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;d.viewPreferences.rulerOrigin=require('indesign').RulerOrigin.SPREAD_ORIGIN;return d.id");
    const location={x:12,y:18,width:90,height:50,pageIndex:2};
    const created=await call('create_table',{...location,rows:4,columns:3,headerRows:1,headerColumns:1});
    const selector={documentId:id,tableId:created.tableId};
    assert.equal(created.rows,4);assert.equal(created.columns,3);
    assert.equal(created.overset,false);
    assert(Math.abs(created.widthMm-90)<0.02 && Math.abs(created.heightMm-50)<0.02,JSON.stringify(created));
    const native=await js("const p=app.activeDocument.pages.item(2),f=p.textFrames.itemByID("+created.frameId+"),t=f.tables.item(0);return {types:t.rows.everyItem().getElements().map(r=>String(r.rowType)),style:t.cells.itemByName('0:3').appliedCellStyle.name,page:f.parentPage.documentOffset}");
    assert.deepEqual(native,{types:['HEADER_ROW','BODY_ROW','BODY_ROW','BODY_ROW'],style:'MCP Row Heading',page:2});
    const before=await js('return app.activeDocument.textFrames.length');
    assert((await request('create_table',{...location,rows:2,columns:3,headerRows:2})).isError);
    assert.equal(await js('return app.activeDocument.textFrames.length'),before);
    const data=[['Год','Доход','Расход'],[2025,12,8],[2026,14,9],[null,true,'конец']];
    assert.equal((await call('populate_table',{...selector,data})).changed,12);
    const values=data.map(row=>row.map(x=>x===null?'':String(x)));
    assert.deepEqual((await call('get_table',{pageIndex:2})).values,values);
    assert.deepEqual(await js('return app.activeDocument.pages.item(2).textFrames.item(0).tables.item(0).cells.everyItem().getElements().map(c=>c.contents)'),values.flat());
    const partial=await call('populate_table',{...selector,startRow:3,startColumn:2,data:[['край','пропуск'],['пропуск']]});
    assert.equal(partial.changed,1);assert.equal(partial.skipped,2);
    assert.deepEqual((await call('get_table',{...selector,startRow:3,startColumn:2})).values,[['край']]);
    await js('await app.activeDocument.undo();return true');
    assert.deepEqual((await call('get_table',selector)).values,values);
    await js("const t=app.activeDocument.pages.item(2).textFrames.item(0).tables.item(0);t.cells.itemByName('0:3').merge(t.cells.itemByName('1:3'));return true");
    const merged=(await call('get_table',selector)).values;
    assert((await request('populate_table',{...selector,startRow:2,data:[['should not change'],['A','B']]})).isError);
    assert.deepEqual((await call('get_table',selector)).values,merged);
    const single=await call('create_table',{...location,pageIndex:0,rows:1,columns:1});
    assert.equal(single.headerRows,0);
    await call('save_document',{filePath});
    await call('close_document',{});id=null;
    id=(await call('open_document',{filePath})).documentId;
    assert.deepEqual((await call('get_table',{documentId:id,tableId:created.tableId})).values,merged);
    console.log('Verified 4x3 table on right-hand page, native header row, heading column style, 90x50 mm, exact cells, cropped writes, undo, merged cells and stored INDD.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();try {await rm(dir,{recursive:true,maxRetries:3,retryDelay:150});} catch(error){console.error('Temporary test file:',filePath,error.code);}}
}
