import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'text-style-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-style-'));
const filePath = join(dir,'Стили набора.indd');
let id;
try {
    assert((await client.listTools()).tools.some(t=>t.name==='apply_character_style'));
    id=await js("const d=app.documents.add();d.documentPreferences.pagesPerDocument=2;d.viewPreferences.verticalMeasurementUnits=require('indesign').MeasurementUnits.MILLIMETERS;d.paragraphStyleGroups.add({name:'Other'}).paragraphStyles.add({name:'Body'});return d.id");
    const style=await call('create_paragraph_style',{name:'Body',fontFamily:'Arial\\tRegular',fontSize:12,leading:15,spaceBefore:3,spaceAfter:6,alignment:'LEFT_JUSTIFIED',
        keepFirstLines:2,keepLastLines:3,keepWithNext:1,hyphenation:false,alignToBaseline:true,firstLineIndent:12});
    const emphasis=await call('create_character_style',{name:'Emphasis',fontFamily:'Arial',bold:true,italic:true,underline:true,textColor:'#80592A'});
    assert.equal(emphasis.fontStyle,'Bold Italic');
    const listing=await call('list_styles',{});
    const body=listing.paragraphStyles.find(s=>s.id===style.id);assert.equal(listing.paragraphStyles.filter(s=>s.name==='Body').length,2);
    assert.deepEqual([body.alignment,body.keepLinesTogether,body.keepFirstLines,body.keepLastLines,body.keepWithNext,body.hyphenation,body.alignToBaseline],
        ['LEFT_JUSTIFIED',true,2,3,1,false,true]);
    [body.spaceBefore,body.spaceAfter,body.leading,body.firstLineIndent].forEach((value,i)=>assert(Math.abs(value-[3,6,15,12][i])<0.015));
    await call('create_text_frame',{pageIndex:1,x:12,y:15,width:90,height:60,content:'One\nTwo\nThree'});
    const frame={pageIndex:1,frameIndex:0};
    assert((await request('apply_paragraph_style',{...frame,styleName:'Body'})).isError);
    await call('apply_paragraph_style',{...frame,styleId:style.id});
    const styleIds=()=>js('return app.activeDocument.pages.item(1).textFrames.item(0).parentStory.paragraphs.everyItem().getElements().map(p=>p.appliedParagraphStyle.id)');
    assert.deepEqual(await styleIds(),[style.id,style.id,style.id]);
    const second=await call('create_paragraph_style',{name:'Second',alignment:'CENTER_ALIGN'});
    await call('apply_paragraph_style',{...frame,styleName:'Second',paragraphIndex:1});
    assert.deepEqual(await styleIds(),[style.id,second.id,style.id]);
    await call('apply_character_style',{...frame,styleName:'Emphasis',startIndex:8});
    const chars=()=>js('return app.activeDocument.pages.item(1).textFrames.item(0).parentStory.characters.everyItem().getElements().map(c=>c.appliedCharacterStyle.name)');
    assert.deepEqual((await chars()).slice(8),Array(5).fill('Emphasis'));
    assert(!(await chars()).slice(0,8).includes('Emphasis'));
    assert((await request('apply_character_style',{...frame,styleId:emphasis.id,startIndex:14})).isError);
    const count=await js('return app.activeDocument.allParagraphStyles.length');
    assert((await request('create_paragraph_style',{name:'Invalid',fontFamily:'MCP noninstalled face'})).isError);
    assert.equal(await js('return app.activeDocument.allParagraphStyles.length'),count);
    await call('save_document',{filePath});await call('close_document',{});id=null;
    id=(await call('open_document',{filePath})).documentId;
    assert.deepEqual(await styleIds(),[style.id,second.id,style.id]);assert.equal((await chars()).at(-1),'Emphasis');
    console.log('Verified native spacing in points, keep options, grid, hyphenation, justification, grouped styles, character ranges and retained formatting.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:4,retryDelay:150});}
}