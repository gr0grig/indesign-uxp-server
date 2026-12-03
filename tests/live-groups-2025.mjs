import assert from 'node:assert/strict';
import {resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'group-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
let docId;
try {
    docId=await js("const doc=app.documents.add();doc.documentPreferences.pagesPerDocument=2;return doc.id");
    const ids=await js("const p=app.activeDocument.pages.firstItem();return [10,30,50,70].map(x=>p.rectangles.add({geometricBounds:[10,x,20,x+9]}).id)");
    const index=async id=>(await call('list_page_items',{pageIndex:0})).items.find(x=>x.id===id).index;
    const run=(name,args)=>call(name,{pageIndex:0,...args});
    const group=async id=>(await run('list_groups',{})).groups.find(x=>x.id===id).pageItemIndex;
    const members=async id=>(await run('get_group_info',{groupIndex:await group(id)})).contents.map(x=>x.id);
    for(const indices of [[0,1,77],[0,0]]) assert((await request('create_group_from_items',{pageIndex:0,itemIndices:indices})).isError);
    const created=await run('create_group_from_items',{itemIndices:[await index(ids[0]),await index(ids[1])]});
    const g=created.id;
    assert.deepEqual((await members(g)).sort(),ids.slice(0,2).sort());
    await run('set_group_properties',{groupIndex:await group(g),name:'Иллюстрация'});
    const pos=async()=>js('const p=app.activeDocument.pages.firstItem();return p.allPageItems.find(x=>x.id==='+ids[2]+').geometricBounds');
    await js('const p=app.activeDocument.pages.firstItem();p.groups.itemByID('+g+').rotationAngle=17;p.rectangles.itemByID('+ids[2]+').rotationAngle=13;return true');
    const before=await pos();
    const unchanged=async()=>{(await pos()).forEach((value,i)=>assert(Math.abs(value-before[i])<0.001));};
    await run('add_item_to_group',{groupIndex:await group(g),itemIndex:await index(ids[2])});
    assert.deepEqual((await members(g)).sort(),ids.slice(0,3).sort());await unchanged();
    assert((await request('add_item_to_group',{pageIndex:0,groupIndex:await group(g),itemIndex:await index(g)})).isError);
    await run('remove_item_from_group',{groupIndex:await group(g),itemIndex:(await members(g)).indexOf(ids[2])});
    assert.deepEqual((await members(g)).sort(),ids.slice(0,2).sort());await unchanged();
    assert.equal((await run('get_group_info',{groupIndex:await group(g)})).name,'Иллюстрация');
    assert.equal((await run('ungroup',{groupIndex:await group(g)})).releasedItemCount,2);
    const select=async(id,existingSelection)=>run('select_page_item',{itemIndex:await index(id),existingSelection});
    await select(ids[0],'REPLACE_WITH');await select(ids[1],'ADD_TO');await select(ids[2],'ADD_TO');await select(ids[2],'REMOVE_FROM');
    assert.deepEqual((await js('return app.selection.map(x=>x.id)')).sort(),ids.slice(0,2).sort());
    assert((await request('create_group',{pageIndex:1})).isError);
    const selected=await run('create_group',{});assert.deepEqual((await members(selected.id)).sort(),ids.slice(0,2).sort());
    assert.equal((await run('list_page_items',{})).count,5);
    await js("const d=app.activeDocument,I=require('indesign');d.documentPreferences.pagesPerDocument=3;d.viewPreferences.properties={rulerOrigin:I.RulerOrigin.SPREAD_ORIGIN,horizontalMeasurementUnits:I.MeasurementUnits.INCHES,verticalMeasurementUnits:I.MeasurementUnits.PICAS};const p=d.pages.item(2),b=p.bounds;return p.rectangles.add({geometricBounds:[b[0]+1,b[1]+1,b[0]+3,b[1]+2]}).id");
    const page=(name,args)=>call(name,{pageIndex:2,...args});
    const geo=async id=>js("const p=app.activeDocument.pages.item(2),pref=app.scriptPreferences,unit=pref.measurementUnit;try{pref.measurementUnit=require('indesign').MeasurementUnits.MILLIMETERS;const b=p.allPageItems.find(x=>x.id==="+id+").geometricBounds,o=p.bounds;return [b[1]-o[1],b[0]-o[0],b[3]-b[1],b[2]-b[0]];}finally{pref.measurementUnit=unit}");
    const near=(a,b)=>a.forEach((v,i)=>assert(Math.abs(v-b[i])<0.015,JSON.stringify([a,b])));
    const itemIndex=0;
    const moved=await page('move_page_item',{itemIndex,x:17,y:22});
    const start=await geo(moved.id);near(start.slice(0,2),[17,22]);
    await page('resize_page_item',{itemIndex,width:28,height:45,anchorPoint:'BOTTOM_RIGHT_ANCHOR'});
    near(await geo(moved.id),[17+start[2]-28,22+start[3]-45,28,45]);
    await page('set_page_item_properties',{itemIndex,strokeColor:'#225533',fillColor:'#abcdef',strokeWeight:2.5});
    assert((await request('set_page_item_properties',{pageIndex:2,itemIndex,fillColor:'#ee1199',strokeColor:'Missing swatch'})).isError);
    assert.equal(await js("return app.activeDocument.swatches.itemByName('Hex EE1199').isValid"),false);
    const info=await page('get_page_item_info',{itemIndex});
    assert.equal(info.id,moved.id);assert.equal(info.fillColorName,'Hex ABCDEF');assert.equal(info.strokeColorName,'Hex 225533');near([info.strokeWeight],[2.5]);
    const copy=await page('duplicate_page_item',{itemIndex,x:31,y:42});near(await geo(copy.id),[31,42,28,45]);
    const copyIndex=(await page('list_page_items',{})).items.find(x=>x.id===copy.id).index;
    await page('delete_page_item',{itemIndex:copyIndex});
    assert.deepEqual((await page('list_page_items',{})).items.map(x=>x.id),[moved.id]);
    console.log('Verified all sixteen group and page-item tools, rotated group transfers, selection modes, page-relative millimeters, resize anchor and swatch rollback.');
} finally {
    try {if(docId) await js('app.documents.itemByID('+docId+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();}
}
