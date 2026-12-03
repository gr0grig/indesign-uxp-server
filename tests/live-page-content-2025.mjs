import assert from 'node:assert/strict';
import {mkdtemp, rm, writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'page-content-check',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'page-content-'));
const filePath = join(dir,'Порядок полос.indd');
let id;
const close = ()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
try {
    id=await js("const d=app.documents.add(),I=require('indesign');d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;d.viewPreferences.rulerOrigin=I.RulerOrigin.SPREAD_ORIGIN;d.layers.add({name:'Text'});const outer=d.xmlTags.add('outer'),inner=d.xmlTags.add('inner');d.xmlElements.item(0).xmlElements.add(outer).xmlElements.add(inner).contents='XML sample';return d.id");
    const pageIndex=2;
    const source=join(dir,'Материал.txt');
    await writeFile(source,'Placed sample');
    const imported=await call('place_file_on_page',{pageIndex,filePath:source,layerName:'Text',x:13,y:22});
    assert.equal(imported.itemCount,1);
    await js('const p=app.activeDocument.pages.item(2),f=p.textFrames.item(0),b=f.geometricBounds;f.geometricBounds=[b[0],b[1],b[0]+15,b[1]+75];return true');
    const xml=await call('place_xml_on_page',{pageIndex,xmlElementName:'inner',x:16,y:70});
    assert(xml.itemId);
    const frames=await js('const p=app.activeDocument.pages.item(2),b=p.bounds;return Array.from({length:p.textFrames.length},(_,i)=>{const f=p.textFrames.item(i),g=f.geometricBounds;return [f.contents,f.parentPage.documentOffset,f.itemLayer.name,Math.round(g[1]-b[1]),Math.round(g[0]-b[0])]})');
    assert(frames.some(f=>JSON.stringify(f)===JSON.stringify(['Placed sample',2,'Text',13,22])),JSON.stringify(frames));
    assert(frames.some(f=>f[0]==='XML sample' && f[1]===2 && f[3]===16 && f[4]===70),JSON.stringify(frames));
    assert((await request('place_xml_on_page',{pageIndex,xmlElementName:'missing'})).isError);
    const before=await js('const d=app.activeDocument;d.layers.lastItem().locked=true;return [d.activeLayer.id,d.layers.length,d.rectangles.length]');
    assert((await request('set_page_background',{pageIndex,backgroundColor:'Missing swatch'})).isError);
    assert.deepEqual(await js('const d=app.activeDocument;return [d.activeLayer.id,d.layers.length,d.rectangles.length]'),before);
    const bg=await call('set_page_background',{pageIndex,backgroundColor:'#F7E8DE',opacity:65});
    const result=await js('const d=app.activeDocument,p=d.pages.item(2),r=p.rectangles.itemByID('+bg.frameId+');return {page:r.parentPage.documentOffset,layer:r.itemLayer.id,bottom:d.layers.lastItem().id,active:d.activeLayer.id,opacity:r.transparencySettings.blendingSettings.opacity,color:r.fillColor.name,delta:r.geometricBounds.map((n,i)=>n-p.bounds[i])}');
    assert.equal(result.page,2);assert.equal(result.layer,result.bottom);assert.equal(result.active,before[0]);assert.equal(result.opacity,65);assert.equal(result.color,'Hex F7E8DE');assert(result.delta.every(n=>Math.abs(n)<0.02));
    const summary=await call('get_page_content_summary',{pageIndex});assert.equal(summary.textFrames,2);assert.equal(summary.rectangles,1);
    const page=await call('get_page_info',{pageIndex});assert.equal(page.index,pageIndex);
    const properties={label:'Правая полоса',pageColor:'20,90,120',layoutRule:'GUIDE_BASED',snapshotBlendingMode:'FULL_SNAPSHOT_BLENDING',optionalPage:true,appliedTrapPreset:page.appliedTrapPreset};
    await call('set_page_properties',{pageIndex,...properties});
    const updated=await call('get_page_info',{pageIndex});
    for (const [key,value] of Object.entries(properties)) assert.equal(updated[key],value,key);
    assert((await request('set_page_properties',{pageIndex,label:'Invalid change',pageColor:'absent'})).isError);
    assert.equal((await call('get_page_info',{pageIndex})).label,properties.label);
    await call('set_page_properties',{pageIndex,pageColor:'BLUE'});
    assert.equal((await call('get_page_info',{pageIndex})).pageColor,'BLUE');
    for(const name of ['snapshot_page_layout','delete_page_layout_snapshot','snapshot_page_layout','delete_all_page_layout_snapshots'])await call(name,{pageIndex});
    await call('select_page',{pageIndex});assert.equal(await js('return app.selection[0].id'),await js('return app.activeDocument.pages.item(2).id'));
    console.log('Verified file and nested XML placement, page-relative coordinates, bottom-layer background, selection, counts and layout snapshots.');
} finally {
    try {if(id) await close();} finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
