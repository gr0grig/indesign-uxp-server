import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'page-geometry-check',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'page-geometry-'));
const filePath = join(dir,'Порядок полос.indd');
let id;
const close = ()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const near=(a,b)=>assert(Math.abs(a-b)<0.02,JSON.stringify({actual:a,expected:b}));
const size=(r,w,h)=>{near(r.widthMm,w);near(r.heightMm,h)};
const snapshot=()=>js(`const d=app.documents.itemByID(${id}),I=require('indesign'),ps=app.scriptPreferences,unit=ps.measurementUnit;
try{ps.measurementUnit=I.MeasurementUnits.MILLIMETERS;const p=d.documentPreferences;return {
bleed:[p.documentBleedTopOffset,p.documentBleedBottomOffset,p.documentBleedInsideOrLeftOffset,p.documentBleedOutsideOrRightOffset],
pages:Array.from({length:3},(_,i)=>{const a=d.pages.item(i);return {bounds:a.bounds,guides:Array.from({length:a.guides.length},(_,j)=>{const g=a.guides.item(j);return [g.id,String(g.orientation),g.location,g.itemLayer.name,String(g.guideColor)]})}})}}finally{ps.measurementUnit=unit}`);
try {
    id=await js("const d=app.documents.add(),I=require('indesign');d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;d.viewPreferences.properties={horizontalMeasurementUnits:I.MeasurementUnits.INCHES,verticalMeasurementUnits:I.MeasurementUnits.PICAS,rulerOrigin:I.RulerOrigin.SPREAD_ORIGIN};d.layers.add({name:'Сетка'});return d.id");
    const pageIndex=2;
    const start=await snapshot();
    size(await call('adjust_page_layout',{pageIndex,width:'8in',height:'240mm',leftMargin:'11mm',rightMargin:'19mm',topMargin:'12mm',bottomMargin:'14mm',bleedInside:'3mm',bleedTop:'2.5mm'}),203.2,240);
    const after=await snapshot();
    after.bleed.forEach((v,i)=>near(v,[2.5,0,3,0][i]));
    assert.deepEqual(after.pages[0].bounds,start.pages[0].bounds);
    assert((await request('adjust_page_layout',{pageIndex,width:'invalid',bleedTop:'9mm'})).isError);
    assert.deepEqual((await snapshot()).bleed,after.bleed);
    size(await call('adjust_page_layout',{pageIndex,height:'230mm'}),203.2,230);
    size(await call('resize_page',{pageIndex,width:160,height:200}),160,200);
    size(await call('resize_page',{pageIndex,width:1.25,height:1.1,resizeMethod:'MULTIPLYING_CURRENT_DIMENSIONS_BY',anchorPoint:'TOP_LEFT_ANCHOR',coordinateSpace:'SPREAD_COORDINATES'}),200,220);
    size(await call('resize_page',{pageIndex,width:-20,height:30,resizeMethod:'ADDING_CURRENT_DIMENSIONS_TO',coordinateSpace:'PASTEBOARD_COORDINATES'}),180,250);
    size(await call('reframe_page',{pageIndex,x1:0,y1:0,x2:150,y2:210}),150,210);
    await call('create_page_guides',{pageIndex:1,numberOfRows:1,numberOfColumns:1});
    const old=(await snapshot()).pages[1].guides;
    assert.equal(old.length,4);
    const grid={pageIndex,numberOfRows:2,numberOfColumns:2,rowGutter:6,columnGutter:4,fitMargins:true,guideColor:'20,90,120',layerName:'Сетка'};
    assert.equal((await call('create_page_guides',grid)).guides,8);
    const pages=(await snapshot()).pages;
    assert.deepEqual(pages[1].guides,old);
    const {guides,bounds}=pages[2];
    assert(guides.every(g=>g[3]==='Сетка' && g[4]==='20,90,120'));
    const coords=type=>guides.filter(g=>g[1]===type).map(g=>g[2]).sort((a,b)=>a-b);
    const vx=coords('VERTICAL'),hy=coords('HORIZONTAL');
    near(vx[0],bounds[1]+11);near(vx[3],bounds[3]-19);near(vx[2]-vx[1],4);
    near(hy[0],bounds[0]+12);near(hy[3],bounds[2]-14);near(hy[2]-hy[1],6);
    assert((await request('create_page_guides',{...grid,removeExisting:true,layerName:'missing'})).isError);
    assert.deepEqual((await snapshot()).pages,pages);
    assert.equal((await call('create_page_guides',{...grid,numberOfRows:1,numberOfColumns:0,removeExisting:true,guideColor:'BLUE'})).guides,2);
    const saved=await snapshot();
    assert.deepEqual(saved.pages[1].guides,old);
    await call('save_document',{filePath});
    await close();id=null;
    const opened=await call('open_document',{filePath});id=opened.documentId;
    const restored=await snapshot();
    restored.pages.forEach((page,i)=>{
        const previous=saved.pages[i];
        page.bounds.forEach((v,k)=>near(v,previous.bounds[k]));
        assert.equal(page.guides.length,previous.guides.length);
        page.guides.forEach((g,k)=>{near(g[2],previous.guides[k][2]);assert.deepEqual(g.slice(3),previous.guides[k].slice(3));});
    });
    console.log('Verified dimensions, relative resize, bleed rollback and page-specific guides after reopen.');
} finally {
    try {if(id) await close();} finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
