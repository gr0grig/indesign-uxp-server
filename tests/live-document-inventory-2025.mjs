import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'inventory-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-inventory-'));
const filePath = join(dir,'Состав документа.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const inventory=(elementType='all')=>call('get_document_elements',{elementType});
try {
    const original=await js('return app.documents.everyItem().id');
    for(const args of [{width:0},{width:15,height:23,marginTop:50},{bleedTop:-1},{width:100000,height:100000}]) {
        const rejected=await request('create_document',args);
        const after=await js('return app.documents.everyItem().id');
        id=after.find(value=>!original.includes(value));
        assert(rejected.isError,rejected.content[0].text);
        assert.deepEqual(after,original,JSON.stringify([args,rejected.content[0].text]));
    }
    const created=await call('create_document',{pages:3,width:55,height:90,pageOrientation:'LANDSCAPE',facingPages:true,
        marginTop:4,marginBottom:5,marginLeft:6,marginRight:7,bleedTop:1,bleedBottom:2,bleedInside:3,bleedOutside:4});
    id=created.documentId;
    const verifyPages=async()=>{
        const d=await call('get_document_info',{});assert.equal(d.documentId,id);assert.equal(d.pages,3);
        const actual=[d.width,d.height,d.marginTop,d.marginBottom,d.marginLeft,d.marginRight,d.bleedTop,d.bleedBottom,d.bleedInside,d.bleedOutside];
        actual.forEach((v,i)=>assert(Math.abs(v-[90,55,4,5,6,7,1,2,3,4][i])<0.01));
        const values=await js("const doc=app.activeDocument,I=require('indesign'),pr=app.scriptPreferences,unit=pr.measurementUnit;try{pr.measurementUnit=I.MeasurementUnits.MILLIMETERS;return [...doc.pages.everyItem().getElements(),...doc.masterSpreads.firstItem().pages.everyItem().getElements()].map(p=>{const m=p.marginPreferences;return [m.top,m.bottom,m.left,m.right]})}finally{pr.measurementUnit=unit}");
        for(const v of values) v.forEach((x,i)=>assert(Math.abs(x-[4,5,6,7][i])<0.01));
    };
    await verifyPages();
    const fixture=await js("const d=app.activeDocument,p=d.pages.firstItem(),f=p.textFrames.add({contents:'Материал',geometricBounds:[4,4,48,75]}),r=p.rectangles.add({geometricBounds:[8,5,10,9]}),g=p.groups.add([f,r]);const tab=f.parentStory.insertionPoints.lastItem().tables.add({bodyRowCount:2,columnCount:2}),nested=tab.cells.firstItem().insertionPoints.firstItem().tables.add({bodyRowCount:1,columnCount:1});const styleIds={};for(const kind of ['paragraph','character','object','table','cell']) {const group=d[kind+'StyleGroups'].add({name:'Издание'})[kind+'StyleGroups'].add({name:'Глава'});styleIds[kind.toUpperCase()]=group[kind+'Styles'].add({name:'Акцент'}).id;}const I=require('indesign'),c=d.colors.add({name:'Плашка',model:I.ColorModel.SPOT,space:I.ColorSpace.CMYK,colorValue:[21,42,63,0]});d.tints.add(c,{tintValue:40});const gradient=d.gradients.add({name:'Переход'});gradient.gradientStops.lastItem().stopColor=c;return {r:r.id,f:f.id,g:g.id,tab:tab.id,nested:nested.id,styleIds}");
    async function check() {
        const all=await inventory();assert.equal(all.counts.groups,1);assert.equal(all.counts.textFrames,1);assert.equal(all.counts.tables,2);
        assert.equal(all.counts.rectangles,1);assert(all.pageItems.some(x=>x.id===fixture.f && x.parentId===fixture.g && x.pageIndex===0));
        assert.deepEqual((await inventory('tables')).tables.map(x=>x.id).sort(),[fixture.tab,fixture.nested].sort());
        assert.equal((await inventory('text')).counts.textFrames,1);assert.equal((await inventory('graphics')).pageItems[0].id,fixture.r);
        for(const [styleType,id] of Object.entries(fixture.styleIds)) {
            const result=await call('get_document_styles',{styleType}),s=result.details.find(x=>x.id===id);
            assert.equal(s.name,'Акцент');assert.deepEqual(s.groupPath,['Издание','Глава']);assert(result.styles.includes(s.name));
        }
        const palette=await call('get_document_colors',{}),spot=palette.colors.find(c=>c.name==='Плашка');
        assert.equal(spot.model,'SPOT');assert.equal(spot.space,'CMYK');assert.deepEqual(spot.values,[21,42,63,0]);
        assert(palette.swatches.includes(spot.name));assert(palette.tintDetails.some(t=>t.baseColor===spot.name && t.tint===40));
        assert(palette.gradientDetails.find(g=>g.name==='Переход').stops.some(s=>s.color===spot.name));
        const filtered=await call('get_document_colors',{includeSwatches:false,includeGradients:false,includeTints:false});
        assert.deepEqual([filtered.swatches,filtered.gradients,filtered.tints],[null,null,null]);
    }
    await check();await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;await verifyPages();await check();
    console.log('Verified document creation and rollback, asymmetric margins/bleeds, parent pages, nested tables and frames, five grouped style types, spot inks, gradients and tints after reopening.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
