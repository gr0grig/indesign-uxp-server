import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'master-spread-check',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'master-spread-'));
const filePath = join(dir,'Родительские полосы.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const near=(a,b)=>assert(Math.abs(a-b)<0.02,JSON.stringify([a,b]));
const list=async()=>(await call('list_master_spreads',{})).masterSpreads;
try{
    id=await js("const I=require('indesign'),d=app.documents.add();d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=4;d.viewPreferences.properties={rulerOrigin:I.RulerOrigin.SPREAD_ORIGIN,horizontalMeasurementUnits:I.MeasurementUnits.INCHES,verticalMeasurementUnits:I.MeasurementUnits.PICAS};d.layers.add({name:'Сетка'});return d.id");
    const initial=await list();
    const m=await call('create_master_spread',{name:'Глава',namePrefix:'Г',pageColor:'20,90,120',showMasterItems:true});
    assert.equal(m.name,'Г-Глава');assert.equal(m.pageColor,'20,90,120');
    const masterName=m.name;
    const rect=await call('create_master_rectangle',{masterName,pageIndex:1,x:12,y:14,width:25,height:35,strokeWidth:2.5,strokeColor:'#112233',fillColor:'#abcdef',cornerRadius:3});
    const text=await call('create_master_text_frame',{masterName,pageIndex:1,content:'Правая полоса',fontFamily:'Arial',fontStyle:'Bold',fontSize:17,alignment:'CENTER_ALIGN',textColor:'#aa2222'});
    const primary=await call('create_master_text_frame',{masterName,content:'',isPrimaryTextFrame:true});
    const inspect=()=>js(`const I=require('indesign'),d=app.documents.itemByID(${id}),m=d.masterSpreads.itemByName(${JSON.stringify(masterName)}),p=m.pages.item(1),r=m.rectangles.itemByID(${rect.id}),f=m.textFrames.itemByID(${text.id}),t=f.parentStory.characters.item(0),prefs=app.scriptPreferences,unit=prefs.measurementUnit;
        try{prefs.measurementUnit=I.MeasurementUnits.MILLIMETERS;const b=r.geometricBounds,s=f.geometricBounds,o=p.bounds;const geometry=[b[1]-o[1],b[0]-o[0],b[3]-b[1],b[2]-b[0],s[1]-o[1],s[0]-o[0],s[3]-s[1],s[2]-s[0],r.topLeftCornerRadius];prefs.measurementUnit=I.MeasurementUnits.POINTS;return {geometry,color:r.fillColor.name,strokeColor:r.strokeColor.name,stroke:r.strokeWeight,pt:t.pointSize,align:String(t.justification),font:t.appliedFont.name,textColor:t.fillColor.name,parent:r.parentPage.id,primary:m.primaryTextFrame.id}}finally{prefs.measurementUnit=unit}`);
    const check=async()=>{const v=await inspect();[12,14,25,35,10,10,100,50,3].forEach((n,i)=>near(v.geometry[i],n));
        near(v.stroke,2.5);near(v.pt,17);assert.equal(v.color,'Hex ABCDEF');assert.equal(v.strokeColor,'Hex 112233');assert.equal(v.align,'CENTER_ALIGN');assert.equal(v.font,'Arial\tBold');assert.equal(v.textColor,'Hex AA2222');assert.equal(v.primary,primary.id);assert.equal(v.parent,rect.pageId);};
    await check();
    const info=()=>call('get_master_spread_info',{name:masterName});
    const counts=(await info()).counts;
    for(const [name,args] of [['create_master_text_frame',{content:'nonempty',isPrimaryTextFrame:true}],['create_master_text_frame',{content:'x',fontFamily:'Missing face xxx'}],['create_master_rectangle',{pageIndex:2,x:0,y:0,width:20,height:30}],['create_master_rectangle',{x:0,y:0,width:10,height:20,fillColor:'#fe1155',strokeColor:'Missing color'}]])assert((await request(name,{masterName,...args})).isError);
    assert.deepEqual((await info()).counts,counts);assert.equal(await js("return app.activeDocument.swatches.itemByName('Hex FE1155').isValid"),false);
    const guides=await call('create_master_guides',{masterName,numberOfRows:2,numberOfColumns:2,guideColor:'20,30,40',layerName:'Сетка'});
    assert.equal(guides.guides,16);assert.equal((await info()).counts.guides,16);
    assert((await request('create_master_guides',{masterName,removeExisting:true,layerName:'Absent'})).isError);
    const updated=await call('create_master_guides',{masterName,numberOfRows:1,numberOfColumns:0,removeExisting:true,layerName:'Сетка'});assert.equal(updated.guides,4);
    const ids=async()=>(await list()).map(m=>m.id);
    for(const position of ['AT_BEGINNING','BEFORE','AFTER','AT_END']){
        const original=await ids(),referenceMaster=initial[0].name,target={AT_BEGINNING:0,BEFORE:0,AFTER:1,AT_END:original.length}[position];
        const copy=await call('duplicate_master_spread',{name:masterName,newName:'Копия',position,referenceMaster});
        const expected=[...original];expected.splice(target,0,copy.id);
        assert.equal(copy.baseName,'Копия');assert.deepEqual(await ids(),expected);assert.deepEqual((await call('get_master_spread_info',{name:copy.name})).counts,(await info()).counts);
        await call('delete_master_spread',{name:copy.name});assert.deepEqual(await ids(),original);
    }
    const assigned=()=>js("return Array.from({length:app.activeDocument.pages.length},(_,i)=>app.activeDocument.pages.item(i).appliedMaster?.id??null)");
    await call('apply_master_spread',{masterName});assert.deepEqual(await assigned(),[m.id,m.id,m.id,m.id]);
    await call('apply_master_spread',{masterName:'[None]',pageRange:'1,3-4'});
    assert.deepEqual(await assigned(),[null,m.id,null,null]);
    assert((await request('apply_master_spread',{masterName,pageRange:'1,3-19'})).isError);assert.deepEqual(await assigned(),[null,m.id,null,null]);
    await call('apply_master_spread',{masterName,pageRange:'2-3'});assert.deepEqual(await assigned(),[null,m.id,m.id,null]);
    await call('save_document',{filePath});await close();id=null;
    const opened=await call('open_document',{filePath});id=opened.documentId;
    await check();assert.deepEqual(await assigned(),[null,m.id,m.id,null]);
    assert.equal((await info()).counts.guides,4);
    const inherited=await js("return Array.from(app.activeDocument.pages.item(2).masterPageItems,x=>x.id)");
    assert(inherited.includes(rect.id)&&inherited.includes(text.id));
    console.log('Verified named parent lookup, all copy positions, page-relative geometry, primary text, typography, colors, guides, range application, rollback and persistence.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
