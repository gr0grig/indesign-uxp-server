import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'preferences-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-preferences-'));
const filePath = join(dir,'Настройки.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const get=async preferenceType=>(await call('get_document_preferences',{preferenceType})).preferences;
const set=(preferenceType,preferences)=>call('set_document_preferences',{preferenceType,preferences});
const near=(a,b)=>assert(Math.abs(a-b)<0.002,JSON.stringify([a,b]));
try {
    id=(await call('create_document',{pages:2})).documentId;
    await set('VIEW',{horizontalMeasurementUnits:'INCHES',verticalMeasurementUnits:'PICAS',showFrameEdges:false,guideSnaptoZone:7});
    await set('GENERAL',{pageOrientation:'LANDSCAPE',pageWidth:200,pageHeight:'14 cm',startPageNumber:8,
        documentBleedTopOffset:1,documentBleedBottomOffset:2,documentSlugTopOffset:4,documentSlugOutsideOrRightOffset:6,pagesPerDocument:3});
    await set('GRID',{documentGridColor:[24,80,140],documentGridIncrement:8,baselineGridIncrement:'12 pt',gridAlignment:'NONE'});
    await set('GUIDES',{guidesLocked:true,guidesSnapToZone:9,guidesViewThreshold:35,rulerGuidesColor:'RED'});
    await set('TEXT',{useTypographersQuotes:false,highlightKeepsViolations:true});
    await set('HYPHENATION',{hyphenation:true,hyphenateAfterFirst:4,hyphenateLadderLimit:2});
    await set('STORY',{opticalMarginAlignment:true,opticalMarginSize:'15 pt',storyDirection:'LEFT_TO_RIGHT_DIRECTION'});
    await set('MARGINS',{marginLeft:11,marginRight:'12 mm',columnCount:2,columnGutter:5});
    async function check() {
        const general=await get('GENERAL');
        near(general.pageWidth,200);near(general.pageHeight,140);assert.equal(general.pageOrientation,'LANDSCAPE');
        assert.equal(general.pagesPerDocument,3);assert.equal(general.startPageNumber,8);
        near(general.documentBleedTopOffset,1);near(general.documentBleedBottomOffset,2);
        near(general.documentSlugTopOffset,4);near(general.documentSlugOutsideOrRightOffset,6);
        const grid=await get('GRID');near(grid.horizontalGridlineDivision,8);near(grid.verticalGridlineDivision,8);
        near(grid.baselineGridIncrement,12*25.4/72);assert.deepEqual(grid.documentGridColor,[24,80,140]);
        const guides=await get('GUIDES');assert.equal(guides.guidesLocked,true);assert.equal(guides.guidesSnapToZone,9);assert.equal(guides.rulerGuidesColor,'RED');assert.equal(guides.guidesViewThreshold,35);
        const margins=await get('MARGINS');near(margins.marginLeft,11);near(margins.marginRight,12);assert.equal(margins.columnCount,2);
        const text=await get('TEXT');assert.equal(text.typographersQuotes,false);assert.equal(text.highlightKeepsViolations,true);
        const story=await get('STORY');near(story.opticalMarginSize,15*25.4/72);assert.equal(story.opticalMarginAlignment,true);
        assert.equal((await get('HYPHENATION')).hyphenateAfterFirst,4);
        const view=await get('VIEW');assert.equal(view.horizontalMeasurementUnits,'INCHES');assert.equal(view.verticalMeasurementUnits,'PICAS');assert.equal(view.showFrameEdges,false);
        const native=await js("const d=app.activeDocument,I=require('indesign'),p=app.scriptPreferences,u=p.measurementUnit;try{p.measurementUnit=I.MeasurementUnits.POINTS;return [d.storyPreferences.opticalMarginSize,d.gridPreferences.baselineDivision,d.textDefaults.hyphenateAfterFirst,d.viewPreferences.guideSnaptoZone,d.pages.firstItem().name]}finally{p.measurementUnit=u}");
        near(native[0],15);near(native[1],12);assert.deepEqual(native.slice(2),[4,9,'8']);
    }
    await check();
    for(const [type,invalid] of [['GENERAL',{pageWidth:175,pageHeight:-7}],['GUIDES',{guidesLocked:false,guidesViewThreshold:99999}],
        ['VIEW',{showFrameEdges:true,horizontalMeasurementUnits:'NO_SUCH_UNIT'}],['HYPHENATION',{hyphenation:false,unknown:true}],['TEXT',{typographersQuotes:true,useTypographersQuotes:false}]]) {
        const before=await get(type);
        assert((await request('set_document_preferences',{preferenceType:type,preferences:invalid})).isError,type);
        assert.deepEqual(await get(type),before);
    }
    await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;await check();
    console.log('Verified all eight document preference groups, native values, mixed ruler units, ordered writes, rollback and persistence.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
