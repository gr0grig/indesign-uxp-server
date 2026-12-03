import assert from 'node:assert/strict';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'shape-appearance-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-appearance-'));
const filePath = join(dir,'Фигуры и краски.indd');
const near=(a,b)=>assert(Math.abs(a-b)<0.02,JSON.stringify([a,b]));
let id;
try {
    id=await js("const d=app.documents.add();d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;d.viewPreferences.rulerOrigin=require('indesign').RulerOrigin.SPREAD_ORIGIN;d.viewPreferences.horizontalMeasurementUnits=require('indesign').MeasurementUnits.MILLIMETERS;d.viewPreferences.verticalMeasurementUnits=require('indesign').MeasurementUnits.MILLIMETERS;d.zeroPoint=[3,5];return d.id");
    const location={x:11,y:14,width:38,height:28,pageIndex:2};
    const prior=await js('return [app.polygonPreferences.numberOfSides,app.polygonPreferences.insetPercentage,String(app.scriptPreferences.measurementUnit)]');
    const inkName="Краска O'Brien";
    const ink=await call('create_color_swatch',{name:inkName,colorType:'SPOT',colorSpace:'CMYK',colorValue:[10,75,60,2]});
    assert.equal(ink.model,'SPOT');assert.deepEqual(ink.cmyk,[10,75,60,2]);
    const rgb=await call('create_color_swatch',{name:'RGB swatch',colorSpace:'RGB',red:44,green:77,blue:122});
    assert.equal(rgb.model,'PROCESS');assert.deepEqual(rgb.rgb,[44,77,122]);
    const legacy=await call('create_color_swatch',{name:'Legacy Red',red:255,green:0,blue:0});
    assert.deepEqual(legacy.cmyk,[0,100,100,0]);
    const rect=await call('create_rectangle',{...location,fillColor:'#0972AB',strokeColor:inkName,strokeWidth:2.25,cornerRadius:4});
    for(const sides of [3,7,100]) {
        const poly=await call('create_polygon',{...location,sides,fillColor:'[None]',strokeColor:'Black'});
        const props=await js('const p=app.activeDocument.pages.item(2),s=p.polygons.itemByID('+poly.id+');return {sides:s.paths.item(0).pathPoints.length,type:String(s.paths.item(0).pathType),bounds:s.geometricBounds.map((v,i)=>v-p.bounds[i%2]),color:s.fillColor.name}');
        assert.equal(props.sides,sides);assert.equal(props.type,'CLOSED_PATH');assert.equal(props.color,'None');
        [14,11,42,49].forEach((v,i)=>near(props.bounds[i],v));
    }
    const oval=await call('create_ellipse',{...location,strokeWidth:3.5});
    near(await js('return app.activeDocument.ovals.itemByID('+oval.id+').strokeWeight'),3.5);
    const rounded=await js('const r=app.activeDocument.rectangles.itemByID('+rect.id+');return [r.topLeftCornerRadius,r.topRightCornerRadius,r.bottomLeftCornerRadius,r.bottomRightCornerRadius,r.strokeWeight,r.fillColor.name,r.strokeColor.name]');
    rounded.slice(0,4).forEach(v=>near(v,4));near(rounded[4],2.25);assert.deepEqual(rounded.slice(5),['Hex 0972AB',inkName]);
    const colors=(await call('list_color_swatches',{})).swatches;
    assert.deepEqual(colors.find(s=>s.name==='Hex 0972AB').rgb,[9,114,171]);
    assert(colors.some(s=>s.name==='None'));
    const counts=()=>js('const d=app.activeDocument;return [d.allPageItems.length,d.objectStyles.length,d.swatches.length]');
    const before=await counts();
    assert((await request('create_rectangle',{...location,fillColor:'#0415E2',strokeColor:'absent swatch'})).isError);
    assert((await request('create_polygon',{...location,sides:101})).isError);
    assert((await request('create_object_style',{name:'rollback test',strokeColor:'absent swatch'})).isError);
    assert.deepEqual(await counts(),before);
    const styleName="Стиль O'Brien";
    const style=await call('create_object_style',{name:styleName,fillColor:inkName,strokeColor:'RGB swatch',strokeWeight:3,cornerRadius:2.5,transparency:64});
    const styles=(await call('list_object_styles',{})).styles;
    const listed=styles.find(s=>s.id===style.id);assert.equal(listed.opacity,64);
    Object.values(listed.corners).forEach(c=>{assert.equal(c.type,'ROUNDED_CORNER');near(c.radiusMm,2.5)});
    assert.equal((await call('apply_object_style',{pageIndex:2,itemId:rect.id,styleName})).styleId,style.id);
    const inspect=()=>js('const r=app.activeDocument.rectangles.itemByID('+rect.id+');return [r.appliedObjectStyle.name,r.topLeftCornerRadius,r.bottomRightCornerRadius,r.strokeWeight,r.transparencySettings.blendingSettings.opacity,r.fillColor.name,r.strokeColor.name]');
    const styled=await inspect();assert.equal(styled[0],styleName);near(styled[1],2.5);near(styled[2],2.5);near(styled[3],3);assert.deepEqual(styled.slice(4),[64,inkName,'RGB swatch']);
    const index=await js('const p=app.activeDocument.pages.item(2);return p.pageItems.everyItem().getElements().findIndex(i=>i.id==='+rect.id+')');
    await call('apply_color',{pageIndex:2,objectIndex:index,colorName:'Paper',colorType:'STROKE'});
    assert.deepEqual((await inspect()).slice(5),[inkName,'Paper']);
    await call('apply_color',{pageIndex:2,itemId:oval.id,colorName:'Legacy Red',colorType:'FILL'});
    assert.equal(await js('return app.activeDocument.ovals.itemByID('+oval.id+').fillColor.name'),'Legacy Red');
    assert.deepEqual(await js('return [app.polygonPreferences.numberOfSides,app.polygonPreferences.insetPercentage,String(app.scriptPreferences.measurementUnit)]'),prior);
    await call('save_document',{filePath});
    await call('close_document',{});id=null;
    id=(await call('open_document',{filePath})).documentId;
    assert.deepEqual((await inspect()).slice(4),[64,inkName,'Paper']);
    assert.equal(await js('return String(app.activeDocument.colors.itemByName('+JSON.stringify(inkName)+').model)'),'SPOT');
    console.log('Verified actual vertices, dimensions, all corners, independent stroke weight, process/spot colors, styles, rollback and persisted INDD.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:4,retryDelay:150});}
}
