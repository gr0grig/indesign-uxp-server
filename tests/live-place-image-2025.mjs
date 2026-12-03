import assert from 'node:assert/strict';
import {mkdtemp,rm,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {execFileSync} from 'node:child_process';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'image-placement-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request=(name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply=await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const message = JSON.parse(reply.content[0].text);
    return message.details ?? message.result;
}
const js=code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir=await mkdtemp(join(tmpdir(),'indesign-placed-'));
const filePath=join(dir,'Рисунок 2 к 1.png');
const size=b=>[b[3]-b[1],b[2]-b[0]];
const near=(a,b,tolerance=0.025)=>{assert.equal(a.length,b.length);a.forEach((v,i)=>assert(Math.abs(v-b[i])<tolerance,JSON.stringify([a,b])))};
let id;
try {
    execFileSync('python',['-c','import sys;from PIL import Image;Image.new("RGB",(120,60),"tomato").save(sys.argv[1],dpi=(100,100))',filePath],{windowsHide:true});
    id=await js("const d=app.documents.add();d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;d.objectStyles.add({name:'Иллюстрация'});return d.id");
    const place={filePath,x:10,y:15,width:40,height:40,pageIndex:2,applyObjectStyle:'Иллюстрация'};
    for (const [mode,scale,expected,frame] of [
        ['PROPORTIONALLY',100,[40,20],[40,40]],['FILL_FRAME',100,[80,40],[40,40]],
        ['FIT_CONTENT',100,[40,40],[40,40]],['PROPORTIONALLY',150,[60,30],[40,40]],
        ['FIT_FRAME',50,[15.24,7.62],[15.24,7.62]]
    ]) {
        const placed=await call('place_image',{...place,fitMode:mode,scale});
        assert.equal(placed.pageIndex,2);assert.equal(placed.linkStatus,'NORMAL');
        near(size(placed.frameBoundsMm),frame);near(size(placed.graphicBoundsMm),expected);
        const info=await call('get_image_info',{pageIndex:2,graphicId:placed.graphicId});assert(info.includes('Рисунок 2 к 1.png'));
        const native=await js('const p=app.activeDocument.pages.item(2),r=p.rectangles.itemByID('+placed.frameId+');return {style:r.appliedObjectStyle.name,path:r.allGraphics[0].itemLink.filePath,offset:[r.geometricBounds[0]-p.bounds[0],r.geometricBounds[1]-p.bounds[1]]}');
        assert.equal(native.style,'Иллюстрация');assert.equal(native.path,filePath);near(native.offset,[15,10]);
        await js('app.activeDocument.rectangles.itemByID('+placed.frameId+').remove();return true');
    }
    const embedded=await call('place_image',{...place,linkImage:false});
    assert.equal(embedded.linkStatus,'LINK_EMBEDDED');
    const before=await js('return app.activeDocument.rectangles.length');
    const invalid=join(dir,'broken.png');await writeFile(invalid,'invalid data');
    assert((await request('place_image',{...place,filePath:invalid})).isError);
    assert((await request('place_image',{...place,applyObjectStyle:'missing'})).isError);
    assert.equal(await js('return app.activeDocument.rectangles.length'),before);
    const indd=join(dir,'Иллюстрация.indd');
    await call('save_document',{filePath:indd});await call('close_document',{});id=null;
    await rm(filePath);
    const opened=await call('open_document',{filePath:indd});id=opened.documentId;
    assert.deepEqual(opened.linkIssues,[]);
    const check=await js('const g=app.activeDocument.allGraphics[0];return [g.parentPage.documentOffset,String(g.itemLink.status),g.actualPpi]');
    assert.equal(check[0],2);assert.equal(check[1],'LINK_EMBEDDED');near(check[2],[100,100],1);
    console.log('Verified four fitting modes, image scaling, page-relative frame origin, object style, linked and embedded data, failed imports, and reopen without the PNG.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();try{await rm(dir,{recursive:true,maxRetries:3,retryDelay:150});}catch(error){console.error('Temporary image test files:',dir,error.code);}}
}
