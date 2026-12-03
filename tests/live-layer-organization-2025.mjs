import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'layer-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-layer-test-'));
const filePath = join(dir,'Слои.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const get=async(args={})=>(await call('get_document_layers',args)).layers;
const organize=args=>call('organize_document_layers',args);
try {
    id=await js("return app.documents.add().id");
    const initial=await get();
    await organize({deleteEmptyLayers:true,sortLayers:true});assert.deepEqual(await get(),initial);
    const fixture=await js("const d=app.activeDocument,p=d.pages.firstItem(),m=d.masterSpreads.firstItem().pages.firstItem(),original=d.layers.firstItem();original.name='Ink';const cp=d.layers.add({name:'Ink (копия 2)'}),l2=d.layers.add({name:'Art 2'}),l10=d.layers.add({name:'Art 10'}),empty=d.layers.add({name:'Empty'});const r=p.rectangles.add(cp,{geometricBounds:[4,4,10,10]}),master=m.rectangles.add(l2,{geometricBounds:[10,10,20,20]}),guide=m.guides.add(l10,{location:8});d.activeLayer=cp;l2.locked=true;l10.visible=false;return {r:r.id,master:master.id,guide:guide.id,original:original.id,copy:cp.id}");
    const before=await get();
    assert.equal(before.find(x=>x.name==='Art 10').guideCount,1);
    assert.equal(before.find(x=>x.name==='Art 2').pageItemCount,1);
    assert(!(await get({includeHidden:false})).some(l=>l.name==='Art 10'));
    assert(!(await get({includeLocked:false})).some(l=>l.name==='Art 2'));
    assert.deepEqual((await organize({})).actions,[]);
    const flags={deleteEmptyLayers:true,mergeSimilarLayers:true,sortLayers:true};
    const check=async()=>{
        const layers=await get();assert.deepEqual(layers.map(l=>l.name),['Art 2','Art 10','Ink']);
        assert.equal(layers.find(l=>l.active).id,fixture.original);
        assert.equal(await js("return app.activeDocument.pages.firstItem().rectangles.itemByID("+fixture.r+").itemLayer.id"),fixture.original);
        assert.equal(layers[0].pageItemCount,1);assert.equal(layers[1].guideCount,1);
    };
    const result=await organize(flags);assert(result.actions.length>=2);
    await check();assert.deepEqual((await organize(flags)).actions,[]);
    await js('app.activeDocument.undo();return true');
    assert.deepEqual(await get(),before);
    await organize(flags);await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;await check();
    console.log('Verified layer filters, parent-page items and guides, name-based merge, natural stacking order, empty layer deletion, active layer, one-step undo and persistence.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
