import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'cleanup-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-cleanup-'));
const filePath = join(dir,'Очистка.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const options={removeHiddenElements:true,removeUnusedStyles:true,removeUnusedColors:true,removeUnusedLayers:true};
const cleanup=args=>call('cleanup_document',args);
try {
    id=(await call('create_document',{})).documentId;
    const fixture=await js(`const d=app.activeDocument,I=require('indesign'),p=d.pages.firstItem(),m=d.masterSpreads.firstItem().pages.firstItem(),keep=d.activeLayer;
        keep.name='Текст';const guide=d.layers.add({name:'Направляющие'});m.guides.add(guide,{location:8});
        d.layers.add({name:'Пустой'});const hidden=d.layers.add({name:'Скрытый'}),r=p.rectangles.add(hidden,{geometricBounds:[4,4,8,7]});hidden.visible=false;hidden.locked=true;
        const invisible=m.rectangles.add(keep,{geometricBounds:[6,6,9,10],visible:false});
        d.activeLayer=keep;const f=p.textFrames.add(keep,{contents:'Материал',geometricBounds:[10,10,110,160]});
        const base=d.paragraphStyles.add({name:'Базовый'}),used=d.paragraphStyles.add({name:'Основной',basedOn:base}),accent=d.characterStyles.add({name:'Выделение'});
        f.parentStory.paragraphs.firstItem().appliedParagraphStyle=used;f.parentStory.characters.firstItem().appliedCharacterStyle=accent;
        const t=f.parentStory.insertionPoints.lastItem().tables.add({bodyRowCount:2,columnCount:2});
        t.appliedTableStyle=d.tableStyles.add({name:'Таблица'});t.cells.firstItem().appliedCellStyle=d.cellStyles.add({name:'Ячейка'});
        const o=m.ovals.add(keep,{geometricBounds:[10,10,15,18]});o.appliedObjectStyle=d.objectStyles.add({name:'Маркер'});
        const ink=d.colors.add({name:'Печать',space:I.ColorSpace.CMYK,colorValue:[10,20,30,40]});o.fillColor=ink;
        d.colors.add({name:'Лишняя краска',space:I.ColorSpace.RGB,colorValue:[15,30,60]});
        for(const kind of ['paragraph','character','object','table','cell'])d[kind+'StyleGroups'].add({name:'Папка'})[kind+'Styles'].add({name:'Лишний'});
        return [r.id,invisible.id,f.id,o.id]`);
    const snapshot=()=>js(`const d=app.activeDocument;return {layers:d.layers.everyItem().name,swatches:d.swatches.everyItem().name,
        styles:['Paragraph','Character','Object','Table','Cell'].map(k=>d['all'+k+'Styles'].map(s=>s.name)),
        items:d.allPageItems.map(x=>x.id).sort(),guides:d.guides.length,text:d.pages.firstItem().textFrames.firstItem().contents}`);
    const before=await snapshot();
    assert.equal((await cleanup({})).removedItems,0);assert.deepEqual(await snapshot(),before);
    for(const flag of Object.keys(options)) {
        const trial=await cleanup({[flag]:true});assert(trial.removedItems>0,flag);
        await js('app.activeDocument.undo();return true');assert.deepEqual(await snapshot(),before,flag);
    }
    const result=await cleanup(options);assert(result.removedItems>=10);
    const check=async()=>{
        const s=await snapshot();
        assert(s.layers.includes('Текст') && s.layers.includes('Направляющие'));
        assert(!s.layers.includes('Пустой') && !s.layers.includes('Скрытый'));
        assert(s.swatches.includes('Печать') && !s.swatches.includes('Лишняя краска'));
        for(const group of s.styles)assert(!group.includes('Лишний'));
        for(const name of ['Основной','Базовый','Выделение','Таблица','Ячейка','Маркер'])assert(s.styles.flat().includes(name),name);
        assert.equal(s.guides,1);assert.deepEqual(s.items,[fixture[2],fixture[3]].sort());
        assert(s.text.includes('Материал'));
    };
    await check();
    assert.equal((await cleanup(options)).removedItems,0);
    await js('app.activeDocument.undo();return true');assert.deepEqual(await snapshot(),before);
    await cleanup(options);await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;await check();
    console.log('Verified four cleanup options independently and together, native style dependencies, hidden items, parent-page guides, one-step undo and reopened document.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
