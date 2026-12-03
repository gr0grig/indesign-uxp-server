import assert from 'node:assert/strict';
import {mkdtemp, rm, writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'data-merge-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-data-merge-'));
const filePath = join(dir,'Карточки.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const csv=join(dir,'Данные.csv'),xml=join(dir,'Данные.xml'),tsv=join(dir,'Данные.tsv');
const merge=(path,options={})=>call('data_merge',{dataSource:path,targetPage:1,...options});
const contents=()=>js("return app.activeDocument.pages.everyItem().getElements().map(p=>p.textFrames.firstItem().contents)");
const template='<<Имя>> / <<Город, страна>> / <<Имя>>';
try {
    id=await js("const d=app.documents.add();d.documentPreferences.facingPages=false;d.documentPreferences.pagesPerDocument=4;return d.id");
    await js("const d=app.activeDocument,vals="+JSON.stringify(['Обложка',template,template,'Выходные данные'])+"; const style=d.characterStyles.add({name:'Данные',tracking:75});vals.forEach((s,i)=>{const f=d.pages.item(i).textFrames.add({contents:s,geometricBounds:[10,10,110,120]});if(i===1||i===2)f.parentStory.characters.itemByRange(0,6).appliedCharacterStyle=style;});return true");
    const initial=await contents();
    await writeFile(csv,'\ufeffИмя,"Город, страна"\r\nАнна,"Москва, РФ"\r\n"Иван ""Иваныч""","Две\nстроки"\r\nСофья,Уфа\r\n');
    assert((await request('data_merge',{dataSource:csv,targetPage:1})).isError);
    assert.deepEqual(await contents(),initial);
    await writeFile(tsv,'Имя\tНет поля\nА\tБ\nЕ\tЖ\nЗ\tИ\n');
    assert((await request('data_merge',{dataSource:tsv,targetPage:1,createNewPages:true})).isError);
    assert.deepEqual(await contents(),initial);
    const result=await merge(csv,{createNewPages:true});
    assert.equal(result.records,3);assert.equal(result.replacements,9);assert.equal(result.pagesAdded,1);assert.equal(result.pagesRemoved,0);
    const expected=['Обложка','Анна / Москва, РФ / Анна','Иван "Иваныч" / Две\rстроки / Иван "Иваныч"','Софья / Уфа / Софья','Выходные данные'];
    assert.deepEqual(await contents(),expected);
    assert.equal(await js("return app.activeDocument.pages.item(3).textFrames.firstItem().parentStory.characters.firstItem().appliedCharacterStyle.name"),'Данные');
    await js('app.activeDocument.undo();return true');
    assert.deepEqual(await contents(),initial);
    await writeFile(xml,'<?xml version="1.0"?><records><record Имя="Вера"><Город>Казань &amp; область</Город></record></records>');
    await js("const d=app.activeDocument;for(let i=1;i<=2;i++)d.pages.item(i).textFrames.firstItem().contents='<<Имя>> / <<Город>>';return true");
    const out=await merge(xml,{removeUnusedPages:true});
    assert.equal(out.pagesRemoved,1);assert.equal(out.pagesAdded,0);assert.equal(out.replacements,2);
    const final=['Обложка','Вера / Казань & область','Выходные данные'];assert.deepEqual(await contents(),final);
    await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;assert.deepEqual(await contents(),final);
    await close();id=null;
    id=await js("const d=app.documents.add();d.documentPreferences.facingPages=false;return d.id");
    const seed=join(dir,'seed.csv');
    await writeFile(seed,'Name,Town\r\nJane,York\r\n');
    const nativeSetup="(function(){var d=app.activeDocument,m=d.dataMergeProperties,p=d.pages[0],f=p.textFrames.add({geometricBounds:[10,10,90,90]});m.selectDataSource(File("+JSON.stringify(seed)+"));d.dataMergeTextPlaceholders.add(f.parentStory,f.insertionPoints[0],m.dataMergeFields[0]);return true})()";
    await js('return app.doScript('+JSON.stringify(nativeSetup)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
    await writeFile(csv,'Name,Town\r\nАнна,Москва\r\nИван,Лондон\r\n','utf8');
    assert((await request('data_merge',{dataSource:tsv})).isError);
    assert.equal(await js('return app.activeDocument.id'),id);
    const native=await call('data_merge',{dataSource:csv});
    assert.equal(native.mode,'native');assert.equal(native.templateDocumentId,id);assert.notEqual(native.documentId,id);
    try {
        assert.equal(native.pages,2);
        assert.deepEqual(await contents(),['Анна','Иван']);
        assert.deepEqual(await js('const d=app.documents.itemByID('+id+');return [d.dataMergeTextPlaceholders.length,d.pages.length,d.pages.firstItem().textFrames.firstItem().contents]'),[1,1,'<<Name>>']);
        assert.equal(await js("return Array.from(app.activeDocument.links.everyItem().getElements()).filter(l=>String(l.status)==='LINK_MISSING').length"),0);
    } finally {await js('app.documents.itemByID('+native.documentId+').close(require("indesign").SaveOptions.NO);return true');}

    console.log('Verified CSV and XML merges, page duplication, quoted multilingual fields, rich text, unused template pages, rollback, undo, reopened INDD and native Data Merge into a separate document.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
