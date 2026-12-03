import assert from 'node:assert/strict';
import {mkdtemp,rm,readFile,rename,copyFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'book-preflight-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-book-test-'));
let id,created=false;
const bookPath=join(dir,'Две главы.indb');
const selector={bookPath};
const pdf=join(dir,'Отчёт.pdf'), txt=join(dir,'Отчёт.txt');
const {execFileSync}=await import('node:child_process');
const pdfText=file=>JSON.parse(execFileSync('python',['-c','import fitz,sys,json;d=fitz.open(sys.argv[1]);print(json.dumps([p.get_text() for p in d]))',file],{encoding:'utf8'}));
const closeDoc=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
try {
    const initial=(await call('list_books',{})).books;
    const sources=[];
    const asset=join(dir,'Рисунок.png');await copyFile(resolve('../preview.png'),asset);
    for(const name of ['Первая глава','Вторая глава']) {
        id=await js("const d=app.documents.add();d.documentPreferences.facingPages=false;d.documentPreferences.pagesPerDocument=2;return d.id");
        await call('create_text_frame',{pageIndex:1,x:10,y:15,width:100,height:15,content:'Короткая строка'});
        if (sources.length===1) await call('place_image',{pageIndex:0,filePath:asset,x:12,y:15,width:60,height:40});
        const filePath=join(dir,name+'.indd');sources.push(filePath);await call('save_document',{filePath});await closeDoc();id=null;
    }
    await call('create_book',{filePath:bookPath});created=true;
    for(const documentPath of sources)await call('add_document_to_book',{...selector,documentPath});
    const books=(await call('list_books',{})).books;
    const clean=await call('preflight_book',selector);
    assert(clean.isValid);assert.equal(clean.chapters.length,2);
    assert(clean.chapters.every(c=>c.profile==='[Basic]' && !c.findings.length));
    assert.deepEqual((await call('list_books',{})).books,books);
    id=(await call('open_document',{filePath:sources[0]})).documentId;
    await js("const d=app.activeDocument,p=d.pages.item(1);const f=p.textFrames.item(0);f.contents='Переполнение '.repeat(400);return true");
    const count=await js('return app.preflightProcesses.length');
    const invalid=await call('preflight_book',{...selector,outputPath:pdf});
    assert.equal(invalid.isValid,false);assert.equal(invalid.chapters[1].isValid,true);
    const overset=invalid.chapters[0].findings.find(f=>/overset/i.test(f.problem));assert(overset,JSON.stringify(invalid));
    assert.equal(overset.page,'2');
    assert.equal(invalid.outputPath,pdf);
    const pages=pdfText(pdf);assert.equal(pages.length,invalid.reportPages);
    for(const term of ['Первая глава','Вторая глава','Overset','Стр. 2','Замечаний нет'])assert(pages.join(' ').includes(term),term+' '+pages);
    assert.equal(await js('return app.activeDocument.id'),id);assert(await js('return app.activeDocument.modified'));
    assert.equal(await js('return app.preflightProcesses.length'),count);
    await js("const d=app.activeDocument,hidden=d.layers.add({name:'Hidden check'});d.pages.item(1).textFrames.item(0).itemLayer=hidden;hidden.visible=false;return true");
    assert((await call('preflight_book',selector)).isValid);
    const changeLayers=value=>js('app.doScript('+JSON.stringify('app.books.itemByName("Две главы.indb").preflightBookOptions.preflightWhichLayers=PreflightLayerOptions.'+value)+',require("indesign").ScriptLanguage.JAVASCRIPT);return true');
    await changeLayers('PREFLIGHT_ALL_LAYERS');
    assert.equal((await call('preflight_book',selector)).isValid,false);
    await changeLayers('PREFLIGHT_VISIBLE_PRINTABLE_LAYERS');
    await js("app.activeDocument.layers.itemByName('Hidden check').visible=true;return true");
    const defect=await call('preflight_book',{...selector,outputPath:txt});
    assert.equal(defect.isValid,false);assert((await readFile(txt,'utf8')).replaceAll('\r\n','\n').includes(overset.problem.replaceAll('\r\n','\n')));
    assert.equal(await js("const s=app.activeDocument.pages.item(1).textFrames.item(0).parentStory;s.contents='Исправлено';s.recompose();return s.overflows"),false);
    const repaired=await call('preflight_book',{...selector,outputPath:pdf});assert(repaired.isValid,JSON.stringify(repaired));
    assert(pdfText(pdf).join(' ').includes('Все главы прошли проверку.'));
    await js("const p=app.activeDocument.pages.item(1);for(let i=0;i<32;i++)p.textFrames.add({geometricBounds:[20,20,22,25],contents:'long story '+i+' repeated '.repeat(60)});return true");
    const many=await call('preflight_book',{...selector,outputPath:pdf});assert(many.reportPages>1,JSON.stringify(many.reportPages));
    assert.equal(pdfText(pdf).length,many.reportPages);
    const before=await readFile(pdf);
    assert((await request('preflight_book',{bookPath:join(dir,'absent.indb'),outputPath:pdf})).isError);
    assert.deepEqual(await readFile(pdf),before);
    await closeDoc();id=null;await call('close_book',{...selector,saveOptions:'DISCARD'});created=false;
    await rename(asset,asset+'.hold');
    const brokenLink=await call('preflight_book',selector);
    assert(!brokenLink.chapters[1].isValid,JSON.stringify(brokenLink.chapters[1]));
    assert(brokenLink.chapters[1].findings.some(f=>f.page && /missing/i.test(f.problem)),JSON.stringify(brokenLink.chapters[1]));
    await rename(sources[1],sources[1]+'.hold');
    const missing=await call('preflight_book',{...selector,outputPath:txt});
    assert.equal(missing.isValid,false);assert.equal(missing.chapters[1].findings[0].kind,'missingChapter');
    assert((await readFile(txt,'utf8')).includes(sources[1]));
    assert.deepEqual((await call('list_books',{})).books,initial);
    console.log('Verified clean, unsaved overset on page 2, repaired and missing chapters, multipage PDF and text reports, retained output and process ownership.');
} finally {
    try {if(id)await closeDoc();if(created)await call('close_book',{...selector,saveOptions:'DISCARD'});}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
