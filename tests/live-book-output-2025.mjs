import assert from 'node:assert/strict';
import {mkdtemp,rm,readFile,rename} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'book-output-test',version:'1'});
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
const pdf=join(dir,'Вся книга.pdf'), epub=join(dir,'Вся книга.epub'), html=join(dir,'Вся книга.html');
const asset=join(dir,'Иллюстрация.tif');
const {execFileSync}=await import('node:child_process');
const markers=['Chapter 1 Page 1','Chapter 1 Page 2','Chapter 2 Page 1','Chapter 2 Page 2'];
const inspectPdf=file=>JSON.parse(execFileSync('python',['-c',
    'import fitz,sys,json,re;d=fitz.open(sys.argv[1]);print(json.dumps([" ".join(re.findall(r"Chapter [0-9]+ Page [0-9]+",p.get_text())) for p in d]))',file],{encoding:'utf8'}));
const closeDoc=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
try {
    const initial=(await call('list_books',{})).books;
    execFileSync('python',['-c','from PIL import Image;import sys;Image.new("CMYK",(600,600),(180,20,90,10)).save(sys.argv[1],dpi=(300,300))',asset]);
    const chapters=[];
    for (let i=0;i<2;i++) {
        id=await js("const d=app.documents.add();d.documentPreferences.facingPages=false;d.documentPreferences.pagesPerDocument=2;return d.id");
        for (let j=0;j<2;j++) await call('create_text_frame',{pageIndex:j,x:20,y:20,width:130,height:30,content:markers[2*i+j]});
        if (!i) await call('place_image',{pageIndex:0,filePath:asset,x:20,y:60,width:25,height:25});
        const filePath=join(dir,'Глава '+(i+1)+'.indd');chapters.push(filePath);
        await call('save_document',{filePath});await closeDoc();id=null;
    }
    await call('create_book',{filePath:bookPath});created=true;
    for(const documentPath of chapters) await call('add_document_to_book',{...selector,documentPath});
    const openBooks=(await call('list_books',{})).books;
    const ps=join(dir,'Книга.ps');
    for (const printerPreset of ['DEFAULT_VALUE','CUSTOM','[Default]']) {
        await call('print_book',{...selector,outputPath:ps,printerPreset});
        const postscript=await readFile(ps,'latin1');
        assert(postscript.startsWith('%!PS-Adobe-'));
        assert.equal((postscript.match(/^%%Page: /gm)??[]).length,4);
        assert(postscript.includes('%%EOF'));
    }
    const priorPrint=await readFile(ps);
    assert((await request('print_book',{...selector,outputPath:ps,printerPreset:'Missing print preset'})).isError);
    assert.deepEqual(await readFile(ps),priorPrint);
    assert.deepEqual((await call('list_books',{})).books,openBooks);
    await call('export_book',{...selector,outputPath:pdf,format:'PDF'});
    assert.deepEqual(inspectPdf(pdf),markers);
    await call('export_book',{...selector,outputPath:epub,format:'EPUB'});
    const ep=execFileSync('python',['-c',[
        'from zipfile import ZipFile','import sys,posixpath as p,xml.etree.ElementTree as E;from urllib.parse import unquote',
        'z=ZipFile(sys.argv[1]);opf=E.fromstring(z.read("META-INF/container.xml")).find(".//{*}rootfile").get("full-path");root=E.fromstring(z.read(opf))',
        'items={a.get("id"):a.get("href") for a in root.findall(".//{*}manifest/{*}item")}',
        'for s in root.findall(".//{*}spine/{*}itemref"): print(" ".join(E.fromstring(z.read(p.join(p.dirname(opf),unquote(items[s.get("idref")])))).itertext()).encode("ascii","ignore").decode())'
        ].join('\n'),epub],{encoding:'utf8'});
    let previous=-1;for (const marker of markers){const at=ep.indexOf(marker);assert(at>previous,ep);previous=at;}
    id=(await call('open_document',{filePath:chapters[0]})).documentId;
    const wasModified=await js('return app.activeDocument.modified');
    const page=await call('export_book',{...selector,outputPath:html,format:'HTML'});
    assert.equal(await js('return app.activeDocument.id'),id);assert.equal(await js('return app.activeDocument.modified'),wasModified);
    const index=await readFile(html,'utf8');
    assert(index.indexOf('chapter-1.html')>=0 && index.indexOf('chapter-1.html')<index.indexOf('chapter-2.html'));
    for (let i=0;i<2;i++) {
        const body=await readFile(join(page.assets,'chapter-'+(i+1)+'.html'),'utf8');
        assert(body.includes(markers[i*2])&&body.includes(markers[i*2+1]),body);
        if (!i) {
            const src=/<img[^>]+src="([^"]+)"/i.exec(body)?.[1];
            assert(src && (await readFile(join(page.assets,decodeURIComponent(src)))).length>0);
        }
    }
    assert.deepEqual((await call('list_books',{})).books,openBooks);
    await js("app.activeDocument.pages.item(0).textFrames.item(0).contents='Chapter 9 Page 9';return true");
    const changeBook='var b=app.books.itemByName('+JSON.stringify('Две главы.indb')+');b.label="Unsaved edition";';
    await js('app.doScript('+JSON.stringify(changeBook)+',require("indesign").ScriptLanguage.JAVASCRIPT);return true');
    const edited=join(dir,'Изменения.pdf');
    await call('export_book',{...selector,outputPath:edited,format:'PDF'});
    assert.deepEqual(inspectPdf(edited),['Chapter 9 Page 9',...markers.slice(1)]);
    assert.equal(await js('return app.activeDocument.modified'),true);
    assert((await call('list_books',{})).books.find(b=>b.filePath===bookPath).modified);
    await js('app.doScript('+JSON.stringify(changeBook+'b.printPreferences.sequence=Sequences.EVEN;')+',require("indesign").ScriptLanguage.JAVASCRIPT);return true');
    await call('print_book',{...selector,outputPath:ps,printerPreset:'CUSTOM'});
    assert.equal(((await readFile(ps,'latin1')).match(/^%%Page: /gm)??[]).length,2);
    await closeDoc();id=null;
    await call('close_book',{...selector,saveOptions:'DISCARD'});created=false;
    const pack=join(dir,'Комплект');
    const options={...selector,outputPath:pack,copyingFonts:false,includePdf:true,includeIdml:true};
    const result=await call('package_book',options);
    assert.deepEqual((await call('list_books',{})).books,initial);
    assert.equal(result.files.filter(f=>f.endsWith('.idml')).length,2);
    assert.deepEqual(inspectPdf(result.files.find(f=>f.endsWith('.pdf'))),markers);
    assert((await request('package_book',options)).isError);
    const moved=join(dir,'Перенесено');await rename(pack,moved);
    for(const source of [...chapters,asset])await rename(source,source+'.hold');
    const movedBook=join(moved,'Две главы.indb');
    const info=await call('get_book_info',{bookPath:movedBook});
    for (const [i,c] of info.contents.entries()) {
        assert.equal(c.filePath,join(moved,'Глава '+(i+1)+'.indd'));
        const chapter=await call('open_document',{filePath:c.filePath});id=chapter.documentId;
        assert.deepEqual(chapter.linkIssues,[]);
        if (!i) assert.equal(await js('return app.activeDocument.links.item(0).filePath'),join(moved,'Links','Иллюстрация.tif'));
        await closeDoc();id=null;
    }
    const before=await readFile(pdf);
    assert((await request('export_book',{...selector,outputPath:pdf,format:'PDF'})).isError);
    assert.deepEqual(await readFile(pdf),before);
    assert.deepEqual((await call('list_books',{})).books,initial);
    console.log('Verified four ordered PDF pages, EPUB spine, HTML chapter assets, open-source ownership, packaged IDML and PDF, movable INDB and linked image, collision handling and failed-export rollback.');
} finally {
    try {if(id)await closeDoc();if(created)await call('close_book',{bookPath,saveOptions:'DISCARD'});}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
