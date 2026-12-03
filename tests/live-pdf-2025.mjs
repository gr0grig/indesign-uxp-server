import {execFileSync} from 'node:child_process';
import assert from 'node:assert/strict';
import {mkdtemp,rm,copyFile,readFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'pdf-export-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args) => client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    if (reply.isError) console.error(name,reply.content[0].text);
    assert(!reply.isError,reply.content[0].text);
    const msg = JSON.parse(reply.content[0].text);
    return msg.details ?? msg.result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-pdf-test-'));
let id;
const output=join(dir,'В печать.pdf');
const options={filePath:output};
const inspect=()=>JSON.parse(execFileSync('python',['-c',
    'import pymupdf as p,sys,json;d=p.open(sys.argv[1]);print(json.dumps([dict(text=x.get_text(),media=list(x.mediabox),bleed=list(x.bleedbox),trim=list(x.trimbox)) for x in d]))',output],{encoding:'utf8',windowsHide:true}));
const mm=pt=>pt*25.4/72;
const size=b=>[mm(b[2]-b[0]),mm(b[3]-b[1])];
const near=(actual,expected)=>actual.forEach((v,i)=>assert(Math.abs(v-expected[i])<0.03,JSON.stringify([actual,expected])));
try {
    id=await js("const d=app.documents.add(),p=d.documentPreferences;p.facingPages=true;p.pageWidth='130 mm';p.pageHeight='180 mm';p.pagesPerDocument=3;p.documentBleedUniformSize=true;p.documentBleedTopOffset='3 mm';return d.id");
    for(let i=0;i<3;i++) {
        await call('create_text_frame',{pageIndex:i,x:15,y:26,width:100,height:40,content:'Полоса '+(i+1),fontSize:24});
        await call('create_rectangle',{pageIndex:i,x:15,y:54,width:50,height:5,strokeWidth:0,fillColor:'#265589'});
    }
    const settings=()=>js("const p=app.pdfExportPreferences.properties;return {preferences:Object.fromEntries(Object.keys(p).filter(k=>k!=='parent').map(k=>[k,String(p[k])])),presets:app.pdfExportPresets.everyItem().getElements().map(s=>s.name)}");
    const before=await settings();
    await call('export_pdf',{...options,pages:'+2-+3',includeBleed:true,includeMarks:true,presetName:'[PDF/X-4:2008]'});
    let pages=inspect();assert.equal(pages.length,2);
    pages.forEach((p,i)=>{
        assert(p.text.includes('Полоса '+(i+2)),p.text);near(size(p.trim),[130,180]);near(size(p.bleed),[136,186]);
        assert(size(p.media)[0]>136 && size(p.media)[1]>186);
    });
    const metadata=execFileSync('pdfinfo',['-meta',output],{encoding:'utf8',windowsHide:true});
    assert(metadata.includes('PDF/X-4'),metadata.slice(-500));
    const stem=join(dir,'proof');
    execFileSync('pdftoppm',['-f','1','-l','1','-singlefile','-r','72','-png',output,stem],{windowsHide:true});
    if(process.argv[2]) await copyFile(stem+'.png',process.argv[2]);
    assert.deepEqual(await settings(),before);
    await call('export_pdf',{...options,quality:'SCREEN'});
    pages=inspect();assert.equal(pages.length,3);pages.forEach(p=>{near(size(p.trim),[130,180]);near(size(p.media),[130,180]);});
    await call('export_pdf',{...options,spreads:true,quality:'PRESS'});
    pages=inspect();assert.equal(pages.length,2);
    near(size(pages[1].trim),[260,180]);
    assert(pages[1].text.includes('Полоса 2') && pages[1].text.includes('Полоса 3'));
    const existing=await readFile(output);
    assert((await request('export_pdf',{...options,presetName:'absent preset'})).isError);
    assert((await request('export_pdf',{...options,pages:'+99'})).isError);
    assert((await readFile(output)).equals(existing));
    assert.deepEqual(await settings(),before);
    console.log('Verified PDF/X range, print marks, 3 mm bleed, per-page boxes, reader spread, text and render, preserved preferences and previous output after failed export.');
} finally {
    try {if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');}
    finally {await client.close();await rm(dir,{recursive:true,maxRetries:4,retryDelay:150});}
}
