import {execFileSync} from 'node:child_process';
import assert from 'node:assert/strict';
import {mkdtemp, rm, readFile,rename} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'xml-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-xml-test-'));
const filePath = join(dir,'Структура.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const png=join(dir,'пример фото.png'),out=join(dir,'Материал.xml');
const inspect=(args={})=>call('get_document_xml_structure',args);
try {
    execFileSync('python',['-c','from PIL import Image;import sys;Image.new("RGB",(21,13),(110,50,80)).save(sys.argv[1])',png]);
    id=await js("return app.documents.add().id");
    const q=JSON.stringify;
    const ids=await js("const d=app.activeDocument,root=d.xmlElements.firstItem(),p=d.pages.firstItem();const group=root.xmlElements.add(d.xmlTags.add('article'));group.xmlAttributes.add('code','Т-19');const tag=d.xmlTags.add('body'),pt=d.xmlTags.add('photo');const style=d.paragraphStyles.add({name:'Текст'}),em=d.characterStyles.add({name:'Акцент'});const frame=p.textFrames.add({contents:'Важный текст & буквы',geometricBounds:[4,4,50,80]});frame.parentStory.paragraphs.firstItem().appliedParagraphStyle=style;frame.parentStory.characters.itemByRange(0,5).appliedCharacterStyle=em;const t=group.xmlElements.add(tag,frame.parentStory);const tail=group.xmlElements.add(tag);tail.contents='Второй абзац';const r=p.rectangles.add({geometricBounds:[60,4,90,35]});await r.place("+q(png)+");const im=group.xmlElements.add(pt,r.images.firstItem());im.xmlAttributes.add('alt','Подпись');group.xmlComments.add('Редактор');return [root.id,group.id,t.id,tail.id,im.id]");
    const found=await inspect();assert.equal(found.rootCount,1);assert.equal(found.elementCount,5);
    const root=found.elements[0],article=root.children[0];
    assert.deepEqual([root.id,article.id,...article.children.map(x=>x.id)],ids);
    assert.deepEqual(article.children.map(x=>x.tag),['body','body','photo']);
    assert.equal(article.children[1].text,'Второй абзац');
    assert.deepEqual(article.attributes,[{name:'code',value:'Т-19'}]);
    assert((await inspect({includeElements:false})).elements===null);
    assert((await inspect({includeTags:false})).tags===null);
    const readXml=()=>JSON.parse(execFileSync('python',['-X','utf8','-c',`import json,sys,xml.etree.ElementTree as E
from pathlib import Path
from urllib.parse import unquote
p=Path(sys.argv[1]);doc=E.parse(p);article=doc.find("./article");body=article.findall("body");im=article.find("photo");h=im.get("href");aid="{http://ns.adobe.com/AdobeInDesign/4.0/}"
print(json.dumps(dict(code=article.get("code"),tags=[e.tag for e in article],text=["".join(b.itertext()) for b in body],href=h,valid=(p.parent/unquote(h.removeprefix("file://"))).is_file() if h else False,pstyle=body[0].get(aid+"pstyle"),emphasis=["".join(x.itertext()) for x in body[0].iter() if x.get(aid+"cstyle")=="Акцент"],alt=im.get("alt"),comment="<!--Редактор-->" in p.read_text("utf-8"))))`,out],{encoding:'utf8'}));
    for (const [includeImages,includeStyles] of [[true,true],[false,true],[true,false],[false,false]]) {
        const exported=await call('export_document_xml',{filePath:out,includeImages,includeStyles});
        assert.equal(exported.images.length,Number(includeImages));
        const v=readXml();
        assert.equal(v.code,'Т-19');assert.equal(v.alt,'Подпись');assert(v.comment);
        assert.deepEqual(v.tags,['body','body','photo']);assert.deepEqual(v.text,['Важный текст & буквы','Второй абзац']);
        assert.equal(v.valid,includeImages);assert.equal(!!v.href,includeImages);assert.equal(v.pstyle,includeStyles?'Текст':null);
        assert.deepEqual(v.emphasis,includeStyles?['Важный']:[]);
        if(includeImages) {
            assert.deepEqual(await readFile(exported.images[0]),await readFile(png));
            const imported=await js("const I=require('indesign'),d=app.documents.add(false),prefs=app.scriptPreferences,ui=prefs.userInteractionLevel;try{prefs.userInteractionLevel=I.UserInteractionLevels.NEVER_INTERACT;await d.importXML("+q(out)+");const im=d.xmlElements.firstItem().xmlElements.firstItem().xmlElements.item(2),r=d.pages.firstItem().rectangles.add({geometricBounds:[4,4,50,80]});r.placeXML(im);return [r.allGraphics.length,String(d.links.firstItem().status)]}finally{d.close(I.SaveOptions.NO);prefs.userInteractionLevel=ui}");
            assert.deepEqual(imported,[1,'NORMAL']);
        }
    }
    const before=await readFile(out);
    await rename(png,png+'.away');
    try {assert((await request('export_document_xml',{filePath:out})).isError);assert.deepEqual(await readFile(out),before);}
    finally {await rename(png+'.away',png);}
    assert.equal(await js("const d=app.activeDocument;return d.id"),id);
    assert.deepEqual((await inspect()).elements,found.elements);
    console.log('Verified nested XML, repeated tags, attributes, all four export combinations, styles, portable image bytes, source preservation and failed export rollback.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
