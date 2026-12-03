import assert from 'node:assert/strict';
import {mkdtemp, rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'navigation-test',version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
const request = (name,args)=>client.callTool({name,arguments:args});
async function call(name,args) {
    const reply = await request(name,args);
    assert(!reply.isError,reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code=>call('execute_indesign_code',{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
const dir = await mkdtemp(join(tmpdir(),'indesign-navigation-'));
const filePath = join(dir,'Навигация.indd');
let id;
const close=()=>js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
const getLinks=async(options={})=>(await call('get_document_hyperlinks',options)).hyperlinks;
const sections=async()=>(await call('get_document_sections',{})).sections;
const link=args=>call('create_document_hyperlink',args);
const section=args=>call('create_document_section',args);
try {
    id=await js("const d=app.documents.add();d.documentPreferences.facingPages=false;d.documentPreferences.pagesPerDocument=6;return d.id");
    const storyId=await js("const d=app.activeDocument;const words=['Сайт 👋 [1]. Сайт 👋 [1]. Раздел. Глава. Ещё. URL2. Якорь.','Другой текст. Сайт 👋 [1].'];const ids=words.map((contents,i)=>d.pages.item(i).textFrames.add({contents,geometricBounds:[12,12,100,100]}).parentStory.id);return ids[0]");
    const first=(await sections())[0];
    const roman=await section({startPage:0,sectionPrefix:'В-',startNumber:3,numberingStyle:'ROMAN_LOWER',includeSectionPrefix:true});
    assert.equal(roman.id,first.id);assert.equal(roman.pageLabel,'В-iii');
    for (const [numberingStyle,label] of [['ROMAN_UPPER','IV'],['LETTER_UPPER','D'],['LETTER_LOWER','d'],['ARABIC','4']]){
        const s=await section({startPage:2,startNumber:4,numberingStyle});assert.equal(s.pageLabel,label);
    }
    const names=()=>js('return app.activeDocument.pages.everyItem().name');
    assert.deepEqual(await names(),['В-iii','В-iv','4','5','6','7']);
    assert.equal((await sections()).length,2);
    for(const args of [{startPage:-1},{startPage:6},{startPage:0,startNumber:0}])assert((await request('create_document_section',args)).isError);
    const count=()=>js('const d=app.activeDocument;return [d.hyperlinks.length,d.hyperlinkTextSources.length,d.hyperlinkURLDestinations.length,d.hyperlinkPageDestinations.length,d.hyperlinkTextDestinations.length]');
    const sourceText='Сайт 👋 [1].',destination='https://example.org/navigation';
    for(const args of [{sourceText,destination},{sourceText:'absent',destination},{sourceText:'Раздел',linkType:'PAGE',pageIndex:10},{sourceText:'Раздел',linkType:'TEXT',destination:'absent'}])assert((await request('create_document_hyperlink',args)).isError);
    assert.deepEqual(await count(),[0,0,0,0,0]);
    const url=await link({sourceText,sourceStoryId:storyId,sourceOccurrence:1,destination});
    assert.equal(url.sourceText,sourceText);assert.equal(url.sourceStoryId,storyId);assert.equal(url.url,destination);
    const page=await link({sourceText:'Раздел',linkType:'PAGE',pageIndex:2});
    const anchored=await link({sourceText:'Глава',linkType:'TEXT',destination:'Якорь'});
    await link({sourceText:'Ещё',linkType:'TEXT',destination:'Якорь'});
    await link({sourceText:'URL2',destination});
    await link({sourceText:'Другой текст',linkType:'PAGE',destination:'4'});
    assert.deepEqual(await count(),[6,6,1,1,1]);
    assert((await request('create_document_hyperlink',{sourceText:'Раздел',destination:'https://duplicate.example/'})).isError);
    assert.deepEqual(await count(),[6,6,1,1,1]);
    const check=async()=>{
        const all=await getLinks();assert.equal(all.length,6);
        assert.equal(all.find(x=>x.id===page.id).pageIndex,2);assert.equal(all.find(x=>x.id===anchored.id).anchor,'Якорь');
        assert.equal(all.find(x=>x.id===url.id).url,destination);
        assert.deepEqual(await names(),['В-iii','В-iv','4','5','6','7']);
        const checkText=await js("const d=app.activeDocument,a=d.hyperlinkTextDestinations.itemByName('Якорь').destinationText,story=a.parentStory,r=d.hyperlinks.itemByID("+url.id+").source.sourceText;return [String(story.characters.itemByRange(a.index+1,a.index+5).contents),r.index,r.contents]");
        assert.equal(checkText[0],'Якорь');assert(checkText[1]>5);assert.equal(checkText[2],sourceText);
        for (const entry of await getLinks({includeSources:false,includeDestinations:false})) assert.deepEqual(Object.keys(entry).sort(),['id','name']);
    };
    await check();
    await call('save_document',{filePath});await close();id=null;
    id=(await call('open_document',{filePath})).documentId;await check();
    console.log('Verified URL, page and text links, literal repeated source text, destination reuse, all five numbering styles and navigation after reopening INDD.');
}finally{try{if(id)await close();}finally{await client.close();await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}}
