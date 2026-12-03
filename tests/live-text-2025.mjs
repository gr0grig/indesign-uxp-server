import assert from 'node:assert/strict';
import {resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'text-spread-test', version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath, args:[resolve('../launch.mjs')]}));
const request = (name, args) => client.callTool({name, arguments:args});
async function call(name, args) {
    const reply = await request(name, args);
    assert(!reply.isError, reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code => call('execute_indesign_code', {code, dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
let id;
try {
    id = await js(`const I=require('indesign'), d=app.documents.add();
        d.documentPreferences.facingPages=true;d.documentPreferences.pagesPerDocument=3;
        d.viewPreferences.rulerOrigin=I.RulerOrigin.SPREAD_ORIGIN;
        d.viewPreferences.horizontalMeasurementUnits=I.MeasurementUnits.MILLIMETERS;
        d.viewPreferences.verticalMeasurementUnits=I.MeasurementUnits.MILLIMETERS;
        d.paragraphStyles.add({name:'Полоса',pointSize:16});
        d.characterStyles.add({name:'Акцент',tracking:40});
        d.zeroPoint=[7,5];return d.id`);
    const placement = {pageIndex:2,x:12,y:18,width:62,height:40};
    await call('create_text_frame',{...placement,content:'Один\nДва\nТри',paragraphStyle:'Полоса',characterStyle:'Акцент'});
    const frame = await js(`const p=app.activeDocument.pages.item(2),f=p.textFrames.item(0);
        return {offset:f.geometricBounds.map((v,i)=>v-p.bounds[i%2]), id:f.id,
        styles:f.parentStory.paragraphs.everyItem().getElements().map(x=>x.appliedParagraphStyle.name),
        characterStyle:f.parentStory.characters.lastItem().appliedCharacterStyle.name}`);
    assert.deepEqual(frame.styles,['Полоса','Полоса','Полоса']);
    assert.equal(frame.characterStyle,'Акцент');
    for (const [i,v] of [18,12,58,74].entries()) assert(Math.abs(v-frame.offset[i])<0.015,JSON.stringify(frame));
    await call('edit_text_frame',{pageIndex:2,frameIndex:0,fontName:'Arial\tRegular',fontSize:14,alignment:'RIGHT',textColor:'#cc2244'});
    const format = await js(`const t=app.activeDocument.pages.item(2).textFrames.item(0).parentStory.characters.lastItem();
        return [t.pointSize,String(t.justification),t.fillColor.name,t.appliedFont.name]`);
    assert.deepEqual(format,[14,'RIGHT_ALIGN','Hex CC2244','Arial\tRegular']);
    const rejected=await request('edit_text_frame',{pageIndex:2,frameIndex:0,content:'ошибка',fontName:'Font Not Installed 73429'});
    assert(rejected.isError);
    assert.equal(await js('return app.activeDocument.pages.item(2).textFrames.item(0).parentStory.contents'),'Один\rДва\rТри');
    const before = await js('return app.activeDocument.pageItems.length');
    assert((await request('create_text_frame',{...placement,content:'X',paragraphStyle:'No such style'})).isError);
    assert.equal(await js('return app.activeDocument.pageItems.length'),before);
    await call('edit_text_frame',{pageIndex:2,frameIndex:0,content:'поток '.repeat(400)});
    const story = await js('const f=app.activeDocument.pages.item(2).textFrames.item(0);return {id:f.parentStory.id,overset:f.overflows}');
    assert(story.overset);
    await call('edit_text_frame',{pageIndex:2,frameIndex:0,content:''});
    assert.equal(await js('return app.activeDocument.pages.item(2).textFrames.item(0).parentStory.contents'),'');
    const thread = await js(`const d=app.activeDocument;const lead=d.pages.item(2).textFrames.item(0);
        const tail=d.pages.item(1).textFrames.add({geometricBounds:[4,8,13,22]});
        lead.geometricBounds=[4,220,13,235];
        lead.parentStory.contents='Вёрстка '.repeat(100);tail.contents='Конец текста';lead.parentStory.recompose();
        return {id:lead.parentStory.id,lead:lead.id,tail:tail.id,visible:lead.contents+tail.contents};`);
    const link={documentId:(await call('get_document_info',{})).documentId,sourceFrameId:thread.lead,targetFrameId:thread.tail};
    const linked=await call('link_text_frames',link);
    thread.id=linked.storyId;
    assert.deepEqual(linked.frameIds,[thread.lead,thread.tail]);
    assert.equal(await js('return app.activeDocument.stories.itemByID('+thread.id+').contents'),'Вёрстка '.repeat(100)+'Конец текста');
    assert.deepEqual(await call('link_text_frames',link),linked);
    assert((await request('link_text_frames',{...link,sourceFrameId:thread.tail,targetFrameId:thread.lead})).isError);
    thread.visible=await js('return Array.from(app.activeDocument.stories.itemByID('+thread.id+').textContainers,f=>f.contents).join("")');
    const getStory=async args=>(await call('get_document_stories',args)).stories.find(s=>s.id===thread.id);
    assert.deepEqual((await getStory({})).frameIds,[thread.lead,thread.tail]);
    assert((await getStory({})).overset);
    assert.equal((await getStory({includeOverset:false})).contents,thread.visible.slice(0,50));
    await js(`const d=app.activeDocument,layer=d.layers.add({name:'Скрытый'});
        for(const f of d.stories.itemByID(${thread.id}).textContainers)f.itemLayer=layer;
        layer.visible=false;return true`);
    assert.equal(await getStory({}),undefined);
    assert((await getStory({includeHidden:true})).hidden);
    await call('create_text_frame',{...placement,pageIndex:0,content:'Cat cat catalog c.t 12-34'});
    const original=await js("return [app.findTextPreferences.findWhat,app.findChangeTextOptions.wholeWord,app.findGrepPreferences.findWhat,app.changeGrepPreferences.changeTo]");
    try {
        await js("app.findTextPreferences.findWhat='User text';app.findChangeTextOptions.wholeWord=true;app.findGrepPreferences.findWhat='User GREP';app.changeGrepPreferences.changeTo='User change';return true");
        const find=args=>call('find_text_in_document',args);
        assert.equal((await find({searchText:'cat',wholeWord:true})).count,2);
        assert.equal((await find({searchText:'cat',caseSensitive:true})).count,2);
        assert.equal((await find({searchText:'c.t',caseSensitive:true})).count,1);
        assert.equal((await find({searchText:'c.t',wholeWord:true,useRegex:true})).count,3);
        assert.equal((await find({searchText:'(\\d+)-(\\d+)',replaceText:'$2/$1',useRegex:true})).count,1);
        assert.equal((await find({searchText:'c.t',replaceText:''})).count,1);
        await call('find_replace_text',{findText:'Cat',replaceText:'Dog',caseSensitive:true,wholeWord:true});
        assert.equal(await js("return app.activeDocument.pages.item(0).textFrames.item(0).parentStory.contents"),'Dog cat catalog  34/12');
        assert.deepEqual(await js("return [app.findTextPreferences.findWhat,app.findChangeTextOptions.wholeWord,app.findGrepPreferences.findWhat,app.changeGrepPreferences.changeTo]"),['User text',true,'User GREP','User change']);
    } finally {
        await js("const s="+JSON.stringify(original)+";app.findTextPreferences.findWhat=s[0];app.findChangeTextOptions.wholeWord=s[1];app.findGrepPreferences.findWhat=s[2];app.changeGrepPreferences.changeTo=s[3];return true");
    }
    console.log('Verified page-relative placement, styles, edits, threaded text, overset, hidden layers, literal and GREP search and preference restoration.');
} finally {
    try { if(id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true'); }
    finally { await client.close(); }
}
