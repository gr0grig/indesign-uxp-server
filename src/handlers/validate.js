import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function inspectDocument({checkLinks=true, checkFonts=true, checkImages=true, checkStyles=false, checkOverset=true}) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc=app.activeDocument;
    const findings=[];

    function record(kind,subject,status,message) {
        findings.push({kind,id:subject.id,status:String(status),message});
    }
    const graphics=new Set();
    if (checkImages) {
        for(const graphic of doc.allGraphics) {
            const link=graphic.itemLink;
            if(link && link.isValid) graphics.add(link.id);
        }
    }
    if(checkLinks || checkImages) {
        for(let i=0;i<doc.links.length;i++) {
            const link=doc.links.item(i);
            if(!checkLinks && !graphics.has(link.id)) continue;
            const status=String(link.status);
            if(status==='NORMAL' || status==='LINK_EMBEDDED') continue;
            record(graphics.has(link.id)?'image':'link',link,status,link.name+' ('+status+')');
        }
    }
    const checkedFonts=new Set();
    function checkText(text) {
        if(!text.textStyleRanges.length) return;
        for(const range of text.textStyleRanges.everyItem().getElements()) {
            if(checkFonts) {
                const font=range.appliedFont;
                const fontName=typeof font==='string'?font:font.name;
                const status=typeof font==='string'?'NOT_AVAILABLE':font.status;
                const key=fontName+' '+status;
                if(!checkedFonts.has(key) && String(status)!=='INSTALLED') record('font',range,status,key);
                checkedFonts.add(key);
            }
            if(checkStyles) {
                used.add(range.appliedParagraphStyle.id);
                used.add(range.appliedCharacterStyle.id);
            }
        }
        if(text.tables?.length) for(const table of text.tables.everyItem().getElements()) {
            for(const cell of table.cells.everyItem().getElements()) checkText(cell.texts.item(0));
        }
    }
    const used=new Set();
    for(let i=0;i<doc.stories.length;i++) {
        const story=doc.stories.item(i);
        if(checkOverset && story.overflows) {
            const frames=story.textContainers;
            const last=frames[frames.length-1];
            const page=last?.parentPage?.name;
            record('overset',story,'overflow','Overset text in story '+story.id+(page?' on page '+page:''));
        }
        if(checkFonts || checkStyles) {
            checkText(story);
            if(story.footnotes.length) for(const note of story.footnotes.everyItem().getElements()) checkText(note.texts.item(0));
        }
    }
    // A style without direct text assignments can still be a base, next or GREP style.
    // These are informational review candidates, never a document error or removal list.
    const styleReview=[];
    if(checkStyles) {
        for(const style of [...doc.allParagraphStyles,...doc.allCharacterStyles]) {
            if(!used.has(style.id) && !style.name.startsWith('[')) styleReview.push({id:style.id,name:style.name});
        }
    }
    return {success:true,isValid:findings.length===0,issues:findings.map(f=>f.message),findings,styleReview};
}

export async function validate(args) {
    return formatResponse(await ScriptExecutor.executeViaUXP('return ('+inspectDocument.toString()+')('+JSON.stringify(args??{})+')'),'Validate Document');
}
