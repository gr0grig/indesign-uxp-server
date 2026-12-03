import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {search} from './searchDocument.js';

function sectionInfo(section) {
    const page=section.pageStart;
    const native=String(section.pageNumberStyle);
    return {id:section.id,name:section.name,sectionPrefix:section.sectionPrefix,includeSectionPrefix:section.includeSectionPrefix,
        startPage:page.documentOffset,pageId:page.id,pageLabel:page.name,continueNumbering:section.continueNumbering,
        startNumber:section.pageNumberStart,numberingStyle:Object.keys(styles).find(key=>styles[key]===native)||native};
}

function sections(doc,operation,options,undoName) {
    if (operation==='listSections') {
        const entries=doc.sections.everyItem().getElements().map(sectionInfo);
        return {count:entries.length,sections:entries};
    }
    const {startPage,startNumber=1,numberingStyle='ARABIC',sectionPrefix,includeSectionPrefix}=options;
    if (!Number.isInteger(startPage)||startPage<0||startPage>=doc.pages.length) throw Error('Start page is out of range');
    if (!Number.isInteger(startNumber)||startNumber<1||startNumber>999999) throw Error('Starting number must be between 1 and 999999');
    if (!Object.hasOwn(styles,numberingStyle)) throw Error('Unknown numbering style');
    const page=doc.pages.item(startPage), existing=page.appliedSection.pageStart.id===page.id;
    const properties={continueNumbering:false,pageNumberStart:startNumber,pageNumberStyle:styles[numberingStyle]};
    if (sectionPrefix!==undefined) properties.sectionPrefix=sectionPrefix;
    if (includeSectionPrefix!==undefined) properties.includeSectionPrefix=includeSectionPrefix;
    // The first page always has a section. Updating it preserves its native ID and alternate layout.
    const script='var page=resolve(arguments[0]), p='+JSON.stringify(properties)+';p.pageNumberStyle=PageNumberStyle[p.pageNumberStyle];'+
        (existing?'page.appliedSection.properties=p;':'app.activeDocument.sections.add(page,p);');
    const I=require('indesign');
    try {
        app.doScript(script,I.ScriptLanguage.JAVASCRIPT,[page.toSpecifier()],I.UndoModes.ENTIRE_SCRIPT,undoName);
        return {...sectionInfo(page.appliedSection),created:!existing,message:'Section starts on '+page.name};
    } catch (error) {
        if (doc.undoHistory[0]===undoName) doc.undo();
        throw error;
    }
}

function hyperlinkInfo(link,options) {
    const result={id:link.id,name:link.name};
    if (options.includeSources!==false) {
        const source=link.source;
        result.source=source.name;
        result.sourceType=source.constructor.name;
        if (result.sourceType==='HyperlinkTextSource' || result.sourceType==='CrossReferenceSource') {
            const range=source.sourceText;
            if (range && range.isValid) {
                result.sourceText=range.contents;
                result.sourceStoryId=range.parentStory.id;
            }
        }
    }
    if (options.includeDestinations!==false) {
        const dest=link.destination;
        result.destination=null;
        if (dest && dest.isValid) {
            result.destination=dest.name;
            result.destinationType=dest.constructor.name;
            if (result.destinationType==='HyperlinkURLDestination') result.url=dest.destinationURL;
            if (result.destinationType==='HyperlinkPageDestination') result.pageIndex=dest.destinationPage.documentOffset;
            if (result.destinationType==='HyperlinkTextDestination') {
                const text=dest.destinationText;
                result.anchor=dest.name;
                if (text && text.isValid) result.anchorStoryId=text.parentStory.id;
            }
        }
    }
    return result;
}

async function links(doc,operation,options,queryName) {
    if (operation==='listLinks') {
        const hyperlinks=doc.hyperlinks.everyItem().getElements().map(link=>hyperlinkInfo(link,options));
        return {count:hyperlinks.length,hyperlinks};
    }
    const {sourceText,destination,linkType='URL',pageIndex,sourceOccurrence,sourceStoryId}=options;
    if (!sourceText || typeof sourceText!=='string') throw Error('Provide the text to link');
    async function literal(value,occurrence,storyId) {
        if (!value) throw Error('Empty link text');
        const scope=storyId==null ? doc : doc.stories.itemByID(storyId);
        if (!scope.isValid) throw Error('Unknown story ID');
        // Hex escapes keep every literal character out of InDesign GREP syntax.
        const pattern=Array.from(value.replace(/\r\n|\n/g,'\r'),c=>'\\x{'+c.codePointAt(0).toString(16)+'}').join('');
        const matches=await search({searchText:pattern,caseSensitive:true,useRegex:true},queryName,true,scope);
        if (!matches.length) throw Error('Text not found: '+value);
        if (occurrence==null && matches.length>1) throw Error('Ambiguous text ('+matches.length+' matches): '+value+'. Specify its occurrence.');
        const index=occurrence??0;
        if (!Number.isInteger(index)||index<0||index>=matches.length) throw Error('Occurrence out of range');
        return matches[index];
    }
    const text=await literal(sourceText,sourceOccurrence,sourceStoryId);
    let dest,create;
    switch(linkType) {
    case 'URL':
        if (!destination?.trim()) throw Error('URL is empty');
        dest=doc.hyperlinkURLDestinations.everyItem().getElements().find(x=>x.destinationURL===destination);
        create=()=>doc.hyperlinkURLDestinations.add(destination);
        break;
    case 'PAGE': {
        let page;
        if (pageIndex!=null) {
            if (!Number.isInteger(pageIndex)||pageIndex<0||pageIndex>=doc.pages.length) throw Error('Target page is out of range');
            page=doc.pages.item(pageIndex);
        } else {
            const pages=doc.pages.everyItem().getElements().filter(p=>p.name===destination);
            if (pages.length!==1) throw Error('Supply a unique page label or its zero-based pageIndex');
            page=pages[0];
        }
        dest=doc.hyperlinkPageDestinations.everyItem().getElements().find(x=>x.destinationPage.id===page.id);
        create=()=>doc.hyperlinkPageDestinations.add(page);
        break;
    }
    case 'TEXT': {
        if (!destination) throw Error('Supply a text anchor name or its target text');
        const named=doc.hyperlinkTextDestinations.itemByName(destination);
        if (named.isValid) dest=named;
        else {
            const target=await literal(destination,options.destinationOccurrence,options.destinationStoryId);
            create=()=>doc.hyperlinkTextDestinations.add(target.insertionPoints.firstItem(),{name:destination});
        }
        break;
    }
    default: throw Error('Unknown link type');
    }
    let source,createdDest,link;
    try {
        source=doc.hyperlinkTextSources.add(text);
        if (!dest) dest=createdDest=create();
        link=doc.hyperlinks.add(source,dest);
        const info=hyperlinkInfo(link,{});
        return {...info,message:'Hyperlink created: '+info.name};
    } catch (error) {
        if (link?.isValid) link.remove();
        if (source?.isValid) source.remove();
        if (createdDest?.isValid) createdDest.remove();
        throw error;
    }
}

export async function documentNavigation(operation,args={}) {
    const styleMap={ARABIC:'ARABIC',ROMAN_UPPER:'UPPER_ROMAN',ROMAN_LOWER:'LOWER_ROMAN',LETTER_UPPER:'UPPER_LETTERS',LETTER_LOWER:'LOWER_LETTERS'};
    const setup=[search,sectionInfo,sections,hyperlinkInfo,links].map(f=>f.toString()).join('\n');
    const fn=operation.endsWith('Sections')||operation==='createSection'?'sections':'links';
    const params=[operation,args,'MCP Navigation '+randomUUID()].map(x=>JSON.stringify(x)).join(',');
    const code=setup+'\nconst styles='+JSON.stringify(styleMap)+';if(!app.documents.length)throw Error("No document open");return await '+fn+'(app.activeDocument,'+params+');';
    const result=await ScriptExecutor.executeViaUXP(code);
    const names={listSections:'Get Document Sections',createSection:'Create Document Section',listLinks:'Get Document Hyperlinks',createLink:'Create Document Hyperlink'};
    return formatResponse({success:true,...result},names[operation]);
}
