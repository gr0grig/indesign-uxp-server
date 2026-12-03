import {execFile} from 'node:child_process';
import {randomUUID} from 'node:crypto';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import {resolve,dirname,join,isAbsolute} from 'node:path';
import {mkdtemp,writeFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

// Executed by the native scripting engine as a single undoable operation.
function fillPages(docId, options, fields, records, query) {
    var doc=app.documents.itemByID(docId);
    if (!doc.isValid) throw Error('Template document was closed');
    var pages=doc.pages, first=options.targetPage, slots=[], pageIds=[], removed=0, added=0;
    var fieldIndex={};
    for (var c=0;c<fields.length;c++) fieldIndex[':'+fields[c]]=c;
    function pageOf(match) {
        var frames=match.parentTextFrames;
        if (!frames.length) frames=match.parentStory.textContainers;
        if (!frames.length) return null;
        return frames[frames.length-1].parentPage;
    }
    function collect() {
        var matches=doc.findGrep(true), byPage={};
        for (var i=0;i<matches.length;i++) {
            var match=matches[i],p=pageOf(match);
            if (!p || p.parent.constructor.name==='MasterSpread' || p.documentOffset<first) continue;
            var key=':'+p.id;
            if (!byPage[key]) byPage[key]=[];
            byPage[key].push(match);
        }
        return byPage;
    }
    var mode=SearchModes.GREP_SEARCH, opts=app.findChangeGrepOptions;
    var original={includeMasterPages:opts.includeMasterPages,includeHiddenLayers:opts.includeHiddenLayers,
        includeLockedLayersForFind:opts.includeLockedLayersForFind,includeLockedStoriesForFind:opts.includeLockedStoriesForFind,
        includeFootnotes:opts.includeFootnotes};
    app.saveFindChangeQuery(query,mode);
    try {
        app.findGrepPreferences=NothingEnum.NOTHING;
        opts.properties={includeMasterPages:false,includeHiddenLayers:true,includeLockedLayersForFind:true,includeLockedStoriesForFind:true,includeFootnotes:true};
        app.findGrepPreferences.findWhat='<<([^<>\\r\\n]+)>>';
        var byPage=collect();
        var i,j;
        for (i=first;i<pages.length;i++) {
            var p=pages.item(i);
            if (byPage[':'+p.id]) slots.push(p.getElements()[0]);
        }
        if (!slots.length || slots[0].id!==pages.item(first).id) throw Error('Target page has no <<field>> markers');
        if (records.length>slots.length && !options.createNewPages) throw Error('Not enough template pages for '+records.length+' records. Enable createNewPages.');
        var last=slots[slots.length-1];
        while (slots.length<records.length) {
            last=slots[0].duplicate(LocationOptions.AFTER,last);
            slots.push(last);added++;
        }
        if (added) byPage=collect();
        // Native ranges on a threaded story can move when earlier text changes.
        // Capture every range before writing, then update each story from its end.
        var edits=[];
        for (i=0;i<records.length;i++) {
            var ranges=byPage[':'+slots[i].id];
            if (!ranges || !ranges.length) throw Error('Duplicated page has no template fields');
            pageIds.push(slots[i].id);
            for (j=0;j<ranges.length;j++) {
                var range=ranges[j], name=range.contents.slice(2,-2).replace(/^\s+|\s+$/g,'');
                var column=fieldIndex[':'+name];
                if (typeof column!=='number') throw Error('Missing data column: '+name);
                edits.push({text:range,story:range.parentStory.id,index:range.insertionPoints[0].index,
                    value:records[i][column].replace(/\r\n|\n/g,'\r')});
            }
        }
        edits.sort(function(a,b){return a.story-b.story || b.index-a.index;});
        var smartQuotes=doc.textPreferences.typographersQuotes;
        try {
            doc.textPreferences.typographersQuotes=false;
            for (i=0;i<edits.length;i++) edits[i].text.contents=edits[i].value;
        } finally {doc.textPreferences.typographersQuotes=smartQuotes;}
        if (options.removeUnusedPages) {
            for (i=slots.length-1;i>=records.length;i--) {slots[i].remove();removed++;}
        }
        return [added,removed,edits.length,pageIds.join(',')].join('|');
    } finally {
        try {app.loadFindChangeQuery(query,mode);}
        finally {opts.properties=original;app.deleteFindChangeQuery(query,mode);}
    }
}

// Native templates can contain image fields, fields on parent pages and multi-record layouts.
// Let InDesign build a separate merged document from a working copy of the template.
function mergeNative(documentId, copyPath, sourcePath, fields) {
    var template=app.documents.itemByID(documentId),copy,result;
    if (!template.isValid) throw Error('Template document was closed');
    var prefs=app.scriptPreferences,ui=prefs.userInteractionLevel;
    try {
        prefs.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        template.saveACopy(File(copyPath));
        copy=app.open(File(copyPath),false);
        var merge=copy.dataMergeProperties;
        var count=copy.dataMergeTextPlaceholders.length+copy.dataMergeImagePlaceholders.length;
        var headings={}, collections=[copy.dataMergeTextPlaceholders,copy.dataMergeImagePlaceholders];
        for (var k=0;k<fields.length;k++) headings[':'+fields[k].replace(/^[@#]/,'')]=true;
        for (var c=0;c<collections.length;c++) {
            for (var j=0;j<collections[c].length;j++) {
                var field=collections[c].item(j).field.fieldName.replace(/^[@#]/,'');
                if (!headings[':'+field]) throw Error('Missing native data field: '+field);
            }
        }
        merge.selectDataSource(File(sourcePath));
        if (!count || count!==copy.dataMergeTextPlaceholders.length+copy.dataMergeImagePlaceholders.length)
            throw Error('Data source does not match the template fields');
        merge.dataMergePreferences.recordSelection=RecordSelection.ALL_RECORDS;
        var before={},i;
        for (i=0;i<app.documents.length;i++) before[':'+app.documents[i].id]=true;
        merge.mergeRecords();
        result=app.activeDocument;
        if (before[':'+result.id]) throw Error('InDesign did not create a merged document');
        return [result.id,result.pages.length];
    } finally {
        try {if (copy && copy.isValid) copy.close(SaveOptions.NO);}
        finally {prefs.userInteractionLevel=ui;}
    }
}

async function nativeResult(template,fields,records,source) {
    const directory=await mkdtemp(join(tmpdir(),'indesign-native-merge-'));
    try {
        // A Unicode, tab-delimited data source also supports CSV/XML input on localized hosts.
        const cell=value=>/[\r\n\t"]/.test(value)?'"'+value.replace(/"/g,'""')+'"':value;
        const values=[fields,...records.map(row=>row.map((value,i)=>value && fields[i].startsWith('@') && !isAbsolute(value)
            ? resolve(dirname(source),value) : value))];
        const normalized=join(directory,'records.txt');
        await writeFile(normalized,'\ufeff'+values.map(row=>row.map(cell).join('\t')).join('\r\n')+'\r\n','utf16le');
        const args=[template.id,join(directory,'template.indd'),normalized,fields].map(x=>JSON.stringify(x)).join(',');
        const script='('+mergeNative.toString()+')('+args+')';
        const [documentId,pages]=await ScriptExecutor.executeViaUXP('return await app.doScript('+JSON.stringify(script)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
        return formatResponse({success:true,mode:'native',templateDocumentId:template.id,documentId,records:records.length,pages},'Data Merge');
    } finally {await rm(directory,{recursive:true,maxRetries:5,retryDelay:200});}
}

export async function mergeData({dataSource,targetPage=0,createNewPages=false,removeUnusedPages=false,mode='auto'}) {
    const template=await ScriptExecutor.executeViaUXP('if(!app.documents.length)throw Error("No document open");const d=app.activeDocument;return {id:d.id,native:d.dataMergeTextPlaceholders.length+d.dataMergeImagePlaceholders.length}');
    const scriptPath=fileURLToPath(new URL('./readMergeRecords.py',import.meta.url));
    const {stdout}=await promisify(execFile)('python',['-X','utf8',scriptPath,resolve(dataSource)],{maxBuffer:64*1024*1024,windowsHide:true});
    const {fields,records}=JSON.parse(stdout);
    if (mode==='native' || (mode==='auto' && template.native)) {
        if (targetPage!==0 || removeUnusedPages) throw Error('Native mode generates a new document using the entire template. Use pages mode for a page range or surplus template removal.');
        return nativeResult(template,fields,records,resolve(dataSource));
    }
    const options={targetPage,createNewPages,removeUnusedPages}, name='MCP merge '+randomUUID();
    const argumentsText=[options,fields,records,name].map(x=>JSON.stringify(x).replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029')).join(',');
    const native='('+fillPages.toString()+')(arguments[0],'+argumentsText+')';
    const result=await ScriptExecutor.executeViaUXP('const I=require("indesign");if(!app.documents.length)throw Error("No document open");const doc=app.documents.itemByID('+template.id+');if(!doc.isValid)throw Error("Template document was closed");'+
        'const first='+JSON.stringify(targetPage)+';if(!Number.isInteger(first)||first<0||first>=doc.pages.length)throw Error("Invalid target page");'+
        'const name='+JSON.stringify(name)+';const prefs=app.scriptPreferences,ui=prefs.userInteractionLevel;try{prefs.userInteractionLevel=I.UserInteractionLevels.NEVER_INTERACT;'+
        'const report=await app.doScript('+JSON.stringify(native)+',I.ScriptLanguage.JAVASCRIPT,[doc.id],I.UndoModes.ENTIRE_SCRIPT,name);return {documentId:doc.id,report};'+
        '}catch(error){if(doc.undoHistory[0]===name)await doc.undo();throw error;}finally{prefs.userInteractionLevel=ui;}');
    const [added,removed,replacements,ids]=result.report.split('|');
    return formatResponse({success:true,mode:'pages',documentId:result.documentId,records:records.length,pagesAdded:Number(added),pagesRemoved:Number(removed),
        replacements:Number(replacements),pageIds:ids.split(',').map(Number),message:'Data merge completed successfully'},'Data Merge');
}
