import {mkdir,mkdtemp,rename,rm,writeFile} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {setTimeout as delay} from 'node:timers/promises';
import {basename,dirname,extname,join,resolve} from 'node:path';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {nativeBookAction} from './bookSession.js';
import {checkSignature} from './bookOutput.js';

function native(fn,arg) {
    const script='('+fn.toString()+')('+JSON.stringify(arg)+')';
    return ScriptExecutor.executeViaUXP('return await app.doScript('+JSON.stringify(script)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
}

// These functions run in the native ExtendScript engine.
function completedState() {
    var d=app.documents.add(false), process;
    try {
        process=app.preflightProcesses.add(d,app.preflightProfiles.everyItem().getElements()[0]);
        if (process.waitForProcess(5)) throw Error('Cannot initialize book preflight');
        return process.description.split(/[\r\n]/)[0];
    } finally {try {if (process) process.remove();} finally {d.close(SaveOptions.NO);}}
}

function startChapter(o) {
    var file=File(o.filePath), copy=File(o.copyPath), doc=null, source=null, process=null;
    var prefs=app.scriptPreferences, old=prefs.userInteractionLevel;
    try {
        prefs.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        for (var i=0;i<app.documents.length;i++) {
            var candidate=app.documents.item(i);
            var same=false;
            try {
                var path=candidate.fullName.fsName;
                same=File.fs==='Windows'?path.toLowerCase()===file.fsName.toLowerCase():path===file.fsName;
            } catch (_) {}
            if (same) {source=candidate;break;}
        }
        if (source) source.saveACopy(copy);
        else if (!file.exists) return null;
        else if (!file.copy(copy)) throw Error('Cannot read chapter: '+file.fsName);
        doc=app.open(copy,false);
        var profile=null;
        if (o.policy==='USE_EMBEDDED_PROFILE' && doc.preflightProfiles.length) profile=doc.preflightProfiles.item(0);
        if (!profile) {
            var profiles=app.preflightProfiles.everyItem().getElements();
            for (i=0;i<profiles.length;i++) if (profiles[i].name===o.profile) {profile=profiles[i];break;}
        }
        if (!profile) throw Error('Preflight profile unavailable: '+o.profile);
        // The standalone process in 20.4 checks visible printable content only.
        // For extended scope use the document's live process on the same snapshot.
        if (o.layers==='PREFLIGHT_VISIBLE_PRINTABLE_LAYERS' && !o.pasteboard && !o.nonprinting) {
            process=app.preflightProcesses.add(doc,profile);
            return [doc.id,profile.name,process.toSpecifier()];
        }
        doc.preflightOptions.properties={
            preflightScope:PreflightScopeOptions.PREFLIGHT_ALL_PAGES,
            preflightWhichLayers:PreflightLayerOptions[o.layers],
            preflightIncludeObjectsOnPasteboard:o.pasteboard,
            preflightIncludeNonprintingObjects:o.nonprinting,
            preflightProfilePolicy:PreflightProfileOptions[o.policy],
            preflightWorkingProfile:o.profile,preflightOff:false
        };
        doc.recompose();
        return [doc.id,profile.name,null];
    } catch (error) {
        try {if(process && process.isValid) process.remove();} finally {if (doc && doc.isValid) doc.close(SaveOptions.NO);}
        throw error;
    } finally {prefs.userInteractionLevel=old;}
}

function readChapter(o) {
    var d=app.documents.itemByID(o.handle[0]);
    if (!d.isValid) throw Error('Chapter preflight document is no longer available');
    var process=o.handle[2]?resolve(o.handle[2]):d.activeProcess;
    // Calling waitForProcess on a live process restarts it. Its state label is
    // calibrated against a completed standalone process in the same host language.
    if (o.handle[2]) {
        if (!process || !process.isValid) throw Error('Chapter preflight process is no longer available');
        if (process.waitForProcess(1)) return null;
    } else if (!process.isValid || process.description.split(/[\r\n]/)[0]!==o.complete) return null;
    var result=process.aggregatedResults;
    if (result[1]!==o.handle[1]) throw Error('InDesign used an unexpected preflight profile: '+result[1]);
    return [result[1],result[2],process.processResults];
}

function closeChapter(handle) {
    var d=app.documents.itemByID(handle[0]);
    try {
        if (handle[2]) {
            var process=resolve(handle[2]);
            if (process && process.isValid) process.remove();
        }
    } finally {if (d.isValid) d.close(SaveOptions.NO);}
}

function renderReport(o) {
    var d, prefs=app.pdfExportPreferences, previous={}, interaction=app.scriptPreferences.userInteractionLevel;
    var fields=['viewPDF','exportAsSinglePages','exportReaderSpreads','pageRange','cropMarks','bleedMarks','registrationMarks','colorBars','pageInformationMarks'];
    for (var k=0;k<fields.length;k++) previous[fields[k]]=prefs[fields[k]];
    try {
        app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        d=app.documents.add(false);
        d.documentPreferences.properties={facingPages:false,pagesPerDocument:1,pageWidth:'210mm',pageHeight:'297mm'};
        var bounds=['18mm','18mm','277mm','192mm'];
        var frame=d.pages.item(0).textFrames.add({geometricBounds:bounds});
        frame.contents=o.lines.join('\r');
        var story=frame.parentStory;
        var body=story.texts.item(0);
        body.pointSize=10;
        body.leading=14;
        story.paragraphs.everyItem().hyphenation=false;
        var font=app.fonts.itemByName('Arial\tRegular');
        if (font.isValid) body.appliedFont=font;
        story.paragraphs.item(0).pointSize=17;
        story.paragraphs.item(0).leading=22;
        for (var h=0;h<o.headings.length;h++) {
            var heading=story.paragraphs.item(o.headings[h]);
            heading.pointSize=13;
            heading.spaceBefore='3mm';
            heading.keepWithNext=1;
        }
        story.recompose();
        while (story.overflows) {
            var next=d.pages.add().textFrames.add({geometricBounds:bounds});
            frame.nextTextFrame=next;
            story.recompose();
            if (story.overflows && next.characters.length===0) throw Error('Report text cannot fit on a page');
            frame=next;
        }
        prefs.properties={viewPDF:false,exportAsSinglePages:false,exportReaderSpreads:false,pageRange:PageRange.ALL_PAGES,
            cropMarks:false,bleedMarks:false,registrationMarks:false,colorBars:false,pageInformationMarks:false};
        d.exportFile(ExportFormat.PDF_TYPE,File(o.path),false);
        return d.pages.length;
    } finally {
        try {if (d && d.isValid) d.close(SaveOptions.NO);}
        finally {try {prefs.properties=previous;} finally {app.scriptPreferences.userInteractionLevel=interaction;}}
    }
}

function reportText(report) {
    const lines=['Предпечатная проверка книги',basename(report.bookPath),
        report.isValid?'Все главы прошли проверку.':'Главы с замечаниями: '+report.chapters.filter(c=>!c.isValid).length+' из '+report.chapters.length];
    const headings=[];
    for (const chapter of report.chapters) {
        headings.push(lines.length);
        lines.push(chapter.name);
        if (chapter.profile) lines.push('Профиль: '+chapter.profile);
        if (chapter.isValid) lines.push('Замечаний нет.');
        else {
            const details=chapter.findings.filter(item=>item.problem);
            for (const item of details) lines.push(...((item.page?'Стр. '+item.page+' — ':'')+item.problem).split(/\r\n|\r|\n/));
            if (!details.length) lines.push(...chapter.summary.trim().split(/\r\n|\r|\n/));
        }
    }
    return {lines,headings};
}

export async function preflightBook({bookPath,outputPath,autoOpen=false}) {
    bookPath=resolve(bookPath);
    if (extname(bookPath).toLowerCase()!=='.indb') throw Error('Provide an INDB book path');
    if (outputPath && !['.txt','.pdf'].includes(extname(outputPath).toLowerCase())) throw Error('Use .txt or .pdf for a book preflight report');
    const [entries,profile,policy,layers,pasteboard,nonprinting]=await nativeBookAction('preflightPlan',{bookPath});
    if (!entries.length) throw Error('Book has no chapters');
    const chapters=[];
    const complete=layers!=='PREFLIGHT_VISIBLE_PRINTABLE_LAYERS' || pasteboard || nonprinting ? await native(completedState,{}) : null;
    const work=await mkdtemp(join(tmpdir(),'indesign-book-preflight-'));
    try {
        for (const [index,[,name,filePath]] of entries.entries()) {
            const copyPath=join(work,'chapter-'+(index+1)+'.indd');
            const handle=await native(startChapter,{filePath,copyPath,profile,policy,layers,pasteboard,nonprinting});
            if (!handle) {
                chapters.push({name,filePath,isValid:false,findings:[{kind:'missingChapter',problem:'Файл главы отсутствует: '+filePath}]});
                continue;
            }
            try {
                let result;
                do {
                    result=await native(readChapter,{handle,complete});
                    if (result===null) await delay(150);
                } while (result===null);
                const [usedProfile,rows,summary]=result;
                const findings=rows.map(([parentNodeId,name,page,problem,details])=>({parentNodeId,name,page,problem,details}));
                chapters.push({name,filePath,profile:usedProfile,isValid:!findings.length,findings,summary});
            } finally {await native(closeChapter,handle);}
        }
    } finally {await rm(work,{recursive:true,force:true,maxRetries:4,retryDelay:150});}
    const report={bookPath,isValid:chapters.every(c=>c.isValid),chapters};
    if (autoOpen && !outputPath) outputPath=join(await mkdtemp(join(tmpdir(),'indesign-book-report-')),'Report.pdf');
    if (outputPath) {
        outputPath=resolve(outputPath);
        await mkdir(dirname(outputPath),{recursive:true});
        const stage=await mkdtemp(join(dirname(outputPath),'.indesign-report-'));
        try {
            const file=join(stage,basename(outputPath)), content=reportText(report);
            if (extname(file).toLowerCase()==='.pdf') {
                report.reportPages=await native(renderReport,{path:file,...content});
                await checkSignature(file,'PDF');
            } else {
                await writeFile(file,content.lines.join('\r\n')+'\r\n','utf8');
            }
            await rename(file,outputPath);
            report.outputPath=outputPath;
        } finally {await rm(stage,{recursive:true,force:true,maxRetries:4,retryDelay:150});}
        if (autoOpen) report.opened=await native(function(path){return File(path).execute();},outputPath);
    }
    return {...formatResponse(report.isValid?'All chapters passed preflight':'Book preflight found problems','Preflight Book'),details:report};
}
