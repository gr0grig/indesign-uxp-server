import {mkdir,mkdtemp,open,rename,rm} from 'node:fs/promises';
import {dirname,extname,isAbsolute,join} from 'node:path';
import {setTimeout as delay} from 'node:timers/promises';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function pageRange(doc, spec) {
    if (spec.toLowerCase()==='all') return require('indesign').PageRange.ALL_PAGES;
    const pages = doc.pages.everyItem().getElements();
    const labels = new Map();
    function register(name, index) {
        if (!name) return;
        if (!labels.has(name)) labels.set(name,index);
        else if (labels.get(name)!==index) labels.set(name,null);
    }
    for (let i=0;i<pages.length;i++) {
        const page=pages[i], section=page.appliedSection;
        register(page.name,i+1);
        if (section.sectionPrefix && !page.name.startsWith(section.sectionPrefix)) register(section.sectionPrefix+page.name,i+1);
        if (section.alternateLayout) register(section.alternateLayout+':'+page.name,i+1);
    }
    function position(token) {
        token=token.trim();
        if (!/^\+\d+$/.test(token)) return labels.get(token);
        const n=Number(token.slice(1));
        return n>=1 && n<=pages.length ? n : undefined;
    }
    return spec.split(',').map(part=>{
        const page=position(part);
        if (page) return '+'+page;
        for (let i=0;i<part.length;i++) {
            if (part[i]!=='-' && part[i]!=='–') continue;
            const first=position(part.slice(0,i)),last=position(part.slice(i+1));
            if (first && last && first<=last) return '+'+first+'-+'+last;
        }
        throw Error('Invalid or ambiguous page range: '+part+'. Use +1 for the first physical page.');
    }).join(',');
}

async function startExport(options) {
    if (!app.documents.length) throw Error('Open a document first');
    const I = require('indesign');
    const doc = app.activeDocument;
    const source = app.pdfExportPresets.itemByName(options.presetName);
    if (!source.isValid) throw Error('PDF preset not found: '+options.presetName+'. Available: '+
        app.pdfExportPresets.everyItem().getElements().map(p=>p.name).join(', '));
    const range = pageRange(doc,options.pages);
    const prefs = app.pdfExportPreferences;
    const saved = {...prefs.properties};
    delete saved.parent;
    const interaction = app.scriptPreferences.userInteractionLevel;
    let preset;
    try {
        app.scriptPreferences.userInteractionLevel = I.UserInteractionLevels.NEVER_INTERACT;
        preset = source.duplicate();
        preset.exportAsSinglePages = false;
        preset.exportReaderSpreads = options.spreads;
        preset.useDocumentBleedWithPDF = options.includeBleed;
        if (!options.includeBleed) {
            for (const key of ['bleedTop','bleedBottom','bleedInside','bleedOutside']) preset[key] = 0;
        }
        for (const key of ['cropMarks','bleedMarks','registrationMarks','colorBars','pageInformationMarks']) {
            preset[key] = options.includeMarks;
        }
        prefs.viewPDF = false;
        prefs.pageRange = range;
        const task = await doc.asynchronousExportFile(I.ExportFormat.PDF_TYPE,options.output,false,preset);
        return {id:task.id, presetName:preset.name, documentId:doc.id};
    } catch (error) {
        if (preset?.isValid) preset.remove();
        throw error;
    } finally {
        try { prefs.properties = saved; }
        finally { app.scriptPreferences.userInteractionLevel = interaction; }
    }
}

async function waitForExport(id) {
    // InDesign removes finished tasks from its collection. A unique staged file is checked before publication.
    // On InDesign 20.4, itemByID() and isValid can both report a live task as invalid.
    const code = `const tasks=app.backgroundTasks;
        const t=tasks.length ? tasks.everyItem().getElements().find(task=>task.id===${id}) : null;
        if (!t) return null;
        let alerts=[];try {alerts=Array.from(t.alerts??[],String);} catch {}
        return {state:String(t.status), alerts};`;
    let warning;
    for (;;) {
        const task = await ScriptExecutor.executeViaUXP(code);
        if (!task) break;
        if (task.alerts.length) warning=task.alerts.join(', ');
        if (task.state==='COMPLETED') break;
        if (/cancel|fail|error/i.test(task.state)) throw Error('PDF export ended: '+task.state);
        await delay(250);
    }
    if (warning) throw Error('PDF export: '+warning);
}

async function verifyPDF(path) {
    const file = await open(path,'r');
    try {
        const {size} = await file.stat();
        const header = Buffer.alloc(5),tail=Buffer.alloc(Math.min(size,2048));
        await file.read(header,0,header.length,0);
        await file.read(tail,0,tail.length,size-tail.length);
        if (header.toString()!=='%PDF-' || !/startxref\s+\d+\s+%%EOF\s*$/.test(tail.toString('latin1'))) {
            throw Error('InDesign did not finish writing a complete PDF.');
        }
    } finally {await file.close();}
}

export async function exportPDF({filePath,pages='all',quality='PRINT',presetName,includeBleed=false,includeMarks=false,spreads=false}) {
    const presets = {PRESS:'[Press Quality]',PRINT:'[High Quality Print]',SCREEN:'[Smallest File Size]',DIGITAL:'[High Quality Print]'};
    if (typeof filePath!=='string' || !isAbsolute(filePath) || extname(filePath).toLowerCase()!=='.pdf') throw Error('Provide an absolute .pdf path');
    if (!Object.hasOwn(presets,quality) || typeof pages!=='string' || !pages.trim()) throw Error('Invalid PDF quality or page range');
    const profile = presetName ?? presets[quality];
    await mkdir(dirname(filePath),{recursive:true});
    const dir = await mkdtemp(join(dirname(filePath),'.indesign-pdf-'));
    const output = join(dir,'export.pdf');
    let job;
    try {
        const options = {output,pages:pages.trim(),presetName:profile,includeBleed,includeMarks,spreads};
        job = await ScriptExecutor.executeViaUXP(pageRange.toString()+'\nreturn ('+startExport.toString()+')('+JSON.stringify(options)+')');
        await waitForExport(job.id);
        await verifyPDF(output);
        await rename(output,filePath);
        return {...formatResponse('PDF exported to '+filePath,'Export PDF'),details:{filePath,pages,presetName:profile,spreads,includeBleed,includeMarks}};
    } finally {
        try {
            if (job) await ScriptExecutor.executeViaUXP('const p=app.pdfExportPresets.itemByName('+JSON.stringify(job.presetName)+');if(p.isValid)p.remove();return true');
        } finally {await rm(dir,{recursive:true,force:true,maxRetries:4,retryDelay:150});}
    }
}
