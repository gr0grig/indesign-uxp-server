import {mkdir} from 'node:fs/promises';
import {dirname,extname,resolve} from 'node:path';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {bookToolDefinitions} from '../types/toolDefinitionsBook.js';

// Sent to InDesign's ExtendScript engine through the UXP bridge. File-valued book
// properties stay inside the native engine, and only plain data crosses the bridge.
function operate(options, action, outputBook) {
    var old = app.scriptPreferences.userInteractionLevel, book, closeAfter = false;
    function same(a,b) {
        return File.fs === 'Windows' ? a.fsName.toLowerCase()===b.fsName.toLowerCase() : a.fsName===b.fsName;
    }
    function findBook(path) {
        for (var k=0;k<app.books.length;k++) {
            var candidate=app.books.item(k);
            if (same(candidate.fullName,path)) return candidate;
        }
        return null;
    }
    function summary(b) {return [b.name,b.fullName.fsName,b.modified,b.saved,b.bookContents.length];}
    try {
        app.scriptPreferences.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;
        var i, books = [];
        if (action === 'list') {
            for (i=0;i<app.books.length;i++) books.push(summary(app.books.item(i)));
            return books;
        }
        var file = File(options.bookPath);
        book=findBook(file);
        if (action==='create') {
            if (file.exists || book) throw Error('A book already exists at '+file.fsName);
            app.books.add(file);
            book=findBook(file);
            closeAfter=true;
            book.save();
            closeAfter=false;
            return summary(book);
        }
        if (!book) {
            if (action==='close') return false;
            if (!file.exists) throw Error('Book not found: '+file.fsName);
            app.open(file);
            book=findBook(file);
            closeAfter=true;
        }
        if (action==='open') {closeAfter=false;return summary(book);}
        if (action==='close') {
            if (book.modified && options.saveOptions==='ASK') throw Error('Book has unsaved changes. Choose SAVE or DISCARD.');
            book.close(options.saveOptions==='SAVE'?SaveOptions.YES:SaveOptions.NO);
            return true;
        }
        if (action==='export' || action==='package' || action==='print') {
            return outputBook(book,file,options,action,same,findBook);
        }
        if (action==='info' || action==='preflightPlan') {
            var chapters=[];
            for(i=0;i<book.bookContents.length;i++) {
                var c=book.bookContents.item(i);
                chapters.push([c.id,c.name,c.fullName.fsName,String(c.status),c.documentPageRange]);
            }
            if (action==='preflightPlan') {
                var pf=book.preflightBookOptions;
                return [chapters,pf.preflightWorkingProfile,String(pf.preflightProfilePolicy),
                    String(pf.preflightWhichLayers),pf.preflightIncludeObjectsOnPasteboard,pf.preflightIncludeNonprintingObjects];
            }
            return [summary(book),book.automaticPagination,chapters];
        }
        if (action==='add') {
            var source=File(options.documentPath);
            if (!source.exists) throw Error('Chapter not found: '+source.fsName);
            for (i=0;i<book.bookContents.length;i++) {
                if (same(book.bookContents.item(i).fullName,source)) return summary(book);
            }
            book.bookContents.add(source);
        } else if (action==='properties') {
            var previous={},changed=[];
            try {
                for (var key in options.values) {
                    if (typeof book[key]!=='boolean') throw Error('Unsupported book property: '+key);
                    previous[key]=book[key];
                    book[key]=options.values[key];
                    changed.push(key);
                    if (book[key]!==options.values[key]) throw Error('InDesign did not apply '+key);
                }
            } catch (error) {
                for (i=changed.length-1;i>=0;i--) book[changed[i]]=previous[changed[i]];
                throw error;
            }
        } else {
            if (action==='updateAllCrossReferences') {
                for (i=0;i<book.bookContents.length;i++) {
                    var chapter=book.bookContents.item(i);
                    if (!chapter.fullName.exists) throw Error('Cannot update cross-references. Chapter missing: '+chapter.fullName.fsName);
                    if (String(chapter.status)==='DOCUMENT_IN_USE') throw Error('Chapter in use: '+chapter.fullName.fsName);
                }
            }
            book[action]();
        }
        book.save();
        return summary(book);
    } finally {
        try {if(closeAfter) {var owned=findBook(file);if(owned) owned.close(SaveOptions.NO);}}
        finally {app.scriptPreferences.userInteractionLevel=old;}
    }
}

function outputBook(book,file,options,action,same,findBook) {
    var i;
    if (!book.bookContents.length) throw Error('Book has no chapters');
    var files=[], chapterNames=[], sourceBook=book, stagedBook=null;
    for (i=0;i<book.bookContents.length;i++) {
        var member=book.bookContents.item(i);
        var chapter=member.fullName;
        if (!chapter.exists) throw Error('Chapter missing: '+chapter.fsName);
        files.push(chapter);
        chapterNames.push(member.name);
    }
    // Book output repaginates chapters and dirties the book even for PDF export.
    // Snapshot open chapter edits and give the native output operation its own INDB/INDDs.
    var staging=Folder(options.work+'/source');
    if (!staging.create()) throw Error('Cannot create temporary book directory');
    var stagedPath=File(staging.fullName+'/'+book.fullName.name);
    if (!book.fullName.copy(stagedPath)) throw Error('Cannot copy the source book');
    for (i=0;i<files.length;i++) {
        var location=Folder(staging.fullName+'/chapter-'+(i+1));
        if (!location.create()) throw Error('Cannot create temporary chapter directory');
        var original=files[i], local=File(location.fullName+'/'+original.name), current=null;
        for (var j=0;j<app.documents.length;j++) {
            var candidate=app.documents.item(j);
            try {if (same(candidate.fullName,original)) {current=candidate;break;}} catch (_) {}
        }
        if (current) current.saveACopy(local);
        else if (!original.copy(local)) throw Error('Cannot copy chapter: '+original.fsName);
        files[i]=local;
    }
    var pdf=app.pdfExportPreferences, epub=app.epubViewingAppsPreferences;
    var previousView=pdf.viewPDF, previousEpub=epub.viewDocumentAfterExport;
    var spread=pdf.exportReaderSpreads, singles=pdf.exportAsSinglePages, range=pdf.pageRange;
    try {
        app.open(stagedPath);
        stagedBook=findBook(stagedPath);
        sourceBook=findBook(file);
        if (!sourceBook || !stagedBook) throw Error('Cannot resolve working book');
        stagedBook.automaticPagination=false;
        // Retain native chapter IDs and metadata wherever possible.
        for (i=0;i<files.length;i++) {
            if (i<stagedBook.bookContents.length) stagedBook.bookContents.item(i).replace(files[i]);
            else stagedBook.bookContents.add(files[i]);
        }
        while (stagedBook.bookContents.length>files.length) stagedBook.bookContents.lastItem().remove();
        for (i=0;i<sourceBook.reflect.properties.length;i++) {
            var setting=sourceBook.reflect.properties[i].name;
            if (/^synchronize/.test(setting) || /^(repaginationOption|insertBlankPage|automaticDocumentConversion|mergeIdenticalLayers|smartMatchStyleGroups|label)$/.test(setting)) {
                stagedBook[setting]=sourceBook[setting];
            }
        }
        var styleIndex=sourceBook.styleSourceDocument.index;
        if (stagedBook.styleSourceDocument.index!==styleIndex) {
            var styleDoc=app.open(files[styleIndex],false);
            try {stagedBook.styleSourceDocument=styleDoc;}
            finally {styleDoc.close(SaveOptions.NO);}
        }
        if (sourceBook.modified) {
            stagedBook.epubExportPreferences.properties=sourceBook.epubExportPreferences.properties;
            if (action==='print' && options.printerPreset==='CUSTOM') {
                stagedBook.printPreferences.properties=sourceBook.printPreferences.properties;
            }
        }
        stagedBook.automaticPagination=sourceBook.automaticPagination;
        stagedBook.save();
        pdf.viewPDF=false;
        epub.viewDocumentAfterExport=false;
        pdf.exportReaderSpreads=false;
        pdf.exportAsSinglePages=false;
        pdf.pageRange=PageRange.ALL_PAGES;
        if (action==='print') {
            var printPrefs=stagedBook.printPreferences, preset=options.printerPreset;
            if (preset==='DEFAULT_VALUE') printPrefs.activePrinterPreset=PrinterPresetTypes.DEFAULT_VALUE;
            else if (preset!=='CUSTOM') {
                var namedPreset=null;
                for(i=0;i<app.printerPresets.length;i++) if(app.printerPresets.item(i).name===preset) {namedPreset=app.printerPresets.item(i);break;}
                if (!namedPreset) throw Error('Printer preset unavailable: '+preset);
                printPrefs.activePrinterPreset=namedPreset;
            }
            if (options.output) {
                printPrefs.printer=Printer.POSTSCRIPT_FILE;
                printPrefs.printFile=File(options.output);
                if (printPrefs.printer!==Printer.POSTSCRIPT_FILE || !same(printPrefs.printFile,File(options.output))) throw Error('Cannot select PostScript output');
                stagedBook.print(false);
            } else {
                if (options.printDialog) app.scriptPreferences.userInteractionLevel=UserInteractionLevels.INTERACT_WITH_ALL;
                try {stagedBook.print(options.printDialog);}
                finally {app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;}
            }
        } else if (action==='package') {
            if (!stagedBook.packageForPrint(Folder(options.output),options.copyingFonts,options.copyingLinkedGraphics,
                options.copyingProfiles,options.updatingGraphics,options.includingHiddenLayers,
                options.ignorePreflightErrors,options.creatingReport,options.includeIdml,options.includePdf)) {
                var issues=[];
                for (i=0;i<files.length;i++) {
                    var inspect=app.open(files[i],false);
                    try {
                        for(var q=0;q<inspect.links.length;q++) {
                            var link=inspect.links.item(q);
                            if(link.status!==LinkStatus.NORMAL && link.status!==LinkStatus.LINK_EMBEDDED) issues.push(chapterNames[i]+': '+link.name+' ('+link.status+')');
                        }
                    } finally {inspect.close(SaveOptions.NO);}
                }
                throw Error('InDesign could not package the book'+(issues.length?': '+issues.join(', '):options.ignorePreflightErrors?'':'. Check the book’s print preflight findings.'));
            }
        } else if (options.format==='HTML') {
            for (i=0;i<files.length;i++) {
                var doc=null;
                try {
                    doc=app.open(files[i],false);
                    doc.htmlExportPreferences.viewDocumentAfterExport=false;
                    doc.exportFile(ExportFormat.HTML,File(options.output+'/chapter-'+(i+1)+'.html'),false);
                } finally {
                    if (doc && doc.isValid) doc.close(SaveOptions.NO);
                }
            }
        } else {
            stagedBook.exportFile(options.format==='PDF'?ExportFormat.PDF_TYPE:ExportFormat.EPUB,File(options.output),false);
        }
        return chapterNames;
    } finally {
        try {var toClose=findBook(stagedPath);if (toClose) toClose.close(SaveOptions.NO);}
        finally {
            pdf.pageRange=range;
            pdf.exportAsSinglePages=singles;
            pdf.exportReaderSpreads=spread;
            pdf.viewPDF=previousView;
            epub.viewDocumentAfterExport=previousEpub;
        }
    }
}

function unpack(row) {
    const [name,filePath,modified,saved,documentCount]=row;
    return {name,filePath,modified,saved,documentCount};
}

export async function nativeBookAction(action,options) {
    const output = ['export','package','print'].includes(action) ? outputBook.toString() : 'null';
    const script='('+operate.toString()+')('+JSON.stringify(options)+','+JSON.stringify(action)+','+output+')';
    return ScriptExecutor.executeViaUXP('return await app.doScript('+JSON.stringify(script)+',require("indesign").ScriptLanguage.JAVASCRIPT)');
}

export async function bookAction(action,args={},operation) {
    const file = args.bookPath??args.filePath;
    const bookPath = action==='list' ? undefined : resolve(file);
    if (bookPath && extname(bookPath).toLowerCase()!=='.indb') throw Error('Provide an INDB book path');
    if (action==='create') await mkdir(dirname(bookPath),{recursive:true});
    const options={bookPath};
    if (action==='add') options.documentPath=resolve(args.documentPath);
    if (action==='close') {
        options.saveOptions=args.saveOptions??'ASK';
        if (!['ASK','SAVE','DISCARD'].includes(options.saveOptions)) throw Error('Invalid save option');
    }
    if (action==='properties') {
        const {bookPath:ignored,...values}=args;
        const allowed=bookToolDefinitions.find(t=>t.name==='set_book_properties').inputSchema.properties;
        for (const [k,v] of Object.entries(values)) if (!Object.hasOwn(allowed,k) || typeof v!=='boolean') throw Error('Invalid book property '+k);
        options.values=values;
    }
    const result=await nativeBookAction(action,options);
    if (action==='list') {
        const books=result.map(unpack);
        return {...formatResponse('Total books: '+books.length+'\n'+books.map(b=>b.name+' — '+b.filePath).join('\n'),operation),details:{books}};
    }
    if (action==='info') {
        const [row,automaticPagination,chapters]=result;
        const contents=chapters.map(([id,name,filePath,status,pageRange])=>{
            const nums=/^(\d+)(?:\s*[-–]\s*(\d+))?$/.exec(pageRange);
            return {id,name,filePath,status,pageRange,pageCount:nums?Number(nums[2]??nums[1])-Number(nums[1])+1:null};
        });
        const info={...unpack(row),automaticPagination,contents};
        const text=info.name+'\nNumber of Documents: '+info.documentCount+'\n'+contents.map((c,i)=>(i+1)+'. '+c.name+'  '+c.pageRange+'  '+c.status).join('\n');
        return {...formatResponse(text,operation),details:info};
    }
    if (action==='close') return formatResponse({closed:result},operation);
    return {...formatResponse(operation+': '+bookPath,operation),details:unpack(result)};
}
