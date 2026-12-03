import { mkdtemp, rename, rm, open } from 'node:fs/promises';
import { dirname, extname, isAbsolute, join } from 'node:path';
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse } from '../utils/stringUtils.js';

async function exportInDesignCopy(options) {
    const {ExportFormat, SaveOptions, EpubCover, UserInteractionLevels} = require('indesign');
    if (!app.documents.length) throw Error('Open a document first');
    const original = app.activeDocument;
    const interaction = app.scriptPreferences.userInteractionLevel;
    const viewing = app.epubViewingAppsPreferences;
    const preview = viewing.viewDocumentAfterExport;
    let copy;
    try {
        app.scriptPreferences.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;
        viewing.viewDocumentAfterExport = false;
        await original.saveACopy(options.copyPath);
        copy = await app.open(options.copyPath, false);
        const prefs = copy.epubExportPreferences;
        prefs.generateCascadeStyleSheet = options.includeStyles;
        if (!options.includeStyles) {
            prefs.includeClassesInHTML = false;
            prefs.preserveLocalOverride = false;
            if (prefs.externalStyleSheets?.length) prefs.externalStyleSheets = [];
            prefs.embedFont = false;
        }
        if (!options.includeImages) {
            prefs.epubCover = EpubCover.NONE;
            for (const graphic of Array.from(copy.allGraphics).reverse()) {
                if (graphic.isValid) graphic.remove();
            }
        }
        await copy.exportFile(ExportFormat.EPUB, options.outputPath, false);
    } finally {
        try { if (copy && copy.isValid) copy.close(SaveOptions.NO); }
        finally { try { viewing.viewDocumentAfterExport = preview; } finally {app.scriptPreferences.userInteractionLevel = interaction;} }
    }
    return true;
}

export async function exportEPUB({ filePath, includeImages = true, includeStyles = true }) {
    if (!isAbsolute(filePath) || extname(filePath).toLowerCase() !== '.epub') throw Error('Provide an absolute .epub output path');
    const directory = await mkdtemp(join(dirname(filePath), '.indesign-epub-'));
    const outputPath = join(directory, 'export.epub');
    try {
        const options = {copyPath:join(directory,'source.indd'),outputPath,includeImages,includeStyles};
        await ScriptExecutor.executeViaUXP('return ('+exportInDesignCopy.toString()+')('+JSON.stringify(options)+')');
        const file = await open(outputPath, 'r');
        try {
            const header = Buffer.alloc(58);
            await file.read(header,0,58,0);
            if (header.readUInt32LE(0)!==0x04034b50 || !header.includes(Buffer.from('application/epub+zip'))) throw Error('Invalid EPUB output');
        } finally {await file.close();}
        await rename(outputPath,filePath);
        return formatResponse({filePath,includeImages,includeStyles},'Export EPUB');
    } finally {await rm(directory,{recursive:true,force:true,maxRetries:8,retryDelay:150});}
}
