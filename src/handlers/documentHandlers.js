import {cloudDocument} from './cloudDocuments.js';
import {cleanupDocument} from './cleanupDocument.js';
import {documentPreferences} from './documentPreferences.js';
import {documentLayers} from './organizeLayers.js';
import {createDocument,inspectDocument} from './documentInventory.js';
import {inspectDocumentXml,exportDocumentXml} from './documentXml.js';
import {mergeData} from './dataMerge.js';
import {documentNavigation} from './documentNavigation.js';
import {searchDocument} from './searchDocument.js';
import {validate} from './validate.js';
import {layoutPreferences} from './layoutPreferences.js';
import {gridSettings} from './gridSettings.js';
import { fileURLToPath, pathToFileURL } from 'node:url';
/**
 * Comprehensive Document management handlers
 * Merged from documentHandlers.js and documentAdvancedHandlers.js
 */
import { existsSync } from 'fs';
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';
import { sessionManager } from '../core/sessionManager.js';

export class DocumentHandlers {
    /**
     * Helper function to ensure we have an active document
     */
    static async ensureActiveDocument() {
        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            let doc = app.activeDocument;
            if (!doc) {
                if (app.documents.length > 0) {
                    doc = app.documents.item(0);
                    app.activeDocument = doc;
                    return { success: true, message: 'Document activated: ' + doc.name };
                } else {
                    return { success: false, error: 'No document open' };
                }
            }
            return { success: true, message: 'Document already active: ' + doc.name };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Ensure Active Document")
            : formatErrorResponse(result?.error || 'Failed to ensure active document', "Ensure Active Document");
    }

    /**
     * Get information about the active document
     */
    static async getDocumentInfo() {
        const result = await ScriptExecutor.executeViaUXP(`
            if (app.documents.length === 0) {
                return { error: 'No document open' };
            }
            const doc = app.activeDocument;
            let filePath = doc.isCloudDocument ? doc.cloudPath : 'Unsaved';
            if (doc.saved && !doc.isCloudDocument) {
                try {
                    const file = await doc.fullName;
                    filePath = typeof file === 'string' ? file : file.nativePath || file.url;
                } catch (error) {
                    // UXP 20.4 reports the resolved file URL when it cannot materialize the Entry.
                    const match = String(error.message).match(/^Could not find an entry of '(file:.*)'$/);
                    if (!match) throw error;
                    filePath = match[1];
                }
            }
            const savedUnit = app.scriptPreferences.measurementUnit;
            try {
                app.scriptPreferences.measurementUnit = require('indesign').MeasurementUnits.MILLIMETERS;
                return {
                    documentId: doc.id,
                    name: doc.name,
                    filePath,
                    pages: doc.pages.length,
                    spreads: doc.spreads.length,
                    layers: doc.layers.length,
                    masterSpreads: doc.masterSpreads.length,
                    width: doc.documentPreferences.pageWidth,
                    height: doc.documentPreferences.pageHeight,
                    facingPages: doc.documentPreferences.facingPages,
                    bleedTop: doc.documentPreferences.documentBleedTopOffset,
                    bleedBottom: doc.documentPreferences.documentBleedBottomOffset,
                    bleedInside: doc.documentPreferences.documentBleedInsideOrLeftOffset,
                    bleedOutside: doc.documentPreferences.documentBleedOutsideOrRightOffset,
                    marginTop: doc.marginPreferences.top,
                    marginBottom: doc.marginPreferences.bottom,
                    marginLeft: doc.marginPreferences.left,
                    marginRight: doc.marginPreferences.right
                };
            } finally {
                app.scriptPreferences.measurementUnit = savedUnit;
            }
        `);

        if (result?.error) {
            return formatErrorResponse(result.error, "Get Document Info");
        }

        if (result) {
            if (result.filePath?.startsWith('file:')) result.filePath = fileURLToPath(result.filePath);
            sessionManager.setActiveDocument({
                documentId:result.documentId, name: result.name,
                path: result.filePath,
                pages: result.pages,
                width: result.width,
                height: result.height
            });
            sessionManager.setPageDimensions({
                width: result.width,
                height: result.height
            });
        }

        return formatResponse(result, "Get Document Info");
    }

    /**
     * Create a new document
     */
    static createDocument(args) {
        return createDocument(args);
    }

    /**
     * Open an existing document
     */
    static async openDocument(args) {
        const { filePath } = args;

        if (!existsSync(filePath)) {
            return formatErrorResponse(`File not found: ${filePath}`, "Open Document");
        }

        const code = `
            const prefs = app.scriptPreferences;
            const previous = prefs.userInteractionLevel;
            try {
                prefs.userInteractionLevel = require('indesign').UserInteractionLevels.NEVER_INTERACT;
                const opened = await app.open(${JSON.stringify(filePath)});
                const linkIssues = [];
                for (let i=0; i<opened.links.length; i++) {
                    const link=opened.links.item(i);
                    const status=String(link.status);
                    if (status === 'NORMAL' || status === 'LINK_EMBEDDED') continue;
                    const issue = {id:link.id, name:link.name, status};
                    try { issue.filePath = link.filePath; } catch {}
                    try { issue.page = link.parent.parentPage.name; } catch {}
                    linkIssues.push(issue);
                }
                return {success:true, documentId:opened.id, message:'Document opened: '+opened.name, linkIssues};
            } finally {prefs.userInteractionLevel=previous;}

        `;
        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Open Document")
            : formatErrorResponse(result?.error || 'Failed to open document', "Open Document");
    }

    static async relinkFile({documentId, linkId, filePath}) {
        if (!Number.isInteger(documentId) || !Number.isInteger(linkId) || !existsSync(filePath)) {
            return formatErrorResponse('Provide an open document ID, link ID and existing replacement file.', 'Relink File');
        }
        const code = `
            const doc = app.documents.itemByID(${documentId});
            if (!doc.isValid) throw Error('Document is no longer open');
            const link = doc.links.itemByID(${linkId});
            if (!link.isValid) throw Error('Link not found in the selected document');
            const prefs = app.scriptPreferences;
            const previous = prefs.userInteractionLevel;
            try {
                prefs.userInteractionLevel = require('indesign').UserInteractionLevels.NEVER_INTERACT;
                await link.relink(${JSON.stringify(pathToFileURL(filePath).href.replace(/^file:\/\/\/(?=[a-z]:)/i, 'file:'))});
                if (String(link.status) === 'LINK_OUT_OF_DATE') await link.update();
                const status = String(link.status);
                if (status !== 'NORMAL') throw Error('Link status after relink: ' + status);
                return {documentId:doc.id, linkId:link.id, name:link.name, filePath:link.filePath, status};
            } finally { prefs.userInteractionLevel = previous; }
        `;
        return formatResponse(await ScriptExecutor.executeViaUXP(code), 'Relink File');
    }

    /**
     * Save the active document
     */
    static async saveDocument(args) {
        const { filePath } = args;

        // M6: calling doc.save() with no path on a never-saved document opens a system
        // dialog that blocks the UXP event loop until dismissed. Require filePath if unsaved.
        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const doc = app.activeDocument;
            ${filePath
                ? `await doc.save(${JSON.stringify(filePath)});`
                : `
            if (!doc.saved) {
                return { success: false, error: 'Document has never been saved. Provide a filePath to save to a new location.' };
            }
            await doc.save();`
            }
            return { success: true, message: 'Document saved' };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Save Document")
            : formatErrorResponse(result?.error || 'Failed to save document', "Save Document");
    }

    /**
     * Close the active document
     */
    static async closeDocument(args = {}) {
        const { saveOptions = 'ASK' } = args;

        if (!['ASK','SAVE','DISCARD'].includes(saveOptions)) {
            return formatErrorResponse('Use ASK, SAVE or DISCARD', 'Close Document');
        }
        const code = `
            if (!app.documents.length) return {success:false,error:'No document to close'};
            const doc = app.activeDocument;
            const mode = ${JSON.stringify(saveOptions)};
            if (mode === 'ASK' && doc.modified) {
                return {success:false,error:'Document has changes. Choose SAVE or DISCARD.'};
            }
            if (mode === 'SAVE' && !doc.saved) {
                return {success:false,error:'Provide a filePath to save_document first.'};
            }
            const docName = doc.name;
            const {SaveOptions} = require('indesign');
            if (mode === 'SAVE') await doc.save();
            await doc.close(SaveOptions.NO);
            return {success:true,message:'Document closed: '+docName};
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Close Document")
            : formatErrorResponse(result?.error || 'Failed to close document', "Close Document");
    }

    // =================== DOCUMENT ADVANCED TOOLS ===================

    /**
     * Run preflight on the document
     */
    static async preflightDocument(args) {
        const { profile = 'Basic', includeWarnings = true } = args;

        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const profiles = app.preflightProfiles.everyItem().getElements();
            const requested = ${JSON.stringify(profile)};
            const selected = profiles.find(p => p.name === requested)
                || profiles.find(p => p.name === '[' + requested + ']');
            if (!selected) {
                return {success:false, error:'Unknown preflight profile: ' + requested +
                    '. Available profiles: ' + profiles.map(p => p.name).join(', ')};
            }
            const process = app.preflightProcesses.add(app.activeDocument, selected);
            try {
                if (await process.waitForProcess(15)) {
                    return {success:false, error:'InDesign preflight did not finish in 15 seconds'};
                }
                const [documentName, profileName, rows] = await process.aggregatedResults;
                const findings = rows.map(([parentNodeId, name, page, problem, details]) =>
                    ({parentNodeId, name, page, problem, details}));
                const report = {success:true, documentName, profile:profileName,
                    isValid:findings.length === 0, findings, summary:process.processResults};
                if (${Boolean(includeWarnings)}) {
                    report.warnings = [];
                    report.warningInfo = 'InDesign reports profile violations without a separate warning severity.';
                }
                return report;
            } finally { await process.remove(); }
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Preflight Document")
            : formatErrorResponse(result?.error || 'Failed to preflight document', "Preflight Document");
    }

    /**
     * Zoom to fit page in view
     */
    static async zoomToPage(args) {
        const { pageIndex, zoomLevel = 100 } = args;
        if (!Number.isInteger(pageIndex) || pageIndex < 0 || !Number.isFinite(zoomLevel) || zoomLevel < 5 || zoomLevel > 4000) {
            return formatErrorResponse('Provide a zero-based page index and a zoom percentage from 5 to 4000.', 'Zoom to Page');
        }

        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) {
                return { success: false, error: 'Page index out of range' };
            }
            const page = doc.pages.item(${pageIndex});
            const window = app.activeWindow;
            window.activePage = page;
            window.zoomPercentage = ${zoomLevel};
            return {success:true, pageIndex:window.activePage.documentOffset, zoomLevel:window.zoomPercentage};
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Zoom to Page")
            : formatErrorResponse(result?.error || 'Failed to zoom to page', "Zoom to Page");
    }

    /**
     * Perform data merge operation
     */
    static dataMerge(args) {
        return mergeData(args);
    }

    // =================== DOCUMENT ELEMENTS & STYLES ===================

    /**
     * Get all elements in the document
     */
    static getDocumentElements(args) {
        return inspectDocument('elements',args);
    }

    static getDocumentStyles(args) {
        return inspectDocument('styles',args);
    }

    static getDocumentColors(args) {
        return inspectDocument('colors',args);
    }

    // =================== DOCUMENT PREFERENCES ===================

    /**
     * Get document preferences
     */
    static getDocumentPreferences(args) {
        return documentPreferences(args);
    }

    static setDocumentPreferences(args) {
        return documentPreferences(args,true);
    }

    // =================== DOCUMENT STORIES & TEXT ===================

    /**
     * Get all stories in the document
     */
    static async getDocumentStories(args) {
        const { includeOverset = true, includeHidden = false } = args;

        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const doc = app.activeDocument;
            const stories = [];
            for (let i = 0; i < doc.stories.length; i++) {
                const story = doc.stories.item(i);
                const frames = Array.from(story.textContainers);
                const visible = frame => {
                    if (frame.itemLayer?.visible === false) return false;
                    let item = frame;
                    while (item && item.id !== doc.id && item !== app) {
                        if (item.visible === false) return false;
                        if (!item.parent || item.parent === item) break;
                        item = item.parent;
                    }
                    return true;
                };
                const included = ${includeHidden} ? frames : frames.filter(visible);
                if (frames.length && !included.length) continue;
                let contents = '';
                if (included.length === frames.length && (${includeOverset} || !story.overflows)) {
                    contents = String(story.contents);
                } else {
                    for (const frame of included) {
                        contents += String(frame.contents);
                        if (contents.length >= 50) break;
                    }
                    const last = frames[frames.length - 1];
                    if (${includeOverset} && story.overflows && included.includes(last) && contents.length < 50) {
                        const start = last.insertionPoints.lastItem().index;
                        if (start < story.characters.length) contents += String(story.characters.itemByRange(start, -1).contents);
                    }
                }
                stories.push({id:story.id, name:story.name ?? '', contents:contents.slice(0, 50),
                    overset:story.overflows, hidden:frames.length > 0 && !frames.some(visible),
                    frameIds:included.map(frame => frame.id)});
            }
            return { success: true, count: stories.length, stories };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Get Document Stories")
            : formatErrorResponse(result?.error || 'Failed to get document stories', "Get Document Stories");
    }

    /**
     * Find text across the entire document
     */
    static async findTextInDocument(args) {
        return formatResponse(await searchDocument(args), 'Find Text in Document');
    }

    // =================== DOCUMENT LAYERS & ORGANIZATION ===================

    /**
     * Get all layers in the document
     */
    static getDocumentLayers(args) {
        return documentLayers(args);
    }

    static organizeDocumentLayers(args) {
        return documentLayers(args,true);
    }

    // =================== DOCUMENT HYPERLINKS & INTERACTIVITY ===================

    /**
     * Get all hyperlinks in the document
     */
    static getDocumentHyperlinks(args) {
        return documentNavigation('listLinks',args);
    }

    static createDocumentHyperlink(args) {
        return documentNavigation('createLink',args);
    }

    static getDocumentSections(args) {
        return documentNavigation('listSections',args);
    }

    static createDocumentSection(args) {
        return documentNavigation('createSection',args);
    }
    // =================== DOCUMENT XML & STRUCTURE ===================

    /**
     * Get XML structure of the document
     */
    static getDocumentXmlStructure(args) {
        return inspectDocumentXml(args);
    }

    static exportDocumentXml(args) {
        return exportDocumentXml(args);
    }

    // =================== DOCUMENT CLOUD & COLLABORATION ===================

    /**
     * Save document to Adobe Creative Cloud
     */
    static saveDocumentToCloud(args) {
        return cloudDocument('save',args);
    }

    static openCloudDocument(args) {
        return cloudDocument('open',args);
    }

    // =================== DOCUMENT GRID & LAYOUT ===================

    /**
     * Get comprehensive grid settings for the document
     */
    static async getDocumentGridSettings() {
        return gridSettings({}, "Get Document Grid Settings");
    }

    static async setDocumentGridSettings(args) {
        return gridSettings(args, "Set Document Grid Settings");
    }

    static async getDocumentLayoutPreferences() {
        return layoutPreferences({}, "Get Document Layout Preferences");
    }

    static async setDocumentLayoutPreferences(args) {
        return layoutPreferences(args, "Set Document Layout Preferences");
    }

    // =================== DOCUMENT VALIDATION & CLEANUP ===================

    /**
     * Validate document structure and content
     */
    static async validateDocument(args) {
        return validate(args);
    }

    /**
     * Clean up document (remove unused elements)
     */
    static cleanupDocument(args) {
        return cleanupDocument(args);
    }
}
