import { runLayoutCommand } from './layoutCommands.js';
/**
 * Page management handlers
 */
import { pageGeometry } from './pageGeometry.js';
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';
import { resolveSwatch } from '../utils/colorUtils.js';

async function changePageOrder(action, title, args) {
    const {pageIndex, binding = 'DEFAULT_VALUE'} = args;
    const position = args.position ?? args.newPosition ?? 'AT_END';
    const reference = action === 'add' ? (args.referencePage ?? 0) : args.referencePageIndex;
    const relative = position === 'BEFORE' || position === 'AFTER';
    if (!['AT_END','AT_BEGINNING','BEFORE','AFTER'].includes(position) ||
        (action !== 'add' && (!Number.isInteger(pageIndex) || pageIndex < 0)) ||
        (relative && (!Number.isInteger(reference) || reference < 0)) ||
        (action === 'move' && !['DEFAULT_VALUE','LEFT_ALIGN','RIGHT_ALIGN'].includes(binding))) {
        return formatErrorResponse('Invalid page index, reference, position or binding', title);
    }
    const options = {action, pageIndex, reference, position, relative, binding};
    const result = await ScriptExecutor.executeViaUXP(`
        const o = ${JSON.stringify(options)};
        const I = require('indesign');
        if (!app.documents.length) throw Error('No document open');
        const pages = app.activeDocument.pages;
        if (o.pageIndex >= pages.length || (o.relative && o.reference >= pages.length)) {
            throw Error('Page index out of range');
        }
        const loc = I.LocationOptions[o.position];
        const ref = o.relative ? pages.itemByID(pages.item(o.reference).id) : undefined;
        let page;
        if (o.action === 'add') {
            page = pages.add(loc,ref);
            // On facing pages, add(BEFORE) can insert before the entire spread.
            if (o.relative && page.documentOffset !== o.reference + Number(o.position === 'AFTER')) {
                page = pages.itemByID(page.id);
                try { page.move(loc,ref); }
                catch (error) { page.remove(); throw error; }
            }
        } else {
            const id = pages.item(o.pageIndex).id;
            const source = pages.itemByID(id);
            if (o.action === 'duplicate') {
                page = source.duplicate(loc,ref);
            } else {
                if (ref && id === ref.id) throw Error('A page cannot move relative to itself');
                source.move(loc,ref,I.BindingOptions[o.binding]);
                page = pages.itemByID(id);
            }
        }
        const info = {success:true, pageId:page.id, pageIndex:page.documentOffset, name:page.name, totalPages:pages.length};
        if (o.action === 'duplicate') info.newPageIndex = info.pageIndex;
        return info;
    `);
    return formatResponse(result, title);
}

export class PageHandlers {
    /**
     * Add a new page to the document
     */
    static async addPage(args) {
        return changePageOrder('add', 'Add Page', args);
    }

    /**
     * Get detailed information about a specific page
     */
    static async getPageInfo(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            return {
                success: true,
                index: page.documentOffset,
                name: page.name,
                label: page.label,
                bounds: page.bounds,
                side: String(page.side),
                appliedMaster: page.appliedMaster?.isValid ? page.appliedMaster.name : 'None',
                pageColor: String(page.pageColor),
                optionalPage: page.optionalPage,
                layoutRule: String(page.layoutRule),
                snapshotBlendingMode: String(page.snapshotBlendingMode),
                appliedTrapPreset: page.appliedTrapPreset.name
            };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Get Page Info")
            : formatErrorResponse(result?.error || 'Failed to get page info', "Get Page Info");
    }

    /**
     * Navigate to a specific page
     */
    static async navigateToPage(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            doc.layoutWindows.item(0).activePage = doc.pages.item(${pageIndex});
            return { success: true, pageIndex: ${pageIndex} };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Navigate to Page")
            : formatErrorResponse(result?.error || 'Failed to navigate to page', "Navigate to Page");
    }

    /**
     * Delete a specific page from the document
     */
    static async deletePage(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            if (doc.pages.length < 2) throw Error('Cannot delete the only page');
            doc.pages.item(${pageIndex}).remove();
            return { success: true, totalPages: doc.pages.length };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Delete Page")
            : formatErrorResponse(result?.error || 'Failed to delete page', "Delete Page");
    }

    /**
     * Duplicate a specific page
     */
    static async duplicatePage(args) {
        return changePageOrder('duplicate', 'Duplicate Page', args);
    }

    /**
     * Move a page to a different position
     */
    static async movePage(args) {
        return changePageOrder('move', 'Move Page', args);
    }

    /**
     * Get all pages in the document
     */
    static async getAllPages(args) {
        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            const pages = [];
            for (let i = 0; i < doc.pages.length; i++) {
                const page = doc.pages.item(i);
                pages.push({
                    index: i,
                    name: page.name,
                    label: page.label,
                    appliedMaster: page.appliedMaster?.isValid ? page.appliedMaster.name : 'None'
                });
            }
            return { success: true, totalPages: doc.pages.length, pages };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Get All Pages")
            : formatErrorResponse(result?.error || 'Failed to get pages', "Get All Pages");
    }

    // =================== ADVANCED PAGE PROPERTIES ===================

    /**
     * Set properties for a page
     */
    static async setPageProperties(args) {
        const code = `
            const a = ${JSON.stringify(args)}, I = require('indesign');
            if (!app.documents.length) throw Error('Open a document first');
            const doc = app.activeDocument;
            if (!Number.isInteger(a.pageIndex) || a.pageIndex<0 || a.pageIndex>=doc.pages.length) throw Error('Invalid page index');
            const page = doc.pages.item(a.pageIndex);
            const props = {};
            if (a.label !== undefined) props.label = a.label;
            if (a.optionalPage !== undefined) props.optionalPage = a.optionalPage;
            if (a.pageColor !== undefined) {
                const text = a.pageColor.trim();
                const rgb = text.split(',').map(s=>s.trim());
                const value = rgb.length===3 && rgb.every(v=>v!=='' && Number.isFinite(+v) && +v>=0 && +v<=255) ? rgb.map(Number) :
                    I.UIColors[text.toUpperCase()] ?? I.PageColorOptions[text.toUpperCase()];
                if (value==null) throw Error('Unknown page color: '+text);
                props.pageColor = value;
            }
            for (const [key,type] of [['layoutRule',I.LayoutRuleOptions],['snapshotBlendingMode',I.SnapshotBlendingModes]]) {
                if (a[key]===undefined) continue;
                if (type[a[key]]==null) throw Error('Invalid '+key);
                props[key] = type[a[key]];
            }
            if (a.appliedTrapPreset !== undefined) {
                let preset = doc.trapPresets.itemByName(a.appliedTrapPreset);
                if (!preset.isValid) {
                    preset = Array.from({length:doc.trapPresets.length},(_,i)=>doc.trapPresets.item(i))
                        .find(item=>item.name === a.appliedTrapPreset);
                }
                if (!preset?.isValid) throw Error('Unknown trap preset: '+a.appliedTrapPreset);
                props.appliedTrapPreset = preset;
            }
            const original = {};
            for (const key of Object.keys(props)) original[key] = page[key];
            try {page.properties = props;}
            catch (error) {page.properties = original; throw error;}
            return {success:true,pageId:page.id};
        `;
        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Set Page Properties")
            : formatErrorResponse(result?.error || 'Failed to set page properties', "Set Page Properties");
    }

    /**
     * Adjust page layout with new dimensions and margins
     */
    static async adjustPageLayout(args) {
        return pageGeometry('adjust', args, 'Adjust Page Layout');
    }

    /**
     * Resize a page
     */
    static async resizePage(args) {
        return pageGeometry('resize', args, 'Resize Page');
    }

    /**
     * Place a file on a page
     */
    static async placeFileOnPage(args) {
        return runLayoutCommand('place_file_on_page', args);
    }

    /**
     * Place XML content on a page
     */
    static async placeXmlOnPage(args) {
        return runLayoutCommand('place_xml_on_page', args);
    }

    /**
     * Create a snapshot of the current page layout
     */
    static async snapshotPageLayout(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            page.snapshotCurrentLayout();
            return { success: true };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Snapshot Page Layout")
            : formatErrorResponse(result?.error || 'Failed to create snapshot', "Snapshot Page Layout");
    }

    /**
     * Delete the layout snapshot for a page
     */
    static async deletePageLayoutSnapshot(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            page.deleteLayoutSnapshot();
            return { success: true };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Delete Page Layout Snapshot")
            : formatErrorResponse(result?.error || 'Failed to delete snapshot', "Delete Page Layout Snapshot");
    }

    /**
     * Delete all layout snapshots for a page
     */
    static async deleteAllPageLayoutSnapshots(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            page.deleteAllLayoutSnapshots();
            return { success: true };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Delete All Page Layout Snapshots")
            : formatErrorResponse(result?.error || 'Failed to delete all snapshots', "Delete All Page Layout Snapshots");
    }

    /**
     * Reframe (resize) a page
     */
    static async reframePage(args) {
        return pageGeometry('reframe', args, 'Reframe Page');
    }

    /**
     * Create guides on a page
     */
    static async createPageGuides(args) {
        return pageGeometry('guides', args, 'Create Page Guides');
    }

    /**
     * Select a page
     */
    static async selectPage(args) {
        const { pageIndex, selectionMode = 'REPLACE_WITH' } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            const { SelectionOptions } = require('indesign');
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            page.select(SelectionOptions[${JSON.stringify(selectionMode)}] || SelectionOptions.REPLACE_WITH);
            return { success: true };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Select Page")
            : formatErrorResponse(result?.error || 'Failed to select page', "Select Page");
    }

    /**
     * Get a summary of content on a page
     */
    static async getPageContentSummary(args) {
        const { pageIndex } = args;
        if (!Number.isInteger(pageIndex)) throw Error('Invalid page index');

        const code = `
            if (app.documents.length === 0) return { success: false, error: 'No document open' };
            const doc = app.activeDocument;
            if (${pageIndex} < 0 || ${pageIndex} >= doc.pages.length) return { success: false, error: 'Page index out of range' };
            const page = doc.pages.item(${pageIndex});
            return {
                success: true,
                pageName: page.name,
                textFrames: page.textFrames?.length ?? 0,
                rectangles: page.rectangles?.length ?? 0,
                ellipses: page.ovals?.length ?? 0,
                graphics: page.allGraphics.length,
                groups: page.groups?.length ?? 0,
                totalItems: page.allPageItems ? page.allPageItems.length : (page.pageItems ? page.pageItems.length : 0)
            };
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Get Page Content Summary")
            : formatErrorResponse(result?.error || 'Failed to get page content summary', "Get Page Content Summary");
    }

    /**
     * Set page background by creating a full-page rectangle
     */
    static async setPageBackground(args) {
        const { pageIndex = 0, backgroundColor = '#ffffff', opacity = 100 } = args;

        if (!Number.isInteger(pageIndex) || pageIndex < 0 || !Number.isFinite(opacity) || opacity < 0 || opacity > 100) {
            return formatErrorResponse('Invalid page index or opacity','Set Page Background');
        }
        const code = `
            const I = require('indesign');
            if (!app.documents.length) throw Error('Open a document first');
            const doc = app.activeDocument;
            if (${pageIndex} >= doc.pages.length) throw Error('Page index out of range');
            const page = doc.pages.item(${pageIndex}), active = doc.activeLayer;
            const createdColors = [];
            let rect, createdLayer;
            try {
                const color = (${resolveSwatch.toString()})(doc,${JSON.stringify(backgroundColor)},createdColors);
                if (!color) throw Error('Unknown background swatch');
                let layer = doc.layers.lastItem();
                if (layer.locked || !layer.visible || !layer.printable) {
                    createdLayer = doc.layers.add();
                    createdLayer.move(I.LocationOptions.AT_END);
                    layer = createdLayer;
                }
                rect = page.rectangles.add(layer);
                rect.geometricBounds = page.bounds;
                rect.strokeWeight = 0;
                rect.fillColor = color;
                rect.transparencySettings.blendingSettings.opacity = ${opacity};
                rect.sendToBack();
                return {success:true, backgroundColor:${JSON.stringify(backgroundColor)}, opacity:${opacity}, frameId:rect.id};
            } catch(error) {
                if (rect?.isValid) rect.remove();
                if (createdLayer?.isValid) createdLayer.remove();
                for (const swatch of createdColors) if (swatch.isValid) swatch.remove();
                throw error;
            } finally { if (doc.activeLayer.id !== active.id) doc.activeLayer = active; }
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        return result?.success
            ? formatResponse(result, "Set Page Background")
            : formatErrorResponse(result?.error || 'Failed to set page background', "Set Page Background");
    }
}
