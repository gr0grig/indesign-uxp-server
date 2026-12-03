import {createTable, populateTable, readTable} from './tableHandlers.js';
import {searchDocument} from './searchDocument.js';
/**
 * Text frame handlers
 */
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';
import { sessionManager } from '../core/sessionManager.js';
import { colorResolverSnippet } from '../utils/colorUtils.js';
import { mmToPt, withPointsUnitsSnippet, pageBoundsSnippet } from '../utils/geometryUtils.js';

function textPropertiesSnippet({fontName, fontSize, alignment, textColor, paragraphStyle, characterStyle}) {
    return `
        const options = ${JSON.stringify({fontName, fontSize, alignment, paragraphStyle, characterStyle})};
        const properties = {};
        if (options.fontName !== undefined) {
            const font = app.fonts.itemByName(options.fontName.replace(/\\\\t/g, '\\t'));
            if (!font.isValid || String(font.status) !== 'INSTALLED') throw Error('Font not installed: ' + options.fontName);
            properties.appliedFont = font;
        }
        if (options.fontSize !== undefined) {
            if (!(options.fontSize >= 0.1 && options.fontSize <= 1296)) throw Error('Invalid font size');
            properties.pointSize = options.fontSize;
        }
        if (options.alignment !== undefined) {
            const {Justification} = require('indesign');
            const value = {LEFT:Justification.LEFT_ALIGN, RIGHT:Justification.RIGHT_ALIGN,
                CENTER:Justification.CENTER_ALIGN, JUSTIFY:Justification.FULLY_JUSTIFIED}[options.alignment];
            if (value === undefined) throw Error('Unknown alignment');
            properties.justification = value;
        }
        for (const [option, property, styles] of [
            ['paragraphStyle','appliedParagraphStyle',doc.allParagraphStyles],
            ['characterStyle','appliedCharacterStyle',doc.allCharacterStyles]
        ]) {
            if (!options[option]) continue;
            const matches = styles.filter(style => style.name === options[option]);
            if (matches.length !== 1) throw Error('Missing or ambiguous style: ' + options[option]);
            properties[property] = matches[0];
        }
        ${colorResolverSnippet('color', textColor)}
        if (${textColor !== undefined} && !color) throw Error('Text color was not found');
        if (color) properties.fillColor = color;
    `;
}

export class TextHandlers {
    /**
     * Create a text frame on the active page
     */
    static async createTextFrame(args) {
        const {
            content,
            x,
            y,
            width,
            height,
            pageIndex = null,
            fontSize = 12,
            fontName = 'Arial\\tRegular',
            textColor = 'Black',
            alignment = 'LEFT',
            paragraphStyle = null,
            characterStyle = null
        } = args;

        // H5: skip stale sessionManager validation when caller provides explicit coordinates
        const hasAllCoords = x !== undefined && y !== undefined && width !== undefined && height !== undefined;
        const positioning = hasAllCoords
            ? { x, y, width, height }
            : (() => {
                const pos = sessionManager.getCalculatedPositioning({ x, y, width, height });
                const validation = sessionManager.validatePositioning(pos.x, pos.y, pos.width, pos.height);
                if (!validation.valid) {
                    if (validation.suggested) Object.assign(pos, validation.suggested);
                    else Object.assign(pos, sessionManager.getCalculatedPositioning({}));
                }
                return pos;
            })();

        const _xPt = mmToPt(positioning.x);
        const _yPt = mmToPt(positioning.y);
        const _x2Pt = mmToPt(positioning.x + positioning.width);
        const _y2Pt = mmToPt(positioning.y + positioning.height);

        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const doc = app.activeDocument;
            const _pi = ${JSON.stringify(pageIndex)};
            let page;
            if (_pi !== null) {
                if (_pi < 0 || _pi >= doc.pages.length) return { success: false, error: 'Page index out of range' };
                page = doc.pages.item(_pi);
            } else {
                try { page = app.activeWindow.activePage; if (!page || !page.isValid) page = doc.pages.item(0); }
                catch(e) { page = doc.pages.item(0); }
            }
            ${textPropertiesSnippet(paragraphStyle || characterStyle ? args :
                {fontSize, fontName, textColor, alignment})}
            const frame = page.textFrames.add();
            try {
                ${withPointsUnitsSnippet(`frame.geometricBounds = ${pageBoundsSnippet(_yPt, _xPt, _y2Pt, _x2Pt)};`)}
                frame.contents = ${JSON.stringify(content.replace(/\r\n|\n/g, '\r'))};
                const story = frame.parentStory;
                const text = story.characters.length ? story.texts.item(0) : story.insertionPoints.item(0);
                text.properties = properties;
                return {success:true, message:'Text frame created.'};
            } catch (error) {
                frame.remove();
                throw error;
            }
        `;

        const result = await ScriptExecutor.executeViaUXP(code);

        if (result?.success) {
            sessionManager.setLastCreatedItem({
                type: 'textFrame',
                content: content,
                position: positioning,
                fontSize: fontSize,
                fontName: fontName,
                paragraphStyle: paragraphStyle,
                characterStyle: characterStyle
            });
        }

        return result?.success ?
            formatResponse(result.message || 'Text frame created', "Create Text Frame") :
            formatErrorResponse(result?.error || 'Failed to create text frame', "Create Text Frame");
    }

    /**
     * Edit an existing text frame
     */
    static async editTextFrame(args) {
        const {pageIndex = 0, frameIndex, content} = args;
        if (![pageIndex, frameIndex].every(value => Number.isInteger(value) && value >= 0)) {
            return formatErrorResponse('Use nonnegative integer page and frame indices.', 'Edit Text Frame');
        }
        const code = `
            if (!app.documents.length) throw Error('No document open');
            const doc = app.activeDocument;
            const page = doc.pages.item(${pageIndex});
            if (!page.isValid) throw Error('Page index out of range');
            const frame = page.textFrames.item(${frameIndex});
            if (!frame.isValid) throw Error('Text frame index out of range');
            ${textPropertiesSnippet(args)}
            const story = frame.parentStory;
            const target = story.textContainers.length === 1 ? story : frame;
            ${content === undefined ? '' : 'target.contents = ' + JSON.stringify(content.replace(/\r\n|\n/g, '\r')) + ';'}
            if (Object.keys(properties).length) {
                const text = target.characters.length ? target.texts.item(0) : target.insertionPoints.item(0);
                text.properties = properties;
            }
            return true;
        `;
        await ScriptExecutor.executeViaUXP(code);
        return formatResponse('Text frame updated successfully', 'Edit Text Frame');
    }

    static async linkTextFrames({documentId, sourceFrameId, targetFrameId}) {
        if (![documentId, sourceFrameId, targetFrameId].every(Number.isInteger) || sourceFrameId === targetFrameId) {
            return formatErrorResponse('Provide a document ID and two different frame IDs.', 'Link Text Frames');
        }
        const code = `
            const doc = app.documents.itemByID(${documentId});
            if (!doc.isValid) throw Error('Document is no longer open');
            let source, target;
            for (const story of doc.stories.everyItem().getElements()) {
                for (const frame of story.textContainers) {
                    if (frame.id === ${sourceFrameId}) source = frame;
                    if (frame.id === ${targetFrameId}) target = frame;
                }
                if (source && target) break;
            }
            if (!source || !target) throw Error('Frame not found in the selected document');
            if (source.nextTextFrame?.id !== target.id) {
                if (source.parentStory.id === target.parentStory.id) throw Error('This link would create a cycle');
                if (source.nextTextFrame?.isValid || target.previousTextFrame?.isValid) throw Error('This link would replace an existing connection');
                source.nextTextFrame = target;
            }
            const story = source.parentStory;
            return {storyId:story.id, frameIds:Array.from(story.textContainers, f => f.id), overset:story.overflows};
        `;
        return formatResponse(await ScriptExecutor.executeViaUXP(code), 'Link Text Frames');
    }

    static createTable = createTable;
    static populateTable = populateTable;
    static readTable = readTable;

    /**
     * Find and replace text in the document
     */
    static async findReplaceText(args) {
        const {findText, replaceText, caseSensitive, wholeWord} = args;
        const result = await searchDocument({searchText:findText, replaceText, caseSensitive, wholeWord});
        return formatResponse(`Find and replace completed. Items changed: ${result.count}`, 'Find Replace Text');
    }
}
