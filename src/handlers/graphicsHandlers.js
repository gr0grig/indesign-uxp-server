import {stat} from 'node:fs/promises';
import {resolve} from 'node:path';
/**
 * Graphics management handlers
 */
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';
import { sessionManager } from '../core/sessionManager.js';
import {createGraphic} from './shapeAppearance.js';

export class GraphicsHandlers {
    static createRectangle(args) { return createGraphic('rectangle',args); }
    static createEllipse(args) { return createGraphic('ellipse',args); }
    static createPolygon(args) { return createGraphic('polygon',args); }

    /**
     * Place an image on the active page with enhanced options
     */
    static async placeImage(args) {
        const {filePath, x, y, width, height, pageIndex=null, applyObjectStyle='', linkImage=true,
            scale=100, fitMode='PROPORTIONALLY'} = args;
        const fits = {PROPORTIONALLY:'PROPORTIONALLY', FILL_FRAME:'FILL_PROPORTIONALLY',
            FIT_CONTENT:'CONTENT_TO_FRAME', FIT_FRAME:'FRAME_TO_CONTENT'};
        if (!Object.hasOwn(fits,fitMode) || !Number.isFinite(scale) || scale<1 || scale>1000) {
            throw Error('Provide a supported fit mode and a scale between 1 and 1000 percent.');
        }
        if (pageIndex !== null && (!Number.isInteger(pageIndex) || pageIndex < 0)) throw Error('Invalid page index');
        const path = resolve(filePath);
        if (!(await stat(path)).isFile()) throw Error('Expected an image file');
        const position = [x,y,width,height].every(Number.isFinite) ? {x,y,width,height} :
            sessionManager.getCalculatedPositioning({x,y,width,height});
        if (!(position.width>0 && position.height>0)) throw Error('Frame dimensions must be positive.');
        const code = `
            if (!app.documents.length) throw Error('No document open');
            const I = require('indesign');
            const doc = app.activeDocument;
            const page = ${pageIndex===null?'app.activeWindow.activePage':'doc.pages.item('+pageIndex+')'};
            if (!page?.isValid) throw Error('Page index out of range');
            const styleName = ${JSON.stringify(applyObjectStyle)};
            const style = styleName ? doc.objectStyles.itemByName(styleName) : null;
            if (style && !style.isValid) throw Error('Object style not found: '+styleName);
            const prefs = app.scriptPreferences;
            const unit = prefs.measurementUnit, interaction = prefs.userInteractionLevel;
            let rect;
            try {
                prefs.measurementUnit = I.MeasurementUnits.MILLIMETERS;
                prefs.userInteractionLevel = I.UserInteractionLevels.NEVER_INTERACT;
                const top = page.bounds[0]+${position.y}, left = page.bounds[1]+${position.x};
                rect = page.rectangles.add();
                if (style) rect.appliedObjectStyle = style;
                rect.geometricBounds = [top,left,top+${position.height},left+${position.width}];
                await rect.place(${JSON.stringify(path)},false);
                const graphic = rect.allGraphics[0];
                if (!graphic) throw Error('File did not produce a graphic');
                const fit = I.FitOptions[${JSON.stringify(fits[fitMode])}];
                if (${JSON.stringify(fitMode)} === 'FIT_FRAME') {
                    graphic.horizontalScale = 100;
                    graphic.verticalScale = 100;
                } else await rect.fit(fit);
                if (${scale} !== 100) {
                    await graphic.resize(I.CoordinateSpaces.INNER_COORDINATES,I.AnchorPoint.CENTER_ANCHOR,
                        I.ResizeMethods.MULTIPLYING_CURRENT_DIMENSIONS_BY,[${scale/100},${scale/100}]);
                }
                if (${JSON.stringify(fitMode)} === 'FIT_FRAME') {
                    await rect.fit(fit);
                    const bounds = rect.geometricBounds;
                    await rect.move(undefined,[left-bounds[1],top-bounds[0]]);
                } else await rect.fit(I.FitOptions.CENTER_CONTENT);
                const link = graphic.itemLink;
                if (!${JSON.stringify(linkImage)} && link?.isValid && String(link.status)!=='LINK_EMBEDDED') await link.unlink();
                const current = graphic.itemLink;
                const status = current?.isValid ? String(current.status) : 'LINK_EMBEDDED';
                return {documentId:doc.id, frameId:rect.id, graphicId:graphic.id, pageIndex:rect.parentPage?.documentOffset,
                    linkId:current?.isValid ? current.id : null, linkStatus:status, frameBoundsMm:rect.geometricBounds,
                    graphicBoundsMm:graphic.geometricBounds, horizontalScale:graphic.horizontalScale, verticalScale:graphic.verticalScale};
            } catch (error) {
                if (rect?.isValid) rect.remove();
                throw error;
            } finally {
                prefs.userInteractionLevel = interaction;
                prefs.measurementUnit = unit;
            }
        `;
        const result = await ScriptExecutor.executeViaUXP(code);
        sessionManager.setLastCreatedItem({type:'image',filePath:path,position,objectStyle:applyObjectStyle});
        return {...formatResponse('Image placed at '+filePath,'Place Image'),details:result};
    }

    /**
     * Create an object style
     */
    static createObjectStyle(args) { return createGraphic('objectStyle',args); }

    /**
     * List all object styles
     */
    static async listObjectStyles() {
        const styles = await ScriptExecutor.executeViaUXP(`
            if (!app.documents.length) throw Error('No document open');
            const saved = app.scriptPreferences.measurementUnit;
            try {
                app.scriptPreferences.measurementUnit = require('indesign').MeasurementUnits.POINTS;
                return app.activeDocument.allObjectStyles.map(style => {
                    const corners = {};
                    for (const corner of ['topLeft','topRight','bottomLeft','bottomRight']) {
                        const radius = style[corner+'CornerRadius'];
                        corners[corner] = {type:String(style[corner+'CornerOption']),
                            radiusMm:typeof radius === 'number' ? radius * 25.4 / 72 : null};
                    }
                    return {id:style.id,name:style.name,fillColor:style.fillColor?.name ?? null,
                        strokeColor:style.strokeColor?.name ?? null,strokeWeight:style.strokeWeight,
                        opacity:style.transparencySettings.blendingSettings.opacity,corners};
                });
            } finally {app.scriptPreferences.measurementUnit = saved;}
        `);
        const lines = ['=== OBJECT STYLES ==='];
        for (const style of styles) {
            lines.push('Name: '+style.name,'  Fill Color: '+style.fillColor,'  Stroke Color: '+style.strokeColor,
                '  Stroke Weight: '+style.strokeWeight,'  Corner Radii (mm): '+
                Object.values(style.corners).map(c=>c.radiusMm).join(', '),'  Opacity: '+style.opacity,'');
        }
        return {...formatResponse(lines.join('\n'),'List Object Styles'),details:{styles}};
    }

    static async applyObjectStyle({styleName,itemType='rectangle',itemIndex=0,pageIndex=0,itemId}) {
        const collections = {rectangle:'rectangles',ellipse:'ovals',polygon:'polygons',textFrame:'textFrames',group:'groups'};
        if (!Object.hasOwn(collections,itemType) || ![pageIndex,itemIndex].every(v=>Number.isInteger(v) && v>=0)
            || (itemId !== undefined && !Number.isInteger(itemId))) throw Error('Invalid page item selector');
        const details = await ScriptExecutor.executeViaUXP(`
            if (!app.documents.length) throw Error('No document open');
            const doc = app.activeDocument;
            const page = doc.pages.item(${pageIndex});
            if (!page.isValid) throw Error('Page index out of range');
            const name = ${JSON.stringify(styleName)};
            const styles = doc.allObjectStyles.filter(style=>style.name===name);
            if (styles.length !== 1) throw Error('Missing or ambiguous object style: '+name);
            const item = ${itemId===undefined?'page.'+collections[itemType]+'.item('+itemIndex+')':'page.allPageItems.find(x=>x.id==='+itemId+')'};
            if (!item?.isValid) throw Error('Page item not found');
            await item.applyObjectStyle(styles[0],true);
            return {id:item.id,styleId:item.appliedObjectStyle.id,styleName:item.appliedObjectStyle.name};
        `);
        return {...formatResponse("Object style '"+styleName+"' applied successfully",'Apply Object Style'),details};
    }

    static async getImageInfo(args) {
        const {itemIndex=0, pageIndex=0, graphicId} = args;
        if (![itemIndex,pageIndex].every(v => Number.isInteger(v) && v >= 0) ||
            (graphicId !== undefined && !Number.isInteger(graphicId))) throw Error('Invalid image selector');

        const code = `
            if (app.documents.length === 0) {
                return { success: false, error: 'No document open' };
            }
            const doc = app.activeDocument;
            const page = doc.pages.item(${pageIndex});
            if (!page.isValid) throw Error('Page index out of range');

            try {
                const allGraphics = page.allGraphics;
                if (!allGraphics || allGraphics.length === 0) {
                    return { success: false, error: 'No images found on page' };
                }

                const idx = ${graphicId === undefined ? itemIndex : 'allGraphics.findIndex(g => g.id === '+graphicId+')'};
                if (idx < 0 || idx >= allGraphics.length) {
                    return { success: false, error: 'Image index ' + idx + ' not found. Total images: ' + allGraphics.length };
                }

                const graphic = allGraphics[idx];
                let filePath = '';
                let fileName = '';
                let linkStatus = '';
                try {
                    filePath = graphic.itemLink ? graphic.itemLink.filePath : '';
                    fileName = graphic.itemLink ? graphic.itemLink.name : '';
                    linkStatus = graphic.itemLink ? String(graphic.itemLink.status) : '';
                } catch(e) {}

                return {
                    success: true,
                    index: idx,
                    filePath: filePath,
                    fileName: fileName,
                    linkStatus: linkStatus,
                    imageTypeName: graphic.imageTypeName || '',
                    actualPpi: graphic.actualPpi || [],
                    effectivePpi: graphic.effectivePpi || [],
                    geometricBounds: graphic.geometricBounds || [],
                    visibleBounds: graphic.visibleBounds || []
                };
            } catch(e) {
                return { success: false, error: 'Error getting image information: ' + e.message };
            }
        `;

        const result = await ScriptExecutor.executeViaUXP(code);
        if (result?.success) {
            const lines = [
                '=== IMAGE INFORMATION ===',
                `Image ${result.index}:`,
                `  File Path: ${result.filePath}`,
                `  File Name: ${result.fileName}`,
                `  Link Status: ${result.linkStatus}`,
                `  Image Type: ${result.imageTypeName}`,
                `  Actual PPI: ${Array.isArray(result.actualPpi) ? result.actualPpi.join(', ') : result.actualPpi}`,
                `  Effective PPI: ${Array.isArray(result.effectivePpi) ? result.effectivePpi.join(', ') : result.effectivePpi}`,
                `  Geometric Bounds: ${Array.isArray(result.geometricBounds) ? result.geometricBounds.join(', ') : result.geometricBounds}`,
                `  Visible Bounds: ${Array.isArray(result.visibleBounds) ? result.visibleBounds.join(', ') : result.visibleBounds}`
            ];
            return formatResponse(lines.join('\n'), "Get Image Info");
        }
        return formatErrorResponse(result?.error || 'Failed to get image info', "Get Image Info");
    }
}
