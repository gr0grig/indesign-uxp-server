import {ScriptExecutor} from '../core/scriptExecutor.js';
import {sessionManager} from '../core/sessionManager.js';
import {resolveSwatch} from '../utils/colorUtils.js';
import {formatResponse} from '../utils/stringUtils.js';

function configureAppearance(item, doc, options, swatches) {
    for (const key of ['fillColor','strokeColor']) {
        if (options[key] === undefined) continue;
        const swatch = resolveSwatch(doc, options[key], swatches);
        if (!swatch) throw Error('Swatch not found: ' + options[key]);
        item[key] = swatch;
    }
    if (options.strokeWeight !== undefined) item.strokeWeight = options.strokeWeight + ' pt';
    if (options.cornerRadius !== undefined) {
        const {CornerOptions} = require('indesign');
        for (const corner of ['topLeft','topRight','bottomLeft','bottomRight']) {
            item[corner+'CornerOption'] = options.cornerRadius ? CornerOptions.ROUNDED_CORNER : CornerOptions.NONE;
            item[corner+'CornerRadius'] = options.cornerRadius + ' mm';
        }
    }
    if (options.transparency !== undefined) item.transparencySettings.blendingSettings.opacity = options.transparency;
}

function buildShape(doc, page, options) {
    const {x,y,width,height} = options.position;
    const [top,left] = page.bounds;
    const properties = {geometricBounds:[top+y,left+x,top+y+height,left+x+width]};
    if (options.type === 'rectangle') return page.rectangles.add(properties);
    if (options.type === 'ellipse') return page.ovals.add(properties);
    const prefs = app.polygonPreferences;
    const previousSides = prefs.numberOfSides, previousInset = prefs.insetPercentage;
    try {
        prefs.numberOfSides = options.sides;
        prefs.insetPercentage = 0;
        return page.polygons.add(properties);
    } finally {
        prefs.insetPercentage = previousInset;
        prefs.numberOfSides = previousSides;
    }
}

function createNative(options) {
    if (!app.documents.length) throw Error('No document open');
    const doc = app.activeDocument;
    const previousUnit = app.scriptPreferences.measurementUnit;
    const swatches = [];
    let item;
    try {
        app.scriptPreferences.measurementUnit = require('indesign').MeasurementUnits.MILLIMETERS;
        if (options.type === 'objectStyle') {
            item = doc.objectStyles.add({name:options.name});
        } else {
            const page = options.pageIndex == null ? app.activeWindow.activePage : doc.pages.item(options.pageIndex);
            if (!page?.isValid) throw Error('Page index out of range');
            item = buildShape(doc, page, options);
        }
        configureAppearance(item,doc,options,swatches);
        return {id:item.id,documentId:doc.id};
    } catch (error) {
        if (item?.isValid) item.remove();
        for (const swatch of swatches) if (swatch.isValid) swatch.remove();
        throw error;
    } finally {app.scriptPreferences.measurementUnit = previousUnit;}
}

export async function createGraphic(type,args) {
    const options = {...args,type};
    const style = type === 'objectStyle';
    options.strokeWeight = (style ? args.strokeWeight : args.strokeWidth) ?? (args.strokeColor ? 1 : undefined);
    for (const value of [options.strokeWeight,options.cornerRadius,options.transparency]) {
        if (value !== undefined && (!Number.isFinite(value) || value < 0)) throw Error('Invalid stroke, corner radius or opacity');
    }
    if (options.transparency > 100) throw Error('Opacity must be at most 100 percent');
    if (!style) {
        const {x,y,width,height,pageIndex} = args;
        if (pageIndex != null && (!Number.isInteger(pageIndex) || pageIndex < 0)) throw Error('Invalid page index');
        options.position = [x,y,width,height].every(Number.isFinite) ? {x,y,width,height} :
            sessionManager.getCalculatedPositioning({x,y,width,height});
        if (!(options.position.width>0 && options.position.height>0)) throw Error('Invalid shape dimensions');
        if (type === 'polygon') {
            options.sides = args.sides ?? 6;
            if (!Number.isInteger(options.sides) || options.sides<3 || options.sides>100) throw Error('Polygons require 3 to 100 sides');
        }
    }
    const script = [resolveSwatch,configureAppearance,buildShape].map(fn=>fn.toString()).join('\n') +
        '\nreturn (' + createNative.toString() + ')(' + JSON.stringify(options) + ')';
    const details = await ScriptExecutor.executeViaUXP(script);
    const label = style ? 'Object Style' : type[0].toUpperCase()+type.slice(1);
    if (!style) sessionManager.setLastCreatedItem({...options,id:details.id});
    const message = style ? "Object style '"+args.name+"' created successfully" : label+' created successfully';
    return {...formatResponse(message,'Create '+label),details};
}
