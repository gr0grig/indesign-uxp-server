import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

// Serialized for execution in the UXP runtime.
function geometry(action, args) {
    const I = require('indesign');
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    if (!Number.isInteger(args.pageIndex) || args.pageIndex < 0 || args.pageIndex >= doc.pages.length) throw Error('Invalid page index');
    const page = doc.pages.item(args.pageIndex);
    const preferences = app.scriptPreferences;
    const oldUnit = preferences.measurementUnit;
    const oldInteraction = preferences.userInteractionLevel;
    const mmToPt = 72/25.4;

    function adjust() {
        const layout = {};
        for (const key of ['width','height','leftMargin','topMargin','rightMargin','bottomMargin']) {
            if (args[key] !== undefined) layout[key] = args[key];
        }
        const bleedKeys = {
            bleedInside:'documentBleedInsideOrLeftOffset', bleedOutside:'documentBleedOutsideOrRightOffset',
            bleedTop:'documentBleedTopOffset', bleedBottom:'documentBleedBottomOffset'
        };
        const prefs = doc.documentPreferences;
        const changes = Object.entries(bleedKeys).filter(([key])=>args[key] !== undefined);
        const uniform = prefs.documentBleedUniformSize;
        const previous = {};
        if (changes.length) {
            for (const key of Object.values(bleedKeys)) previous[key] = prefs[key];
        }
        try {
            if (changes.length) {
                prefs.documentBleedUniformSize = false;
                for (const [key,property] of changes) prefs[property] = args[key];
                const values = Object.values(bleedKeys).map(key=>prefs[key]);
                prefs.documentBleedUniformSize = uniform && values.every(value=>Math.abs(value-values[0])<0.00001);
            }
            if (Object.keys(layout).length) {
                // InDesign fills omitted fields with document defaults, even on a custom page.
                const bounds = page.bounds;
                const margins = page.marginPreferences;
                page.adjustLayout({
                    width:(bounds[3]-bounds[1])+' mm', height:(bounds[2]-bounds[0])+' mm',
                    leftMargin:margins.left+' mm', rightMargin:margins.right+' mm',
                    topMargin:margins.top+' mm', bottomMargin:margins.bottom+' mm', ...layout
                });
            }
        } catch (error) {
            if (changes.length) {
                prefs.documentBleedUniformSize = false;
                prefs.properties = previous;
                prefs.documentBleedUniformSize = uniform;
            }
            throw error;
        }
    }

    function transform() {
        const pageRelative = (args.coordinateSpace ?? 'PAGE_COORDINATES') === 'PAGE_COORDINATES';
        const space = pageRelative ? I.CoordinateSpaces.INNER_COORDINATES : I.CoordinateSpaces[args.coordinateSpace];
        if (space == null) throw Error('Invalid coordinate space');
        if (action === 'reframe') {
            const {x1,y1,x2,y2} = args;
            if (![x1,y1,x2,y2].every(Number.isFinite) || x2<=x1 || y2<=y1) throw Error('Invalid page bounds');
            const [x,y] = pageRelative ? page.resolve(I.AnchorPoint.TOP_LEFT_ANCHOR,space)[0] : [0,0];
            page.reframe(space,[[x+x1*mmToPt,y+y1*mmToPt],[x+x2*mmToPt,y+y2*mmToPt]]);
            return;
        }
        const method = args.resizeMethod ?? 'REPLACING_CURRENT_DIMENSIONS_WITH';
        const anchor = I.AnchorPoint[args.anchorPoint ?? 'CENTER_ANCHOR'];
        const mode = I.ResizeMethods[method];
        if (mode == null || anchor == null) throw Error('Invalid resize method or anchor');
        const dimensions = [args.width,args.height];
        if (!dimensions.every(Number.isFinite)) throw Error('Provide both width and height');
        if (method !== 'ADDING_CURRENT_DIMENSIONS_TO' && dimensions.some(n=>n<=0)) throw Error('Dimensions or ratios must be positive');
        const absolute = method === 'REPLACING_CURRENT_DIMENSIONS_WITH' || method === 'ADDING_CURRENT_DIMENSIONS_TO';
        page.resize(space,anchor,mode,absolute ? dimensions.map(n=>n*mmToPt) : dimensions);
    }

    function guides() {
        const rows=args.numberOfRows??0, columns=args.numberOfColumns??0;
        const rowGutter=args.rowGutter??5, columnGutter=args.columnGutter??5;
        if (![rows,columns].every(n=>Number.isInteger(n)&&n>=0) ||
            ![rowGutter,columnGutter].every(n=>Number.isFinite(n)&&n>=0)) throw Error('Invalid guide counts or gutters');
        const layer=args.layerName === undefined ? doc.activeLayer : doc.layers.itemByName(args.layerName);
        if (!layer.isValid || layer.locked) throw Error('Guide layer missing or locked');
        const color = (args.guideColor??'BLUE').trim();
        const rgb = color.split(',').map(s=>s.trim());
        const value = rgb.length===3 && rgb.every(v=>v!=='' && Number.isInteger(Number(v)) && +v>=0 && +v<=255) ? rgb.map(Number) : I.UIColors[color.toUpperCase()];
        if (value==null) throw Error('Unknown guide color');
        const list = collection=>Array.from({length:collection.length},(_,i)=>collection.itemByID(collection.item(i).id));
        const old = args.removeExisting ? list(page.guides) : [];
        if (old.some(g=>g.locked || g.itemLayer.locked)) throw Error('Cannot replace locked guides');
        const spread = page.parent;
        const existing = new Set(list(spread.guides).map(g=>g.id));
        try {
            // Adobe generates the grid for every page, including its rotated and mirrored margins.
            spread.createGuides(rows,columns,rowGutter+' mm',columnGutter+' mm',value,args.fitMargins??true,false,layer);
            const keep = new Set(list(page.guides).map(g=>g.id));
            for (const g of list(spread.guides)) {
                if (!existing.has(g.id) && !keep.has(g.id)) g.remove();
            }
        } catch (error) {
            for (const g of list(spread.guides)) if (!existing.has(g.id)) g.remove();
            throw error;
        }
        for (const g of old) g.remove();
    }

    try {
        preferences.measurementUnit = I.MeasurementUnits.MILLIMETERS;
        preferences.userInteractionLevel = I.UserInteractionLevels.NEVER_INTERACT;
        if (action === 'guides') guides();
        else if (action === 'adjust') adjust();
        else transform();
        const bounds = page.bounds;
        return {success:true,pageId:page.id,widthMm:bounds[3]-bounds[1],heightMm:bounds[2]-bounds[0],guides:page.guides.length};
    } finally {
        preferences.measurementUnit = oldUnit;
        preferences.userInteractionLevel = oldInteraction;
    }
}

export async function pageGeometry(action, args, title) {
    const result = await ScriptExecutor.executeViaUXP(`return (${geometry.toString()})(${JSON.stringify(action)},${JSON.stringify(args)});`);
    return formatResponse(result,title);
}
