import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse } from '../utils/stringUtils.js';

// Runs in the InDesign UXP context. Keep DOM objects inside that context.
async function layoutCommand(name, args) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    const api = require('indesign');
    const layers = doc.layers;
    function elements(collection) {
        return Array.from({length:collection.length}, (_, index) => collection.item(index));
    }
    function layerInfo(layer) {
        return {id:layer.id, name:layer.name, visible:layer.visible, locked:layer.locked, active:doc.activeLayer.id === layer.id};
    }
    function spreadInfo(spread) {
        return {id:spread.id, index:spread.index, label:spread.label, pages:elements(spread.pages).map(p=>p.name), allowPageShuffle:spread.allowPageShuffle};
    }
    if (name === 'detach_master_items' || name === 'remove_master_override') {
        if (!Number.isInteger(args.pageIndex) || args.pageIndex < 0 || args.pageIndex >= doc.pages.length) throw Error('Invalid page index');
        const page = doc.pages.item(args.pageIndex);
        const overrides = elements(page.pageItems).filter(item => item.overridden);
        const candidates = name === 'remove_master_override' ? overrides :
            [...overrides, ...Array.from(page.masterPageItems)];
        let chosen = candidates;
        if (args.itemIndex !== undefined || name === 'remove_master_override') {
            if (!Number.isInteger(args.itemIndex) || args.itemIndex < 0 || args.itemIndex >= candidates.length) throw Error('Invalid master item index');
            chosen = [candidates[args.itemIndex]];
        }
        const ids = [];
        for (const item of chosen) {
            if (name === 'remove_master_override') {
                ids.push(item.id);
                item.removeOverride();
            } else {
                const local = item.overridden ? item : item.override(page);
                ids.push(local.id);
                local.detach();
            }
        }
        return {pageId:page.id, affected:ids};
    }
    if (name === 'list_layers') return elements(layers).map(layerInfo);
    if (name === 'create_layer') {
        if (!args.name?.trim() || layers.itemByName(args.name).isValid) throw Error('A unique layer name is required');
        const color = (args.color ?? 'BLUE').trim();
        const rgb = color.split(',').map(s=>Number(s.trim()));
        const value = rgb.length===3 && rgb.every(v=>Number.isInteger(v)&&v>=0&&v<=255) ? rgb : api.UIColors[color.toUpperCase()];
        if (value == null) throw Error('Invalid layer color: '+color);
        return layerInfo(layers.add({name:args.name, visible:args.visible??true, locked:args.locked??false,layerColor:value}));
    }
    if (name === 'set_active_layer') {
        const layer=layers.itemByName(args.layerName);
        if (!layer.isValid) throw Error('Unknown layer: '+args.layerName);
        doc.activeLayer=layer;
        return layerInfo(doc.activeLayer);
    }
    if (name === 'list_spreads') return elements(doc.spreads).map(spreadInfo);
    function spreadAt(index) {
        if (!Number.isInteger(index)||index<0||index>=doc.spreads.length) throw Error('Invalid spread index: '+index);
        return doc.spreads.item(index);
    }
    function targetLayer() {
        const layer=args.layerName ? layers.itemByName(args.layerName) : doc.activeLayer;
        if(!layer.isValid) throw Error('Unknown layer: '+args.layerName);
        return layer;
    }
    if (['place_file_on_page','place_xml_on_page','place_file_on_spread','place_xml_on_spread'].includes(name)) {
        const onPage = name.endsWith('_on_page');
        if (onPage && (!Number.isInteger(args.pageIndex) || args.pageIndex<0 || args.pageIndex>=doc.pages.length)) throw Error('Invalid page index');
        const target = onPage ? doc.pages.item(args.pageIndex) : spreadAt(args.spreadIndex);
        const info = onPage ? {success:true,pageId:target.id} : {spreadId:target.id};
        const xy = [args.x??10,args.y??10];
        if (!xy.every(Number.isFinite)) throw Error('Invalid placement coordinates');
        const point = xy.map(n=>n+' mm');
        if (name.startsWith('place_file')) {
            const layer = targetLayer();
            if (layer.locked) throw Error('Target layer is locked');
            const prefs = app.scriptPreferences;
            const previous = prefs.userInteractionLevel;
            try {
                if (!args.showingOptions) prefs.userInteractionLevel = api.UserInteractionLevels.NEVER_INTERACT;
                const placed = await target.place(args.filePath,point,layer,args.showingOptions??false,args.autoflowing??false);
                const items = Array.isArray(placed) ? placed : [placed];
                return {...info, itemCount:items.length, ids:items.map(item=>item.id)};
            } finally {prefs.userInteractionLevel = previous;}
        }
        const stack = elements(doc.xmlElements).reverse();
        while (stack.length) {
            const element = stack.pop();
            if (element.markupTag.name === args.xmlElementName) {
                const prefs = app.scriptPreferences, unit = prefs.measurementUnit;
                try {
                    prefs.measurementUnit = api.MeasurementUnits.MILLIMETERS;
                    const origin = onPage ? target.bounds : [0,0];
                    const x = origin[1]+xy[0], y = origin[0]+xy[1];
                    const oldIds = new Set(Array.from(target.allPageItems,item=>item.id));
                    // InDesign 20.4 interprets XML hit-test points as [y,x] in ruler space.
                    const item = await target.placeXML(element,[y,x],args.autoflowing??false);
                    if (!oldIds.has(item.id) && item.constructor.name === 'TextFrame') {
                        const b = item.geometricBounds;
                        item.geometricBounds = [y,x,b[2]>y?b[2]:y+b[2]-b[0],b[3]>x?b[3]:x+b[3]-b[1]];
                    }
                    return {...info,itemId:item.id};
                } finally {prefs.measurementUnit = unit;}
            }
            stack.push(...elements(element.xmlElements).reverse());
        }
        throw Error('XML element not found: '+args.xmlElementName);
    }
    const spread=spreadAt(args.spreadIndex);
    if (name === 'set_spread_properties') {
        const props = {};
        if (args.name !== undefined) props.label = args.name;
        for (const key of ['allowPageShuffle','showMasterItems','spreadHidden']) {
            if (args[key] !== undefined) props[key] = args[key];
        }
        for (const [key, enumName] of Object.entries({pageTransitionType:'PageTransitionTypeOptions',pageTransitionDirection:'PageTransitionDirectionOptions',pageTransitionDuration:'PageTransitionDurationOptions'})) {
            if (args[key] !== undefined) {
                const value=api[enumName]?.[args[key]];
                if(value==null) throw Error('Unsupported '+key+': '+args[key]);
                props[key]=value;
            }
        }
        spread.properties=props;
        return spreadInfo(spread);
    }
    if(name==='create_spread_guides') {
        const color=args.guideColor??'BLUE';
        const rgb=color.split(',').map(Number);
        const value=rgb.length===3 && rgb.every(v=>Number.isInteger(v)&&v>=0&&v<=255) ? rgb : api.UIColors[color.toUpperCase()];
        if(value==null) throw Error('Invalid guide color: '+color);
        spread.createGuides(args.numberOfRows??0,args.numberOfColumns??0,(args.rowGutter??5)+' mm',(args.columnGutter??5)+' mm',value,args.fitMargins??true,args.removeExisting??false,targetLayer());
        return {spreadId:spread.id,guides:spread.guides.length};
    }
    if(name==='select_spread') {
        const mode=api.SelectionOptions[args.selectionMode??'REPLACE_WITH'];
        if(mode==null) throw Error('Invalid selection mode');
        spread.select(mode);
        return spreadInfo(spread);
    }
    if (name === 'get_spread_info') return spreadInfo(spread);
    if (name === 'get_spread_content_summary') return {...spreadInfo(spread),items:spread.pageItems.length,textFrames:spread.textFrames.length,graphics:spread.allGraphics.length};
    if (name === 'delete_spread') {
        if(doc.spreads.length===1) throw Error('Cannot remove the last spread');
        const id=spread.id; spread.remove(); return {removedId:id,remaining:doc.spreads.length};
    }
    const position=args.position??'AT_END';
    const reference=position==='BEFORE'||position==='AFTER' ? spreadAt(args.referenceSpreadIndex) : null;
    const location=api.LocationOptions[position];
    if(location==null) throw Error('Invalid position: '+position);
    if(name==='duplicate_spread') return spreadInfo(reference?spread.duplicate(location,reference):spread.duplicate(location));
    if(name==='move_spread'){
        if(reference && spread.id===reference.id) throw Error('Choose a different reference spread');
        if(reference) spread.move(location,reference); else spread.move(location);
        return spreadInfo(spread);
    }
    throw Error('Unknown operation: '+name);
}
export async function runLayoutCommand(name,args) {
    const code = 'return ('+layoutCommand.toString()+')('+JSON.stringify(name)+','+JSON.stringify(args??{})+');';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),name);
}
