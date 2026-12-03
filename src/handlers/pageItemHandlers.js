import {randomUUID} from 'node:crypto';
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';
import { resolveSwatch } from '../utils/colorUtils.js';
import { MM_TO_PT } from '../utils/geometryUtils.js';

async function editPageItem(operation, options, ptPerMm, undoName) {
    const {pageIndex,itemIndex,x,y,width,height,anchorPoint='CENTER_ANCHOR',existingSelection='REPLACE_WITH'}=options;
    const I=require('indesign');
    if (!app.documents.length) throw Error('No document open');
    const doc=app.activeDocument;
    if (!Number.isInteger(pageIndex) || pageIndex<0 || pageIndex>=doc.pages.length) throw Error('Page index out of range');
    const page=doc.pages.item(pageIndex), items=page.allPageItems;
    function describe(item) {
        return {id:item.id,type:item.constructor.name,name:item.name || 'Unnamed',visible:item.visible,locked:item.locked,
            geometricBounds:item.geometricBounds};
    }
    if (operation==='list') return {items:items.map((item,index)=>({index,...describe(item)})),pageIndex,count:items.length};
    if (!Number.isInteger(itemIndex) || itemIndex<0 || itemIndex>=items.length) throw Error('Page item index out of range');
    const item=items[itemIndex];
    if (operation==='info') {
        const info=describe(item);
        let fillColorName='None',strokeColorName='None',strokeWeight=0;
        try { fillColorName=item.fillColor.name; } catch {}
        try { strokeColorName=item.strokeColor.name; } catch {}
        const prefs=app.scriptPreferences,unit=prefs.measurementUnit;
        try {prefs.measurementUnit=I.MeasurementUnits.POINTS;strokeWeight=Number(item.strokeWeight)||0;}
        finally {prefs.measurementUnit=unit;}
        return {...info,fillColorName,strokeColorName,strokeWeight};
    }
    if (operation==='select') {
        const mode=I.SelectionOptions[existingSelection];
        if (!mode) throw Error('Invalid selection mode');
        item.select(mode);
        return {id:item.id};
    }
    if (operation==='delete') {
        const deletedId=item.id;
        item.remove();
        return {deletedId};
    }
    if (operation==='properties') {
        const {fillColor,strokeColor,strokeWeight,locked,visible}=options;
        const changes={}, created=[];
        if (strokeWeight!=null) {
            if (!Number.isFinite(strokeWeight)||strokeWeight<0) throw Error('Stroke weight must be nonnegative');
            changes.strokeWeight=strokeWeight+' pt';
        }
        try {
            for (const [key,value] of Object.entries({fillColor,strokeColor})) {
                if (value==null) continue;
                const color=resolveSwatch(doc,value,created);
                if (!color) throw Error('Unknown swatch: '+value);
                changes[key]=color.name;
            }
            if (visible!=null) changes.visible=visible;
            if (locked!=null) changes.locked=locked;
            const script='var target=resolve(arguments[0]);'+(locked===false?'target.locked=false;':'')+
                'target.properties='+JSON.stringify(changes)+';';
            try {
                await app.doScript(script,I.ScriptLanguage.JAVASCRIPT,[item.toSpecifier()],I.UndoModes.ENTIRE_SCRIPT,undoName);
            } catch(error) {
                if (doc.undoHistory[0]===undoName) await doc.undo();
                throw error;
            }
        } catch(error) {
            for (const color of created.reverse()) if (color.isValid) color.remove();
            throw error;
        }
        return {id:item.id};
    }
    const prefs=app.scriptPreferences,unit=prefs.measurementUnit;
    let result=item;
    try {
        prefs.measurementUnit=I.MeasurementUnits.POINTS;
        if (operation==='resize') {
            if (!(width>0 && height>0) || !I.AnchorPoint[anchorPoint]) throw Error('Invalid size or anchor');
            const space=I.CoordinateSpaces.PASTEBOARD_COORDINATES, path=I.BoundingBoxLimits.GEOMETRIC_PATH_BOUNDS;
            const pivot=item.resolve([I.AnchorPoint[anchorPoint],path,space],space)[0];
            item.resize([space,path],[pivot,space],
                I.ResizeMethods.REPLACING_CURRENT_DIMENSIONS_WITH,[width*ptPerMm,height*ptPerMm]);
        } else {
            if (!Number.isFinite(x)||!Number.isFinite(y)) throw Error('Expected finite page coordinates');
            const bounds=page.bounds;
            const current=item.geometricBounds;
            const delta=[bounds[1]+x*ptPerMm-current[1],bounds[0]+y*ptPerMm-current[0]];
            if (operation==='move') item.move(undefined,delta);
            else result=item.duplicate(undefined,delta);
        }
    } finally {prefs.measurementUnit=unit;}
    return {id:result.id,geometricBounds:result.geometricBounds};
}

async function run(operation,title,args) {
    const params=[operation,args,MM_TO_PT,'MCP item '+randomUUID()].map(x=>JSON.stringify(x)).join(',');
    try {
        const code=resolveSwatch.toString()+'\nreturn await ('+editPageItem.toString()+')('+params+')';
        const result=await ScriptExecutor.executeViaUXP(code);
        return formatResponse({success:true,...result},title);
    } catch (error) {return formatErrorResponse(error.message,title);}
}
export class PageItemHandlers {
    static listPageItems(args) {return run('list','List Page Items',args);}
    static getPageItemInfo(args) {return run('info','Get Page Item Info',args);}
    static selectPageItem(args) {return run('select','Select Page Item',args);}
    static deletePageItem(args) {return run('delete','Delete Page Item',args);}
    static setPageItemProperties(args) {return run('properties','Set Page Item Properties',args);}
    static movePageItem(args) {return run('move','Move Page Item',args);}
    static resizePageItem(args) {return run('resize','Resize Page Item',args);}
    static duplicatePageItem(args) {return run('duplicate','Duplicate Page Item',args);}
}
