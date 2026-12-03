import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {resolveSwatch} from '../utils/colorUtils.js';

// Runs inside InDesign. Return only plain data from the UXP object model.
async function masterCommand(action, a, swatch) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc=app.activeDocument, masters=doc.masterSpreads, I=require('indesign');
    const items=collection=>Array.from({length:collection.length},(_,i)=>collection.item(i));
    function master(value) {
        if (Number.isInteger(value) && value>=0 && value<masters.length) return masters.itemByID(masters.item(value).id);
        if (typeof value==='string' && value.trim()) {
            const full=masters.itemByName(value);
            if (full.isValid) return masters.itemByID(full.id);
            const matches=items(masters).filter(m=>m.baseName===value);
            if (matches.length===1) return masters.itemByID(matches[0].id);
            if (matches.length>1) throw Error('Ambiguous parent name; use the full prefixed name: '+value);
        }
        throw Error('Parent spread not found: '+value);
    }
    function uiColor(input) {
        const name=input.trim();
        const rgb=name.replace(/^\[|\]$/g,'').split(',').map(s=>s.trim());
        if (rgb.length===3 && rgb.every(v=>v!=='' && Number.isFinite(+v) && +v>=0 && +v<=255)) return rgb.map(Number);
        const value=I.UIColors[name.toUpperCase()];
        if (value==null) throw Error('Unknown UI color: '+name);
        return value;
    }
    function info(m) {
        return {name:m.name,namePrefix:m.namePrefix,baseName:m.baseName,showMasterItems:m.showMasterItems,
            pageColor:String(m.pageColor),pages:m.pages.length,index:m.index,id:m.id};
    }
    if (action==='list') return {success:true,masterSpreads:items(masters).map(info),count:masters.length};
    if (action==='create') {
        const props={baseName:a.baseName??a.name,showMasterItems:a.showMasterItems??true};
        if (!props.baseName?.trim()) throw Error('Provide a parent name');
        if (a.namePrefix!==undefined) props.namePrefix=a.namePrefix;
        if (a.pageColor!==undefined) props.pageColor=uiColor(a.pageColor);
        const m=masters.add();
        try {m.properties=props;return {success:true,...info(m)};}
        catch (error) {m.remove();throw error;}
    }
    const selector=a.masterName??a.name??a.masterIndex;
    const none=action==='apply' && (selector==='[None]' || selector==='[Без шаблона]');
    const m=none?null:master(selector);
    if (action==='info') return {success:true,...info(m),counts:{pages:m.pages.length,textFrames:m.textFrames.length,
        rectangles:m.rectangles.length,ovals:m.ovals.length,polygons:m.polygons.length,groups:m.groups.length,
        guides:m.guides.length,allPageItems:m.allPageItems.length}};
    if (action==='delete') {
        const deletedName=m.name;
        m.remove();
        return {success:true,deletedName};
    }
    if (action==='duplicate') {
        const pos=a.position??'AT_END';
        if (!['AT_END','AT_BEGINNING','BEFORE','AFTER'].includes(pos)) throw Error('Invalid parent position');
        const relative=pos==='BEFORE'||pos==='AFTER';
        const ref=relative?master(a.referenceMaster??selector):undefined;
        if (a.newName!==undefined && !a.newName.trim()) throw Error('Provide a new parent name');
        const copy=m.duplicate(I.LocationOptions[pos],ref);
        try {
            if (a.newName!==undefined) copy.baseName=a.newName;
            return {success:true,...info(copy)};
        } catch (error) {copy.remove();throw error;}
    }
    if (action==='apply') {
        const range=(a.pageRange??'all').trim(), pages=doc.pages, selected=new Set();
        if (range.toLowerCase()==='all') {
            for(let i=0;i<pages.length;i++) selected.add(i);
        } else for(const token of range.split(',')) {
            const match=/^\s*(\d+)\s*(?:[-–]\s*(\d+)\s*)?$/.exec(token);
            if (!match) throw Error('Invalid page range: '+token);
            const start=Number(match[1]),end=Number(match[2]??match[1]);
            if (start<1 || end<start || end>pages.length) throw Error('Page range outside document: '+token);
            for(let n=start;n<=end;n++) selected.add(n-1);
        }
        const previous=[];
        try {
            for(const i of selected) {
                const page=pages.item(i),prior=page.appliedMaster;
                page.appliedMaster=m??I.NothingEnum.NOTHING;
                previous.push([page,prior]);
            }
        } catch (error) {
            for(const [page,prior] of previous.reverse()) page.appliedMaster=prior??I.NothingEnum.NOTHING;
            throw error;
        }
        return {success:true,masterName:m?.name??'[None]',appliedCount:selected.size};
    }
    if (action==='guides') {
        const rows=a.numberOfRows??0, columns=a.numberOfColumns??0, rowGap=a.rowGutter??5, colGap=a.columnGutter??5;
        if (![rows,columns].every(n=>Number.isInteger(n)&&n>=0) || ![rowGap,colGap].every(n=>Number.isFinite(n)&&n>=0)) throw Error('Invalid grid dimensions');
        const color=uiColor(a.guideColor??'BLUE');
        const layer=a.layerName===undefined?doc.activeLayer:doc.layers.itemByName(a.layerName);
        if(!layer.isValid || layer.locked) throw Error('Guide layer missing or locked');
        const old=items(m.guides).map(g=>g.id);
        if(a.removeExisting && old.some(id=>{const g=m.guides.itemByID(id);return g.locked||g.itemLayer.locked;})) throw Error('Cannot replace locked guides');
        try {m.createGuides(rows,columns,rowGap+' mm',colGap+' mm',color,a.fitMargins??true,false,layer);}
        catch(error) {
            for(const id of items(m.guides).map(g=>g.id)) if(!old.includes(id)) m.guides.itemByID(id).remove();
            throw error;
        }
        if(a.removeExisting) for(const id of old) m.guides.itemByID(id).remove();
        return {success:true,masterName:m.name,rows,columns,guides:m.guides.length};
    }
    const pageIndex=a.pageIndex??0;
    if (!Number.isInteger(pageIndex)||pageIndex<0||pageIndex>=m.pages.length) throw Error('Invalid parent page index');
    const page=m.pages.item(pageIndex);
    const x=a.x??10,y=a.y??10,w=a.width??100,h=a.height??50;
    if (![x,y,w,h].every(Number.isFinite)||w<=0||h<=0) throw Error('Invalid frame bounds');
    const prefs=app.scriptPreferences,unit=prefs.measurementUnit,created=[];
    function color(name) {
        const value=swatch(doc,name,created);
        if (!value) throw Error('Swatch not found: '+name);
        return value;
    }
    let item;
    try {
        prefs.measurementUnit=I.MeasurementUnits.MILLIMETERS;
        const top=page.bounds[0]+y,left=page.bounds[1]+x;
        const bounds=[top,left,top+h,left+w];
        if (action==='text') {
            if (typeof a.content!=='string') throw Error('Provide frame content');
            if (a.isPrimaryTextFrame && a.content.length) throw Error('InDesign requires an empty primary text frame');
            const size=a.fontSize??12;
            const family=a.fontFamily??'Arial';
            const style=a.fontStyle==='Normal'?'Regular':a.fontStyle??'Regular';
            const font=app.fonts.itemByName(family.includes('\t')?family:family+'\t'+style);
            if (!font.isValid || String(font.status)!=='INSTALLED') throw Error('Font not installed: '+family+' '+style);
            const alignment=a.alignment??'LEFT_ALIGN';
            const justification=I.Justification[alignment==='JUSTIFY'?'FULLY_JUSTIFIED':alignment];
            if (justification==null || !Number.isFinite(size) || size<0.1 || size>1296) throw Error('Invalid text formatting');
            const fill=color(a.textColor??'Black');
            item=page.textFrames.add({geometricBounds:bounds});
            item.contents=a.content.replace(/\r\n|\n/g,'\r');
            const text=a.content.length?item.parentStory.texts.item(0):item.parentStory.insertionPoints.item(0);
            text.properties={appliedFont:font,pointSize:size+' pt',fillColor:fill,justification};
            if (a.isPrimaryTextFrame) {
                const win=doc.layoutWindows.item(0);
                if (!win.isValid) throw Error('Open a layout window to set a primary text frame');
                const prior=win.activePage, selection=Array.from(app.selection);
                try {
                    win.activePage=page;
                    item.select();
                    const command=app.menuActions.itemByID(6167); // Primary Text Frame
                    if (!command.isValid || !command.enabled) throw Error('Cannot designate this primary text frame');
                    await command.invoke();
                    if (m.primaryTextFrame?.id!==item.id) throw Error('InDesign did not set the primary frame');
                } finally {
                    win.activePage=prior;
                    app.select(selection.length?selection:I.NothingEnum.NOTHING);
                }
            }
        } else {
            const weight=a.strokeWidth??a.strokeWeight??1, radius=a.cornerRadius??0;
            if (![weight,radius].every(n=>Number.isFinite(n)&&n>=0)) throw Error('Invalid stroke width or corner radius');
            const fill=color(a.fillColor??'None'),stroke=color(a.strokeColor??'Black');
            item=page.rectangles.add({geometricBounds:bounds,fillColor:fill,strokeColor:stroke,strokeWeight:weight+' pt'});
            for(const corner of ['topLeft','topRight','bottomLeft','bottomRight']) {
                item[corner+'CornerOption']=radius?I.CornerOptions.ROUNDED_CORNER:I.CornerOptions.NONE;
                if(radius) item[corner+'CornerRadius']=radius+' mm';
            }
        }
        return {success:true,id:item.id,pageIndex,pageId:page.id,geometricBounds:item.geometricBounds};
    } catch (error) {
        if (item?.isValid) item.remove();
        for(const c of created) if(c.isValid)c.remove();
        throw error;
    } finally {prefs.measurementUnit=unit;}
}

async function run(action,args,title) {
    const code='return await ('+masterCommand.toString()+')('+JSON.stringify(action)+','+JSON.stringify(args??{})+','+resolveSwatch.toString()+');';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),title);
}

export class MasterSpreadHandlers {
    static createMasterSpread(args) {return run('create',args,'Create Master Spread');}
    static listMasterSpreads() {return run('list',{},'List Master Spreads');}
    static deleteMasterSpread(args) {return run('delete',args,'Delete Master Spread');}
    static duplicateMasterSpread(args) {return run('duplicate',args,'Duplicate Master Spread');}
    static applyMasterSpread(args) {return run('apply',args,'Apply Master Spread');}
    static createMasterTextFrame(args) {return run('text',args,'Create Master Text Frame');}
    static createMasterRectangle(args) {return run('rectangle',args,'Create Master Rectangle');}
    static createMasterGuides(args) {return run('guides',args,'Create Master Guides');}
    static getMasterSpreadInfo(args) {return run('info',args,'Get Master Spread Info');}
}
