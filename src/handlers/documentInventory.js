import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {sessionManager} from '../core/sessionManager.js';

function createNative(options) {
    var doc,prefs=app.scriptPreferences,ui=prefs.userInteractionLevel,unit=prefs.measurementUnit;
    function margins(values) {
        doc.marginPreferences.properties=values;
        var parents=doc.masterSpreads.everyItem().pages.everyItem().getElements(), pages=doc.pages.everyItem().getElements();
        for (var i=0;i<parents.length;i++) parents[i].marginPreferences.properties=values;
        for (var j=0;j<pages.length;j++) pages[j].marginPreferences.properties=values;
    }
    try {
        prefs.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        prefs.measurementUnit=MeasurementUnits.MILLIMETERS;
        doc=app.documents.add();
        margins({top:0,bottom:0,left:0,right:0});
        var p=doc.documentPreferences;
        p.documentBleedUniformSize=false;
        p.pageWidth=options.width;
        p.pageHeight=options.height;
        p.properties={facingPages:options.facingPages,
            documentBleedTopOffset:options.bleedTop+' mm',documentBleedBottomOffset:options.bleedBottom+' mm',
            documentBleedInsideOrLeftOffset:options.bleedInside+' mm',documentBleedOutsideOrRightOffset:options.bleedOutside+' mm',
            pagesPerDocument:options.pages};
        p.documentBleedUniformSize=options.bleedTop===options.bleedBottom && options.bleedTop===options.bleedInside && options.bleedTop===options.bleedOutside;
        margins({top:options.marginTop+' mm',bottom:options.marginBottom+' mm',left:options.marginLeft+' mm',right:options.marginRight+' mm'});
        var actual=[p.pageWidth,p.pageHeight,p.documentBleedTopOffset,p.documentBleedBottomOffset,p.documentBleedInsideOrLeftOffset,p.documentBleedOutsideOrRightOffset];
        var expected=[options.width,options.height,options.bleedTop,options.bleedBottom,options.bleedInside,options.bleedOutside];
        for (var n=0;n<actual.length;n++) if (Math.abs(actual[n]-expected[n])>0.01) throw Error('InDesign rejected the requested page dimensions or bleed');
        if (doc.pages.length!==options.pages || p.facingPages!==options.facingPages) throw Error('InDesign rejected the requested pagination');
        return doc.id;
    } catch (error) {
        if (doc && doc.isValid) doc.close(SaveOptions.NO);
        throw error;
    } finally {prefs.measurementUnit=unit;prefs.userInteractionLevel=ui;}
}

export async function createDocument(args={}) {
    const o={width:210,height:297,pages:1,facingPages:false,pageOrientation:'PORTRAIT',bleedTop:3,bleedBottom:3,bleedInside:3,
        bleedOutside:3,marginTop:20,marginBottom:20,marginLeft:20,marginRight:20,...args};
    if (!(o.width>0 && o.height>0)) throw Error('Page dimensions must be positive');
    if ((o.pageOrientation==='LANDSCAPE' && o.width<o.height) || (o.pageOrientation==='PORTRAIT' && o.width>o.height)) [o.width,o.height]=[o.height,o.width];
    if (o.marginLeft+o.marginRight>=o.width || o.marginTop+o.marginBottom>=o.height) throw Error('Margins must leave space on the page');
    for (const key of Object.keys(o)) if (/^(margin|bleed)/.test(key) && o[key]<0) throw Error(key+' must be nonnegative');
    o.pages=Math.min(9999,Math.max(1,Math.round(o.pages)));
    const script='('+createNative.toString()+')('+JSON.stringify(o)+')';
    const result=await ScriptExecutor.executeViaUXP('const id=await app.doScript('+JSON.stringify(script)+',require("indesign").ScriptLanguage.JAVASCRIPT);'+
        'const d=app.documents.itemByID(id);return {documentId:id,name:d.name,pages:d.pages.length}');
    sessionManager.setActiveDocument({documentId:result.documentId,name:result.name,path:'Unsaved',pages:result.pages,width:o.width,height:o.height});
    sessionManager.setPageDimensions({width:o.width,height:o.height});
    const pt=mm=>Math.round(mm*72/25.4*100)/100;
    return formatResponse({success:true,...result,widthPt:pt(o.width),heightPt:pt(o.height)},'Create Document');
}

function elements(doc,{elementType='all'}) {
    if (!['all','text','graphics','tables'].includes(elementType)) throw Error('Unknown element type: '+elementType);
    const all=elementType==='all', counts={}, result={};
    const items=doc.allPageItems;
    const stories=doc.stories.everyItem().getElements();
    function describe(item) {
        const page=item.parentPage;
        return {id:item.id,type:item.constructor.name,name:item.name||'',pageId:page?.id??null,
            pageIndex:page?.parent.constructor.name==='Spread'?page.documentOffset:null,parentId:item.parent.id};
    }
    if (all) {
        counts.allPageItems=items.length;
        counts.groups=items.filter(x=>x.constructor.name==='Group').length;
        counts.layers=doc.layers.length;
        result.pageItems=items.map(describe);
    }
    if (all || elementType==='text') {
        result.textFrames=items.filter(x=>x.constructor.name==='TextFrame').map(describe);
        counts.textFrames=result.textFrames.length;
        result.storyIds=stories.map(s=>s.id);
        counts.stories=stories.length;
    }
    if (all || elementType==='graphics') {
        for (const [type,key] of [['Rectangle','rectangles'],['Oval','ovals'],['Polygon','polygons'],['GraphicLine','graphicLines']])
            counts[key]=items.filter(i=>i.constructor.name===type).length;
        result.graphics=Array.from(doc.allGraphics,describe);
        counts.allGraphics=result.graphics.length;
        if (!all) result.pageItems=items.filter(i=>['Rectangle','Oval','Polygon','GraphicLine'].includes(i.constructor.name)).map(describe);
    }
    if (all || elementType==='tables') {
        const found=new Map();
        function scan(tables,storyId) {
            for (const table of tables.everyItem().getElements()) {
                if (found.has(table.id)) continue;
                found.set(table.id,{id:table.id,storyId,rows:table.rows.length,columns:table.columns.length});
                for (const cell of table.cells.everyItem().getElements()) if (cell.tables.length) scan(cell.tables,storyId);
            }
        }
        for (const s of stories) scan(s.tables,s.id);
        result.tables=Array.from(found.values());
        counts.tables=result.tables.length;
    }
    return {elementType,counts,...result};
}

function styles(doc,{styleType='PARAGRAPH'}) {
    const names={PARAGRAPH:'allParagraphStyles',CHARACTER:'allCharacterStyles',OBJECT:'allObjectStyles',TABLE:'allTableStyles',CELL:'allCellStyles'};
    if (!names[styleType]) throw Error('Unknown style type');
    const details=Array.from(doc[names[styleType]],style=>{
        const groupPath=[];
        for (let parent=style.parent;parent && parent.constructor.name.endsWith('StyleGroup');parent=parent.parent) groupPath.unshift(parent.name);
        return {id:style.id,name:style.name,groupPath};
    });
    return {styleType,count:details.length,styles:details.map(s=>s.name),details};
}

function colors(doc,{includeSwatches=true,includeGradients=true,includeTints=true}) {
    const all=c=>c.everyItem().getElements();
    const colors=all(doc.colors).map(c=>({id:c.id,name:c.name,model:String(c.model),space:String(c.space),values:c.colorValue}));
    const gradients=includeGradients?all(doc.gradients).map(g=>({id:g.id,name:g.name,type:String(g.type),
        stops:all(g.gradientStops).map((s,i)=>({color:s.stopColor.name,location:s.location,midpoint:i>0?s.midpoint:null}))})):null;
    const tints=includeTints?all(doc.tints).map(t=>({id:t.id,name:t.name,baseColor:t.baseColor.name,tint:t.tintValue})):null;
    return {colors,swatches:includeSwatches?all(doc.swatches).map(s=>s.name):null,gradients:gradients?.map(g=>g.name)??null,
        tints:tints?.map(t=>t.name)??null,gradientDetails:gradients,tintDetails:tints};
}

export async function inspectDocument(kind,args={}) {
    const [fn,title]={elements:[elements,'Get Document Elements'],styles:[styles,'Get Document Styles'],colors:[colors,'Get Document Colors']}[kind];
    const code='if(!app.documents.length)throw Error("No document open");return ('+fn.toString()+')(app.activeDocument,'+JSON.stringify(args)+')';
    const result=await ScriptExecutor.executeViaUXP(code);
    return formatResponse({success:true,...result},title);
}
