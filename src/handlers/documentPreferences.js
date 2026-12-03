import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {gridFields} from './gridSettings.js';

const same=names=>Object.fromEntries(names.split(' ').map(key=>[key,key]));
const groups={
    GENERAL:{documentPreferences:{
        ...same('pageWidth pageHeight facingPages pageOrientation pagesPerDocument startPageNumber documentBleedTopOffset documentBleedBottomOffset documentBleedInsideOrLeftOffset documentBleedOutsideOrRightOffset documentBleedUniformSize documentSlugUniformSize allowPageShuffle'),
        documentSlugTopOffset:'slugTopOffset',documentSlugBottomOffset:'slugBottomOffset',documentSlugInsideOrLeftOffset:'slugInsideOrLeftOffset',documentSlugOutsideOrRightOffset:'slugRightOrOutsideOffset'}},
    GRID:{gridPreferences:{...gridFields,gridsInBack:'gridsInBack',baselineGridRelativeOption:'baselineGridRelativeOption'},textDefaults:{gridAlignment:'gridAlignment'}},
    GUIDES:{guidePreferences:{...same('guidesLocked guidesInBack guidesShown'),guidesSnapTo:'guidesSnapto',guidesViewThreshold:'rulerGuidesViewThreshold',rulerGuidesColor:'rulerGuidesColor'},
        viewPreferences:{guidesSnapToZone:'guideSnaptoZone'}},
    TEXT:{textPreferences:{...same('typographersQuotes highlightSubstitutedFonts highlightSubstitutedGlyphs highlightHjViolations highlightCustomSpacing showInvisibles useParagraphLeading smartTextReflow'),
        useTypographersQuotes:'typographersQuotes',highlightKeepsViolations:'highlightKeeps'}},
    HYPHENATION:{textDefaults:same('hyphenation hyphenateCapitalizedWords hyphenateBeforeLast hyphenateAfterFirst hyphenateWordsLongerThan hyphenateLadderLimit hyphenationZone hyphenWeight hyphenateLastWord hyphenateAcrossColumns')},
    STORY:{storyPreferences:same('opticalMarginAlignment opticalMarginSize storyDirection')},
    VIEW:{viewPreferences:same('horizontalMeasurementUnits verticalMeasurementUnits rulerOrigin showFrameEdges showRulers showNotes cursorKeyIncrement guideSnaptoZone horizontalCustomPoints verticalCustomPoints')},
    MARGINS:{marginPreferences:{marginTop:'top',marginBottom:'bottom',marginLeft:'left',marginRight:'right',columnCount:'columnCount',columnGutter:'columnGutter'}}
};
const enumTypes={pageOrientation:'PageOrientation',rulerOrigin:'RulerOrigin',horizontalMeasurementUnits:'MeasurementUnits',verticalMeasurementUnits:'MeasurementUnits',
    storyDirection:'StoryDirectionOptions',gridAlignment:'GridAlignment',baselineGridRelativeOption:'BaselineGridRelativeOption',
    gridColor:'UIColors',baselineColor:'UIColors',rulerGuidesColor:'UIColors'};
const lengths=new Set(('pageWidth pageHeight documentBleedTopOffset documentBleedBottomOffset documentBleedInsideOrLeftOffset documentBleedOutsideOrRightOffset slugTopOffset slugBottomOffset slugInsideOrLeftOffset slugRightOrOutsideOffset '+
    'top bottom left right columnGutter horizontalGridlineDivision verticalGridlineDivision baselineStart baselineDivision opticalMarginSize hyphenationZone cursorKeyIncrement').split(' '));

function fieldsFor(type) {
    if (!Object.hasOwn(groups,type)) throw Error('Unknown preference group: '+type);
    const fields={};
    for (const [owner,mapping] of Object.entries(groups[type])) {
        for (const [key,names] of Object.entries(mapping)) {
            fields[key]=[names].flat().map(prop=>({owner,prop,enumType:enumTypes[prop],length:lengths.has(prop)}));
        }
    }
    return fields;
}

// Native script. Number-valued lengths use millimeters; explicit unit strings pass through unchanged.
function writeNative(id,changes) {
    var doc=app.documents.itemByID(id),i;
    for (i=0;i<changes.length;i++) {
        var c=changes[i],v=c.value;
        if (c.enumType && typeof v==='string') v=$.global[c.enumType][v];
        if (c.length && typeof v==='number') v=v+' mm';
        doc[c.owner][c.prop]=v;
    }
}

async function apply(doc,fields,input,name) {
    const I=require('indesign'),write=input!==null,changes=new Map();
    function read({owner,prop,enumType}) {
        if ((prop==='horizontalCustomPoints' && String(doc.viewPreferences.horizontalMeasurementUnits)!=='CUSTOM') ||
            (prop==='verticalCustomPoints' && String(doc.viewPreferences.verticalMeasurementUnits)!=='CUSTOM')) return null;
        const value=doc[owner][prop];
        if (value==null) throw Error('Preference unavailable in this InDesign version: '+prop);
        return enumType && !Array.isArray(value)?String(value):value;
    }
    function values() {
        const prefs={};
        for (const [key,targets] of Object.entries(fields)) {
            const vals=targets.map(read);
            prefs[key]=vals.every(v=>v===vals[0])?vals[0]:null;
        }
        return prefs;
    }
    if (!write) return {preferences:values()};
    for (const [key,userValue] of Object.entries(input)) {
        if (!Object.hasOwn(fields,key)) throw Error('Unsupported preference: '+key+'. Available: '+Object.keys(fields).join(', '));
        for (const f of fields[key]) {
            const old=read(f);
            let value=userValue;
            if (f.enumType) {
                if (f.enumType==='UIColors' && (Array.isArray(value)||/^\s*\d+\s*,/.test(String(value)))) {
                    value=Array.isArray(value)?value:String(value).split(',').map(Number);
                    if (value.length!==3||!value.every(v=>Number.isInteger(v)&&v>=0&&v<=255)) throw Error('Expected three RGB channels for '+key);
                } else {
                    if (typeof value!=='string') throw Error('Expected a named '+f.enumType+' for '+key);
                    value=value.trim().toUpperCase().replace(/ /g,'_');
                    if (I[f.enumType]?.[value]==null) throw Error('Invalid '+key+': '+value);
                }
            } else if (typeof old==='boolean') {
                if (typeof value!=='boolean') throw Error('Expected a boolean for '+key);
            } else if (!(typeof value==='number' && Number.isFinite(value)) && !(f.length && typeof value==='string' && value.trim())) {
                throw Error('Expected a number'+(f.length?' or measurement':'')+' for '+key);
            }
            const previous=changes.get(f.prop);
            if (previous && JSON.stringify(previous.value)!==JSON.stringify(value)) throw Error('Conflicting settings for '+f.prop);
            changes.set(f.prop,{...f,value,old});
        }
    }
    for (const [flag,offsets] of [
        ['documentBleedUniformSize',['documentBleedTopOffset','documentBleedBottomOffset','documentBleedInsideOrLeftOffset','documentBleedOutsideOrRightOffset']],
        ['documentSlugUniformSize',['slugTopOffset','slugBottomOffset','slugInsideOrLeftOffset','slugRightOrOutsideOffset']]
    ]) {
        const selected=offsets.filter(k=>changes.has(k));
        if (!selected.length) continue;
        const uniform=changes.get(flag);
        if (uniform?.value) {
            const first=changes.get(selected[0]);
            if (selected.some(k=>changes.get(k).value!==first.value)) throw Error('Conflicting offsets for '+flag);
            for (const prop of selected) changes.delete(prop);
            changes.set(offsets[0],{...first,prop:offsets[0],old:doc.documentPreferences[offsets[0]]});
        } else if (!uniform && selected.some(k=>k!==offsets[0])) {
            changes.set(flag,{owner:'documentPreferences',prop:flag,value:false,old:doc.documentPreferences[flag]});
        }
    }
    // Set uniform flags/orientation before offsets/dimensions and change page count last.
    const rank=c=>c.prop.endsWith('UniformSize')||c.prop==='pageOrientation'?-1:c.prop==='pagesPerDocument'?1:0;
    const plan=[...changes.values()].sort((a,b)=>rank(a)-rank(b));
    const native=cs=>'('+writeNative.toString()+')('+doc.id+','+JSON.stringify(cs)+')';
    let preferences;
    try {
        if (plan.length) await app.doScript(native(plan),I.ScriptLanguage.JAVASCRIPT,undefined,I.UndoModes.ENTIRE_SCRIPT,name);
        preferences=values();
        for (const change of plan) {
            const actual=read(change),expected=change.value;
            if (change.length && typeof expected==='string') continue;
            const ok=typeof expected==='number'?Math.abs(actual-expected)<0.001:JSON.stringify(actual)===JSON.stringify(expected);
            if (!ok) throw Error('InDesign rejected '+change.prop+' (expected '+expected+', read '+actual+')');
        }
    } catch (error) {
        if (doc.undoHistory[0]===name) await doc.undo();
        // View settings may be outside the document's native undo history.
        const remaining=plan.filter(c=>c.old!==null && JSON.stringify(read(c))!==JSON.stringify(c.old));
        if (remaining.length) await app.doScript(native(remaining.map(c=>({...c,value:c.old}))),I.ScriptLanguage.JAVASCRIPT);
        throw error;
    }
    return {preferences,updatedCount:Object.keys(input).length,message:'Document preferences updated successfully.'};
}

export async function documentPreferences(args={},write=false) {
    const type=args.preferenceType??'GENERAL',fields=fieldsFor(type),input=write?args.preferences:null;
    if (write && (!input || typeof input!=='object' || Array.isArray(input))) throw Error('Provide a preferences object');
    const params=[fields,input,'MCP preferences '+randomUUID()].map(x=>JSON.stringify(x)).join(',');
    const code=writeNative.toString()+'\nif(!app.documents.length)throw Error("Open a document first");const d=app.activeDocument,I=require("indesign"),p=app.scriptPreferences,unit=p.measurementUnit,ui=p.userInteractionLevel;'+
        'try{p.measurementUnit=I.MeasurementUnits.MILLIMETERS;p.userInteractionLevel=I.UserInteractionLevels.NEVER_INTERACT;return await ('+apply.toString()+')(d,'+params+');}finally{p.measurementUnit=unit;p.userInteractionLevel=ui;}';
    const result=await ScriptExecutor.executeViaUXP(code);
    return formatResponse({success:true,preferenceType:type,...result},write?'Set Document Preferences':'Get Document Preferences');
}
