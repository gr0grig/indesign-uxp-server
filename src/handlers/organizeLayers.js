import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function inventory(doc) {
    const layers=doc.layers.everyItem().getElements().map((l,index)=>({id:l.id,index,name:l.name,
        visible:l.visible,locked:l.locked,printable:l.printable,active:l.id===doc.activeLayer.id,pageItemCount:0,guideCount:0}));
    const byId=new Map(layers.map(l=>[l.id,l]));
    // Layer.pageItems and Layer.guides omit items on parent spreads in InDesign 20.4.
    for (const item of doc.allPageItems) byId.get(item.itemLayer.id).pageItemCount++;
    for (const guide of doc.guides.everyItem().getElements()) byId.get(guide.itemLayer.id).guideCount++;
    return layers;
}

// A merge keeps the destination layer's native state, stacking order within each source and object IDs.
function applyPlan(documentId,plan) {
    var doc=app.documents.itemByID(documentId), collection=doc.layers, i;
    for (i=0;i<plan.merges.length;i++) {
        var pair=plan.merges[i],target=collection.itemByID(pair[0]),source=collection.itemByID(pair[1]);
        var merged=target.merge(source);
        if (merged.id!==pair[0]) throw Error('InDesign merged into an unexpected layer');
    }
    for (i=0;i<plan.empty.length;i++) collection.itemByID(plan.empty[i]).remove();
    if (plan.order) {
        for (i=0;i<plan.order.length;i++) {
            var current=collection.item(i);
            if (current.id!==plan.order[i]) collection.itemByID(plan.order[i]).move(LocationOptions.BEFORE,current);
        }
    }
    if (doc.activeLayer.id!==plan.active) doc.activeLayer=collection.itemByID(plan.active);
}

async function organize(doc,options,name) {
    const before=inventory(doc), actions=[];
    const plan={merges:[],empty:[],order:null,active:doc.activeLayer.id};
    let layers=before.slice();
    if (options.mergeSimilarLayers) {
        const families=new Map();
        for (const layer of layers) {
            const full=layer.name.trim().replace(/\s+/g,' ').toLowerCase();
            const stem=full.replace(/^(?:copy of|копия)\s+/,'').replace(/\s+(?:\((?:copy|копия)(?: \d+)?\)|(?:copy|копия)(?: \d+)?)$/,'');
            if (!families.has(stem)) families.set(stem,[]);
            families.get(stem).push({layer,original:stem===full});
        }
        const removed=new Set();
        for (const family of families.values()) {
            const target=(family.find(m=>m.original)||family[0]).layer;
            for (const {layer} of family) {
                if (layer===target) continue;
                plan.merges.push([target.id,layer.id]);
                target.pageItemCount+=layer.pageItemCount;
                target.guideCount+=layer.guideCount;
                removed.add(layer.id);
                if (plan.active===layer.id) plan.active=target.id;
                actions.push('Merged '+layer.name+' into '+target.name);
            }
        }
        layers=layers.filter(l=>!removed.has(l.id));
    }
    if (options.deleteEmptyLayers) {
        const populated=layers.filter(l=>l.pageItemCount || l.guideCount);
        const keep=populated.length?populated:layers.filter(l=>l.id===plan.active);
        for (const layer of layers) {
            if (keep.includes(layer)) continue;
            plan.empty.push(layer.id);
            actions.push('Deleted empty layer: '+layer.name);
        }
        if (!keep.some(l=>l.id===plan.active)) plan.active=keep[0].id;
        layers=keep;
    }
    if (options.sortLayers) {
        const collator=new Intl.Collator(undefined,{numeric:true,sensitivity:'base'});
        const sorted=layers.slice().sort((a,b)=>collator.compare(a.name,b.name)||a.index-b.index);
        if (sorted.some((l,i)=>layers[i]!==l)) {
            plan.order=sorted.map(l=>l.id);
            actions.push('Sorted layers alphabetically');
        }
    }
    if (actions.length) {
        const I=require('indesign'),prefs=app.scriptPreferences,ui=prefs.userInteractionLevel;
        try {
            prefs.userInteractionLevel=I.UserInteractionLevels.NEVER_INTERACT;
            const script='('+applyPlan.toString()+')('+doc.id+','+JSON.stringify(plan)+')';
            await app.doScript(script,I.ScriptLanguage.JAVASCRIPT,undefined,I.UndoModes.ENTIRE_SCRIPT,name);
        } catch (error) {
            if (doc.undoHistory[0]===name) await doc.undo();
            throw error;
        } finally {prefs.userInteractionLevel=ui;}
    }
    return {success:true,actions,layers:inventory(doc),message:'Layer organization completed.'};
}

export async function documentLayers(options={},edit=false) {
    let code='if(!app.documents.length)throw Error("No document open");const doc=app.activeDocument;const o='+JSON.stringify(options)+';\n'+inventory.toString()+'\n';
    if (edit) code+=applyPlan.toString()+'\nreturn await ('+organize.toString()+')(doc,o,'+JSON.stringify('MCP layers '+randomUUID())+')';
    else code+='const layers=inventory(doc).filter(l=>(o.includeHidden!==false||l.visible)&&(o.includeLocked!==false||!l.locked));return {success:true,count:layers.length,layers}';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),edit?'Organize Document Layers':'Get Document Layers');
}
