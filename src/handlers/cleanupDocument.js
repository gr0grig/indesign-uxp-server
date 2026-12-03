import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

// Use InDesign's own "Select All Unused" logic so styles referenced by other
// styles, tables and content on parent pages are protected by the application.
function cleanupNative(documentId,opts) {
    var doc=app.documents.itemByID(documentId),actions=[],total=0;
    var ui=app.scriptPreferences.userInteractionLevel;
    function removed(kind,count) {
        if (count) {actions.push(kind+': '+count);total+=count;}
    }
    function cleanStyles() {
        var panels=[
            ['allObjectStyles','Object Styles',113167,113156],['allTableStyles','Table Styles',132111,132100],
            ['allCellStyles','Cell Styles',132131,132125],['allParagraphStyles','Paragraph Styles',8474,8451],
            ['allCharacterStyles','Character Styles',8454,8475]
        ];
        var changed;
        do {
            changed=false;
            for (var k=0;k<panels.length;k++) {
                var spec=panels[k],before=doc[spec[0]].length;
                var select=app.menuActions.itemByID(spec[2]),del=app.menuActions.itemByID(spec[3]);
                var panel=app.panels.itemByName('$ID/'+spec[1]);
                if (!panel.isValid) panel=app.panels.itemByName(select.area.replace(/^.*:\s*/,''));
                if (!panel.isValid) throw Error('Cannot resolve native panel: '+spec[1]);
                var visible=panel.visible;
                try {
                    panel.visible=true;
                    if (!select.enabled) throw Error('Cannot select unused '+spec[1]);
                    select.invoke();
                    if (del.enabled) del.invoke();
                } finally {panel.visible=visible;}
                var delta=before-doc[spec[0]].length;
                if (delta) {removed(spec[1],delta);changed=true;}
            }
        } while (changed);
    }
    function cleanHidden() {
        var items=doc.allPageItems,initial=items.length,targets=[],hidden={},locked=[],i,p;
        for (i=0;i<items.length;i++) if (items[i].visible===false || !items[i].itemLayer.visible) hidden[':'+items[i].id]=true;
        for (i=0;i<items.length;i++) {
            var item=items[i],alreadyHidden=false;
            if (!hidden[':'+item.id]) continue;
            for (p=item.parent;p && p.isValid && p.constructor.name!=='Document';p=p.parent) {
                if ('id' in p && hidden[':'+p.id]) {alreadyHidden=true;break;}
            }
            if (!alreadyHidden) targets.push(item);
        }
        try {
            for (i=0;i<targets.length;i++) {
                var target=targets[i];
                if (!target.isValid) continue;
                var layer=target.itemLayer;
                if (layer.locked) {layer.locked=false;locked.push(layer);}
                var ancestors=[];
                for (p=target;p && p.isValid && p.constructor.name!=='Document';p=p.parent) {
                    if ('locked' in p && p.locked) ancestors.push(p);
                }
                for (var j=ancestors.length-1;j>=0;j--) {ancestors[j].locked=false;locked.push(ancestors[j]);}
                target.remove();
            }
        } finally {
            for (i=locked.length-1;i>=0;i--) if (locked[i].isValid) locked[i].locked=true;
        }
        removed('Hidden page items',initial-doc.allPageItems.length);
    }
    function cleanLayers() {
        var occupied={},items=doc.allPageItems,guides=doc.guides.everyItem().getElements(),i;
        for (i=0;i<items.length;i++) occupied[':'+items[i].itemLayer.id]=true;
        for (i=0;i<guides.length;i++) occupied[':'+guides[i].itemLayer.id]=true;
        var list=doc.layers.everyItem().getElements(),populated=false,active=doc.activeLayer.id;
        for (i=0;i<list.length;i++) if (occupied[':'+list[i].id]) populated=true;
        for (i=list.length-1;i>=0;i--) {
            if (occupied[':'+list[i].id] || (!populated && list[i].id===active)) continue;
            list[i].remove();
        }
        removed('Empty layers',list.length-doc.layers.length);
    }
    try {
        app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        if (opts.removeHiddenElements) cleanHidden();
        if (opts.removeUnusedStyles) cleanStyles();
        if (opts.removeUnusedColors) {
            var initial=doc.swatches.length;
            var unused=doc.unusedSwatches;
            while (unused.length) {
                var before=doc.swatches.length;
                var deletable=0;
                for (var i=unused.length-1;i>=0;i--) {
                    var swatch=unused[i];
                    if (!swatch.isValid || !swatch.name) continue;
                    swatch.remove();deletable++;
                }
                if (!deletable) break;
                if (before===doc.swatches.length) throw Error('InDesign did not remove the unused swatches');
                unused=doc.unusedSwatches;
            }
            removed('Unused swatches',initial-doc.swatches.length);
        }
        if (opts.removeUnusedLayers) cleanLayers();
        return [total,actions.join('|')];
    } finally {app.scriptPreferences.userInteractionLevel=ui;}
}

export async function cleanupDocument(opts={}) {
    const name='MCP cleanup '+randomUUID();
    const code='if(!app.documents.length)throw Error("Open a document first");const d=app.activeDocument,I=require("indesign"),name='+JSON.stringify(name)+';'+
        'const script='+JSON.stringify('('+cleanupNative.toString()+')(arguments[0],'+JSON.stringify(opts)+')')+';'+
        'try{const [removedItems,log]=await app.doScript(script,I.ScriptLanguage.JAVASCRIPT,[d.id],I.UndoModes.ENTIRE_SCRIPT,name);return {success:true,removedItems,actions:log?log.split("|"):[]};}'+
        'catch(error){if(d.undoHistory[0]===name)await d.undo();throw error;}';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),'Cleanup Document');
}
