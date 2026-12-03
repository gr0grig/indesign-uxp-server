import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

// Native file and cloud Document objects must stay inside the InDesign scripting engine.
export function embedCloudAssets(d,includeAssets) {
    if (!includeAssets) return 0;
    var count=0,links=d.links.everyItem().getElements();
    for (var i=0;i<links.length;i++) {
        var link=links[i];
        if (!link.isValid || link.status===LinkStatus.LINK_EMBEDDED) continue;
        if (link.status===LinkStatus.LINK_OUT_OF_DATE) link.update();
        if (link.status!==LinkStatus.NORMAL) throw Error('Cannot include linked asset: '+link.name+' ('+link.status+')');
        link.unlink();
        if (link.isValid && link.status!==LinkStatus.LINK_EMBEDDED) throw Error('InDesign did not embed '+link.name);
        count++;
    }
    return count;
}

// File lifetime follows native execution, including when the MCP caller disconnects.
export function withCloudCopy(source, directory, includeAssets, operation) {
    var file=File(directory.fullName+'/working.indd'),working;
    var pref=app.scriptPreferences,ui=pref.userInteractionLevel;
    if (directory.exists || !directory.create()) throw Error('Cannot create private InDesign working directory');
    try {
        pref.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        source.saveACopy(file);
        working=app.open(file,false);
        var count=embedCloudAssets(working,includeAssets);
        return operation(working,count);
    } finally {
        try {
            if (working && working.isValid) working.close(SaveOptions.NO);
            if (file.exists && !file.remove()) throw Error('Could not remove temporary copy: '+file.fsName);
            if (directory.exists && !directory.remove()) throw Error('Could not remove working directory: '+directory.fsName);
        } finally {pref.userInteractionLevel=ui;}
    }
}

function cloudOperation(action,options) {
    var ui=app.scriptPreferences.userInteractionLevel,source;
    function inspect(d) {
        if (!d || !d.isValid || !d.isCloudDocument || !d.cloudPath) throw Error('InDesign did not return a cloud document');
        return [d.cloudPath,d.name,d.id];
    }
    try {
        app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
        if (action==='open') {
            for (var j=0;j<app.documents.length;j++) {
                var current=app.documents.item(j);
                if (current.isCloudDocument && current.cloudPath===options.reference && current.layoutWindows.length) {
                    app.activeWindow=current.layoutWindows.firstItem();
                    return inspect(current);
                }
            }
            return inspect(app.openCloudDocument(options.reference,true));
        }
        if (!app.documents.length) throw Error('Open a document first');
        source=app.activeDocument;
        var reference=options.reference;
        var same=source.isCloudDocument && (source.cloudPath===reference || source.name===reference || source.name.replace(/\.inddc$/i,'')===reference);
        if (same) {
            var included=embedCloudAssets(source,options.includeAssets);
            source.save();
            return inspect(source).concat([included]);
        }
        var directory=Folder(Folder.temp.fullName+'/indesign-cloud-copy-'+options.nonce);
        return withCloudCopy(source,directory,options.includeAssets,function(working,count) {
            var workingId=working.id,existing={},opened;
            for (var k=0;k<app.documents.length;k++) existing[':'+app.documents.item(k).id]=true;
            try {
                opened=working.saveAsCloud(reference);
                if (!opened || !opened.isValid) opened=working;
                return inspect(opened).concat([count]);
            } finally {
                if (opened && opened.isValid && opened.id!==workingId && !existing[':'+opened.id]) opened.close(SaveOptions.NO);
            }
        });
    } finally {app.scriptPreferences.userInteractionLevel=ui;}
}

export async function cloudDocument(action,args) {
    const reference=action==='save'?args.cloudName:args.cloudDocumentId;
    if (typeof reference!=='string' || !reference.trim() || /[\u0000-\u001f]/.test(reference)) throw Error('Provide a nonempty Adobe cloud name or asset reference');
    const options={reference,includeAssets:args.includeAssets!==false,nonce:randomUUID()};
    const script=[embedCloudAssets,withCloudCopy].map(f=>f.toString()).join('\n')+'\n('+cloudOperation.toString()+')('+JSON.stringify(action)+','+JSON.stringify(options)+')';
    const undoName='MCP cloud '+options.nonce;
    const code='const I=require("indesign"),d=app.documents.length?app.activeDocument:null,name='+JSON.stringify(undoName)+';'+
        'try{return await app.doScript('+JSON.stringify(script)+',I.ScriptLanguage.JAVASCRIPT,undefined,I.UndoModes.ENTIRE_SCRIPT,name);}'+
        'catch(error){if(d?.isValid&&d.isCloudDocument&&d.undoHistory[0]===name)await d.undo();throw error;}';
    const [cloudDocumentId,cloudName,id,embeddedAssets]=await ScriptExecutor.executeViaUXP(code);
    const info={success:true,cloudDocumentId,cloudName};
    if (action==='open') info.documentId=id;
    else info.embeddedAssets=embeddedAssets;
    return formatResponse(info,action==='open'?'Open Cloud Document':'Save Document to Cloud');
}
