import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function documentLayout(args) {
    if(!app.documents.length) throw Error('Open a document first');
    const doc=app.activeDocument.adjustLayoutPreferences;
    const align=app.alignDistributePreferences;
    const guides=app.smartGuidePreferences;
    const bindings={
        adjustLayout:[doc,'enableAdjustLayout'],adjustLayoutMargins:[doc,'enableAutoAdjustMargins'],
        allowLockedObjectsToAdjust:[doc,'allowLockedObjectsToAdjust'],
        allowFontSizeAndLeadingAdjustment:[doc,'allowFontSizeAndLeadingAdjustment'],
        imposeFontSizeRestriction:[doc,'imposeFontSizeRestriction'],
        minimumFontSize:[doc,'minimumFontSize'],maximumFontSize:[doc,'maximumFontSize'],
        alignDistributeBounds:[align,'alignDistributeBounds'],
        distributeSpaceAbsolute:[align,'distributeSpaceAbsolute'],
        distributeSpaceAbsoluteMeasurement:[align,'distributeSpaceAbsoluteMeasurement'],
        smartGuidePreferences:[guides,'enabled']
    };
    const previous=[];
    try {
        for(const [key,input] of Object.entries(args)) {
            if(!Object.prototype.hasOwnProperty.call(bindings,key)) throw Error('Unsupported InDesign layout setting: '+key);
            const [owner,prop]=bindings[key];
            let value=input;
            if(key==='alignDistributeBounds') {
                const aliases={ALIGN_TO_SELECTION:'ITEM_BOUNDS',ALIGN_TO_PAGE:'PAGE_BOUNDS',ALIGN_TO_MARGINS:'MARGIN_BOUNDS'};
                value=require('indesign').AlignDistributeBounds[aliases[input]??input];
                if(value==null) throw Error('Invalid alignment bounds: '+input);
            }
            previous.push([owner,prop,owner[prop]]);
            owner[prop]=value;
        }
        return {success:true,adjustLayout:{adjustLayout:doc.enableAdjustLayout,adjustLayoutMargins:doc.enableAutoAdjustMargins,
            allowLockedObjectsToAdjust:doc.allowLockedObjectsToAdjust,allowFontSizeAndLeadingAdjustment:doc.allowFontSizeAndLeadingAdjustment,
            imposeFontSizeRestriction:doc.imposeFontSizeRestriction,minimumFontSize:doc.minimumFontSize,maximumFontSize:doc.maximumFontSize},
            alignDistribute:{alignDistributeBounds:String(align.alignDistributeBounds),distributeSpaceAbsolute:align.distributeSpaceAbsolute,
            distributeSpaceAbsoluteMeasurement:align.distributeSpaceAbsoluteMeasurement},
            smartGuides:{smartGuidePreferences:guides.enabled}};
    } catch(error) {
        for(const [owner,prop,value] of previous.reverse()) owner[prop]=value;
        throw error;
    }
}
export async function layoutPreferences(args,operation) {
    const code='return ('+documentLayout.toString()+')('+JSON.stringify(args)+')';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),operation);
}
