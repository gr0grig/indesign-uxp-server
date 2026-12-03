import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

export const gridFields = {
        documentGrid:['documentGridShown'], baselineGrid:['baselineGridShown'],
        documentGridColor:['gridColor'], baselineGridColor:['baselineColor'],
        documentGridIncrement:['horizontalGridlineDivision','verticalGridlineDivision'],
        documentGridSubdivision:['horizontalGridSubdivision','verticalGridSubdivision'],
        horizontalGridlineDivision:['horizontalGridlineDivision'], verticalGridlineDivision:['verticalGridlineDivision'],
        horizontalGridSubdivision:['horizontalGridSubdivision'], verticalGridSubdivision:['verticalGridSubdivision'],
        baselineGridIncrement:['baselineDivision'], baselineGridOffset:['baselineStart'],
        baselineGridViewThreshold:['baselineViewThreshold'], snapToDocumentGrid:['documentGridSnapto']
    };

function documentGrid(args,mapping) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    const prefs = doc.gridPreferences;
    const {UIColors} = require('indesign');
    function color(value) {
        const input = String(value).trim();
        if (/^\d+\s*,\s*\d+\s*,\s*\d+$/.test(input)) {
            const rgb = input.split(',').map(Number);
            if(rgb.every(v=>v<=255)) return rgb;
        }
        const named = UIColors[input.toUpperCase().replace(/ /g,'_')];
        if (named == null) throw Error('Unknown grid color: '+input);
        return named;
    }
    const changes = new Map();
    for(const [key,value] of Object.entries(args)) {
        if (!Object.prototype.hasOwnProperty.call(mapping,key)) throw Error('Unsupported InDesign grid preference: '+key);
        for (const prop of mapping[key]) {
            if(changes.has(prop)) throw Error('Overlapping settings for '+prop);
            changes.set(prop,key.endsWith('Color') ? color(value) : value);
        }
    }
    const previous=[];
    try {
        for(const [key,value] of changes) {
            previous.push([key,prefs[key]]);
            prefs[key]=value;
        }
        const h=prefs.horizontalGridlineDivision, v=prefs.verticalGridlineDivision;
        const hs=prefs.horizontalGridSubdivision, vs=prefs.verticalGridSubdivision;
        const displayColor=c=>Array.isArray(c)?c:String(c);
        return {success:true,grid:{documentGrid:prefs.documentGridShown,snapToDocumentGrid:prefs.documentGridSnapto,
            documentGridColor:displayColor(prefs.gridColor),horizontalGridlineDivision:h,verticalGridlineDivision:v,
            horizontalGridSubdivision:hs,verticalGridSubdivision:vs,documentGridIncrement:h===v?h:null,
            documentGridSubdivision:hs===vs?hs:null},
            baselineGrid:{baselineGrid:prefs.baselineGridShown,baselineGridColor:displayColor(prefs.baselineColor),
            baselineGridIncrement:prefs.baselineDivision,baselineGridOffset:prefs.baselineStart,baselineGridViewThreshold:prefs.baselineViewThreshold}};
    } catch(error) {
        for(const [key,value] of previous.reverse()) prefs[key]=value;
        throw error;
    }
}

export async function gridSettings(args,operation) {
    const code='return ('+documentGrid.toString()+')('+JSON.stringify(args)+','+JSON.stringify(gridFields)+')';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),operation);
}
