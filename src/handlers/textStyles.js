import {ScriptExecutor} from '../core/scriptExecutor.js';
import {resolveSwatch} from '../utils/colorUtils.js';
import {formatResponse} from '../utils/stringUtils.js';

function createNative(options,paragraph) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    const I = require('indesign');
    const {name,fontSize=12,textColor='Black',fontFamily='Arial\tRegular'} = options;
    let font = app.fonts.itemByName(fontFamily.replace(/\\t/g,'\t'));
    if (!font.isValid || String(font.status)!=='INSTALLED') throw Error('Font not installed: '+fontFamily);
    if (!paragraph && (options.bold || options.italic)) {
        const face = options.bold && options.italic ? 'Bold Italic' : options.bold ? 'Bold' : 'Italic';
        font = app.fonts.itemByName(font.fontFamily+'\t'+face);
        if (!font.isValid || String(font.status)!=='INSTALLED') throw Error('Font face unavailable: '+face);
    }
    const swatches = [];
    let style;
    try {
        const fill = resolveSwatch(doc,textColor,swatches);
        if (!fill) throw Error('Swatch not found: '+textColor);
        const props = {name,appliedFont:font,fontStyle:font.fontStyleName,pointSize:fontSize+' pt',fillColor:fill};
        if (paragraph) {
            const alignment = options.alignment ?? 'LEFT_ALIGN';
            props.justification = I.Justification[alignment==='JUSTIFY'?'FULLY_JUSTIFIED':alignment];
            if (props.justification===undefined) throw Error('Unknown alignment: '+alignment);
            for (const key of ['spaceBefore','spaceAfter','firstLineIndent','leading']) {
                if (options[key]!==undefined) props[key] = options[key]+' pt';
            }
            for (const key of ['keepWithNext','hyphenation','alignToBaseline']) {
                if (options[key]!==undefined) props[key] = options[key];
            }
            if (options.keepFirstLines!==undefined || options.keepLastLines!==undefined) {
                props.keepLinesTogether = true;
                props.keepAllLinesTogether = false;
                for (const key of ['keepFirstLines','keepLastLines']) if (options[key]!==undefined) props[key]=options[key];
            }
            style = doc.paragraphStyles.add({name});
        } else {
            props.underline = options.underline ?? false;
            if (props.underline) Object.assign(props,{underlineOffset:'1 pt',underlineWeight:'1 pt'});
            style = doc.characterStyles.add({name});
        }
        style.properties = props;
        return {success:true,id:style.id,name:style.name,size:style.pointSize,font:style.appliedFont.name,fontStyle:style.fontStyle};
    } catch (error) {
        if (style?.isValid) style.remove();
        for (const swatch of swatches) if (swatch.isValid) swatch.remove();
        throw error;
    }
}

export async function createTextStyle(args,paragraph) {
    if (typeof args.name!=='string' || !args.name.trim()) throw Error('Provide a style name');
    if (args.fontSize!==undefined && !(args.fontSize>=0.1 && args.fontSize<=1296)) throw Error('Invalid font size');
    const code = resolveSwatch.toString()+'\nreturn ('+createNative.toString()+')('+JSON.stringify(args)+','+paragraph+')';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),paragraph?'Create Paragraph Style':'Create Character Style');
}

function applyNative(options,paragraph) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    const {pageIndex=0,frameIndex=0,startIndex=0,endIndex=-1,styleName,styleId} = options;
    const page = doc.pages.item(pageIndex);
    if (!page.isValid) throw Error('Page index out of range');
    const frame = page.textFrames.item(frameIndex);
    if (!frame.isValid) throw Error('Frame index out of range');
    const styles = paragraph ? doc.allParagraphStyles : doc.allCharacterStyles;
    const matches = styles.filter(s=>styleId===undefined?s.name===styleName:s.id===styleId);
    if (matches.length!==1) throw Error('Missing or ambiguous style: '+(styleName??styleId));
    const text = frame.parentStory.textContainers.length===1 ? frame.parentStory : frame;
    let target;
    if (paragraph && options.paragraphIndex!==undefined) {
        target = text.paragraphs.item(options.paragraphIndex);
        if (!target.isValid) throw Error('Paragraph index out of range');
    } else if (startIndex===0 && endIndex===-1) {
        target = text.characters.length ? text.texts.item(0) : text.insertionPoints.item(0);
    } else {
        const last = endIndex===-1 ? text.characters.length-1 : endIndex;
        if (last<startIndex || last>=text.characters.length) throw Error('Character range outside frame');
        target = text.characters.itemByRange(startIndex,last);
    }
    if (paragraph) target.appliedParagraphStyle = matches[0];
    else target.appliedCharacterStyle = matches[0];
    return {success:true,frameId:frame.id,styleId:matches[0].id,styleName:matches[0].name};
}

export async function applyTextStyle(options,paragraph) {
    for (const key of ['pageIndex','frameIndex','paragraphIndex','startIndex','endIndex']) {
        const v=options[key];
        if (v!==undefined && (!Number.isInteger(v) || v<(key==='endIndex'?-1:0))) throw Error('Invalid '+key);
    }
    const code = 'return ('+applyNative.toString()+')('+JSON.stringify(options)+','+paragraph+')';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),paragraph?'Apply Paragraph Style':'Apply Character Style');
}

function inspectNative(styleType) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = app.activeDocument;
    const unit = app.scriptPreferences.measurementUnit;
    try {
        app.scriptPreferences.measurementUnit = require('indesign').MeasurementUnits.POINTS;
        function info(s) {
            return {id:s.id,name:s.name,font:s.appliedFont?.name ?? '[Not set]',size:typeof s.pointSize==='number'?s.pointSize:null,
                fontStyle:typeof s.fontStyle==='string'?s.fontStyle:null,color:s.fillColor?.name ?? null};
        }
        const result = {success:true,styleType};
        if (styleType!=='CHARACTER') result.paragraphStyles = doc.allParagraphStyles.map(s=>({...info(s),
            alignment:String(s.justification),spaceBefore:s.spaceBefore,spaceAfter:s.spaceAfter,
            firstLineIndent:s.firstLineIndent,leading:typeof s.leading==='number'?s.leading:String(s.leading),
            hyphenation:s.hyphenation,alignToBaseline:s.alignToBaseline,keepWithNext:s.keepWithNext,
            keepLinesTogether:s.keepLinesTogether,keepFirstLines:s.keepFirstLines,keepLastLines:s.keepLastLines}));
        if (styleType!=='PARAGRAPH') result.characterStyles = doc.allCharacterStyles.map(info);
        return result;
    } finally {app.scriptPreferences.measurementUnit=unit;}
}

export async function listTextStyles({styleType='ALL'}={}) {
    if (!['ALL','PARAGRAPH','CHARACTER'].includes(styleType)) throw Error('Unknown style type');
    return formatResponse(await ScriptExecutor.executeViaUXP('return ('+inspectNative.toString()+')('+JSON.stringify(styleType)+')'),'List Styles');
}
