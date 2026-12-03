/**
 * Style management handlers
 */
import { ScriptExecutor } from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';
import {rgbToCmyk} from '../utils/colorUtils.js';
import {createTextStyle,applyTextStyle,listTextStyles} from './textStyles.js';

export class StyleHandlers {
    static createParagraphStyle(args) { return createTextStyle(args,true); }
    static createCharacterStyle(args) { return createTextStyle(args,false); }
    static applyParagraphStyle(args) { return applyTextStyle(args,true); }
    static applyCharacterStyle(args) { return applyTextStyle(args,false); }
    static listStyles = listTextStyles;

    static async createColorSwatch({name,colorType='PROCESS',colorSpace='CMYK',colorValue,red,green,blue}) {
        if (typeof name !== 'string' || !name.trim()) throw Error('Provide a swatch name');
        if (!['PROCESS','SPOT'].includes(colorType) || !['CMYK','RGB'].includes(colorSpace)) throw Error('Unsupported color model or space');
        const rgb = [red,green,blue];
        const max = colorSpace === 'CMYK' ? 100 : 255;
        const valid = (values,count,limit) => Array.isArray(values) && values.length===count &&
            values.every(value=>Number.isFinite(value) && value>=0 && value<=limit);
        let channels = colorValue;
        if (channels === undefined) {
            if (!valid(rgb,3,255)) throw Error('Provide RGB values from 0 to 255 or an explicit colorValue');
            channels = colorSpace === 'RGB' ? rgb : Object.values(rgbToCmyk(red,green,blue));
        }
        if (!valid(channels,colorSpace==='CMYK'?4:3,max)) throw Error('Invalid channel count or values for '+colorSpace);
        const result = await ScriptExecutor.executeViaUXP(`
            if (!app.documents.length) throw Error('No document open');
            const I = require('indesign');
            const color = app.activeDocument.colors.add({name:${JSON.stringify(name)}, model:I.ColorModel.${colorType},
                space:I.ColorSpace.${colorSpace}, colorValue:${JSON.stringify(channels)}});
            return {success:true,id:color.id,name:color.name,model:String(color.model),space:String(color.space),
                ${colorSpace.toLowerCase()}:color.colorValue};
        `);
        if (!colorValue) result.sourceRgb = rgb;
        return formatResponse(result,'Create Color Swatch');
    }

    static async listColorSwatches() {
        const result = await ScriptExecutor.executeViaUXP(`
            if (!app.documents.length) throw Error('No document open');
            const swatches = app.activeDocument.swatches.everyItem().getElements().map(swatch=>{
                const entry = {id:swatch.id,name:swatch.name,kind:swatch.constructor.name};
                if (swatch.space != null && swatch.colorValue != null) {
                    entry.space = String(swatch.space);
                    entry.model = String(swatch.model);
                    entry[entry.space.toLowerCase()] = swatch.colorValue;
                }
                return entry;
            });
            return {success:true,swatches};
        `);
        return formatResponse(result,'List Color Swatches');
    }

    static async applyColor({colorName,colorType='FILL',pageIndex=0,objectIndex,itemId,targetType,frameIndex=0}) {
        if (!['FILL','STROKE'].includes(colorType)) throw Error('Choose FILL or STROKE');
        for (const index of [pageIndex,objectIndex,itemId,frameIndex]) {
            if (index!==undefined && (!Number.isInteger(index) || index<0)) throw Error('Invalid page item selector');
        }
        const types = {text:'textFrames',rectangle:'rectangles',polygon:'polygons',ellipse:'ovals'};
        if (targetType!==undefined && !Object.hasOwn(types,targetType)) throw Error('Invalid target type');
        const useTyped = itemId===undefined && objectIndex===undefined;
        const selector = itemId!==undefined ? 'page.allPageItems.find(x=>x.id==='+itemId+')' :
            useTyped ? 'page.'+types[targetType??'text']+'.item('+frameIndex+')' : 'page.pageItems.item('+objectIndex+')';
        const result = await ScriptExecutor.executeViaUXP(`
            if (!app.documents.length) throw Error('No document open');
            const doc = app.activeDocument;
            const page = doc.pages.item(${pageIndex});
            if (!page.isValid) throw Error('Page index out of range');
            const item = ${selector};
            if (!item?.isValid) throw Error('Page item not found');
            const swatch = doc.swatches.itemByName(${JSON.stringify(colorName)});
            if (!swatch.isValid) throw Error('Swatch not found: '+${JSON.stringify(colorName)});
            const target = ${useTyped && (targetType??'text')==='text' ? 'item.texts.item(0)' : 'item'};
            target.${colorType==='FILL'?'fillColor':'strokeColor'} = swatch;
            return {success:true,itemId:item.id,colorName:swatch.name,swatchId:swatch.id,colorType:${JSON.stringify(colorType)},
                frameIndex:${frameIndex},targetType:${JSON.stringify(targetType??(useTyped?'text':'object'))}};
        `);
        return formatResponse(result,'Apply Color');
    }
}
