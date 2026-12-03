const HEX_PATTERN = /^#([0-9a-fA-F]{6})$/;

/**
 * Converts a hex color string to CMYK percentages (0-100, rounded).
 * @param {string} hex - e.g. "#ff7f00"
 * @returns {{cyan: number, magenta: number, yellow: number, black: number}}
 */
export function hexToCmyk(hex) {
    const match = HEX_PATTERN.exec(hex);
    if (!match) throw new Error(`Invalid hex color: ${hex}`);
    return rgbToCmyk(...match[1].match(/../g).map(channel=>parseInt(channel,16)));
}

export function rgbToCmyk(red, green, blue) {
    const [r,g,b] = [red,green,blue].map(channel=>channel/255);

    const max = Math.max(r, g, b);
    const k = 1 - max;
    const c = max === 0 ? 0 : (max - r) / max;
    const m = max === 0 ? 0 : (max - g) / max;
    const y = max === 0 ? 0 : (max - b) / max;

    return {
        cyan: Math.round(c * 100),
        magenta: Math.round(m * 100),
        yellow: Math.round(y * 100),
        black: Math.round(k * 100)
    };
}

// Runs in the InDesign UXP context. Retain the document's existing swatches by name.
export function resolveSwatch(doc, value, created) {
    if (!value) return null;
    const hex = /^#([0-9a-f]{6})$/i.exec(value);
    const name = hex ? 'Hex ' + hex[1].toUpperCase() : value;
    let swatch = doc.swatches.itemByName(name);
    if (swatch.isValid) return swatch;
    if (!hex) {
        swatch = doc.swatches.itemByName(name.replace(/^\[(.*)\]$/, '$1'));
        return swatch.isValid ? swatch : null;
    }
    const {ColorModel,ColorSpace} = require('indesign');
    const rgb = hex[1].match(/../g).map(channel => parseInt(channel,16));
    swatch = doc.colors.add({name, model:ColorModel.PROCESS, space:ColorSpace.RGB, colorValue:rgb});
    if (created) created.push(swatch);
    return swatch;
}

export function colorResolverSnippet(varName, colorValue) {
    return `const ${varName} = (${resolveSwatch.toString()})(doc, ${JSON.stringify(colorValue)});`;
}
