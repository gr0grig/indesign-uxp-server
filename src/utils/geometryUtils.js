/**
 * Geometry/unit conversion helpers.
 *
 * geometricBounds values are interpreted by InDesign in the document's
 * CURRENT viewPreferences measurement unit (whatever the user's install is
 * set to, e.g. inches), not a fixed unit. All MCP position/size args are
 * documented as millimeters, so callers must convert mm -> points and pin
 * the units to points for the duration of the assignment, mirroring the
 * pattern documentHandlers.js already uses for page/margin setup.
 */

export const MM_TO_PT = 72 / 25.4;

export function mmToPt(mm) {
    return Math.round(mm * MM_TO_PT * 100) / 100;
}

/**
 * Wrap a code snippet that sets geometricBounds (or otherwise depends on
 * unambiguous point values) so it runs with the document's measurement
 * units temporarily forced to points, then restored. `doc` must already be
 * in scope where this snippet is inlined.
 */
export function withPointsUnitsSnippet(bodyCode) {
    return `
                const savedUnit = app.scriptPreferences.measurementUnit;
                try {
                    app.scriptPreferences.measurementUnit = require('indesign').MeasurementUnits.POINTS;
                    ${bodyCode}
                } finally {
                    app.scriptPreferences.measurementUnit = savedUnit;
                }
    `;
}

// Both page.bounds and item.geometricBounds use the current ruler origin.
export function pageBoundsSnippet(top, left, bottom, right) {
    return `[page.bounds[0] + ${top}, page.bounds[1] + ${left},
             page.bounds[0] + ${bottom}, page.bounds[1] + ${right}]`;
}
