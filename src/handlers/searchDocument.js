import {randomUUID} from 'node:crypto';
import {ScriptExecutor} from '../core/scriptExecutor.js';

export async function search({searchText, replaceText, caseSensitive=false, wholeWord=false, useRegex=false}, queryName, returnMatches=false, scope) {
    if (!app.documents.length) throw Error('Open a document first');
    if (!searchText) throw Error('Provide a nonempty search string');
    const doc = app.activeDocument;
    const {SearchModes, NothingEnum} = require('indesign');
    const mode = useRegex ? SearchModes.GREP_SEARCH : SearchModes.TEXT_SEARCH;
    const find = useRegex ? 'findGrepPreferences' : 'findTextPreferences';
    const change = useRegex ? 'changeGrepPreferences' : 'changeTextPreferences';
    const options = useRegex ? app.findChangeGrepOptions : app.findChangeTextOptions;
    const replacing = replaceText !== undefined;
    const changes = {includeMasterPages:true, includeHiddenLayers:true,
        includeLockedLayersForFind:!replacing, includeLockedStoriesForFind:!replacing};
    if (!useRegex) Object.assign(changes, {caseSensitive, wholeWord});
    const oldOptions = {};
    for (const key of Object.keys(changes)) oldOptions[key] = options[key];

    // InDesign's native saved query captures font, style and nested search settings.
    await app.saveFindChangeQuery(queryName, mode);
    try {
        app[find] = NothingEnum.NOTHING;
        app[change] = NothingEnum.NOTHING;
        options.properties = changes;
        let expression = searchText;
        if (useRegex) {
            if (wholeWord) expression = '(?<!\\w)(?:' + expression + ')(?!\\w)';
            if (!caseSensitive) expression = '(?i)' + expression;
        }
        app[find].findWhat = expression;
        if (replacing) app[change].changeTo = replaceText;
        const method = replacing ? (useRegex ? 'changeGrep' : 'changeText') : (useRegex ? 'findGrep' : 'findText');
        const found = await (scope || doc)[method]();
        if (returnMatches) return found;
        return {success:true, action:replacing ? 'replace' : 'find', count:found.length, searchText};
    } finally {
        await app.loadFindChangeQuery(queryName, mode);
        options.properties = oldOptions;
        await app.deleteFindChangeQuery(queryName, mode);
    }
}

export function searchDocument(args) {
    const name = 'InDesignMCP-' + randomUUID();
    return ScriptExecutor.executeViaUXP('return (' + search.toString() + ')(' + JSON.stringify(args) + ',' + JSON.stringify(name) + ')');
}
