import assert from 'node:assert/strict';
import {resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const client = new Client({name:'preflight-test', version:'1'});
await client.connect(new StdioClientTransport({command:process.execPath, args:[resolve('../launch.mjs')]}));
const request = (name, args) => client.callTool({name, arguments:args});
async function call(name, args) {
    const reply = await request(name, args);
    assert(!reply.isError, reply.content[0].text);
    return JSON.parse(reply.content[0].text).result;
}
const js = code => call('execute_indesign_code', {code, dangerousConfirmation:'I understand this executes arbitrary InDesign code'});
let id;
try {
    id = await js('return app.documents.add().id');
    const count = await js('return app.preflightProcesses.length');
    const clean = await call('preflight_document', {});
    assert.equal(clean.isValid, true);
    await js("const f=app.activeDocument.pages.item(0).textFrames.add({geometricBounds:[0,0,10,10]}); f.contents='Text '.repeat(200); return true");
    const broken = await call('preflight_document', {profile:clean.profile});
    assert.equal(broken.isValid, false);
    assert(broken.findings.some(f => f.page === '1' && /overset/i.test(f.problem)));
    const overflows = await js("const s=app.activeDocument.pages.item(0).textFrames.item(0).parentStory; s.contents='OK'; s.recompose(); return s.overflows");
    assert.equal(overflows, false);
    const repaired = await call('preflight_document', {includeWarnings:false});
    assert.equal(repaired.isValid, true, JSON.stringify(repaired));
    assert.deepEqual(repaired.findings, []);
    assert(!('warnings' in repaired));
    const unknown = await request('preflight_document', {profile:'unknown-preflight-test-profile'});
    assert(unknown.isError);
    assert.match(unknown.content[0].text, /Unknown preflight profile/);
    assert.equal(await js('return app.preflightProcesses.length'), count);
    console.log('Verified clean, overset on page 1, repaired, unknown profile, and process cleanup.');
} finally {
    try {
        if (id) await js('await app.documents.itemByID('+id+').close(require("indesign").SaveOptions.NO);return true');
    } finally { await client.close(); }
}
