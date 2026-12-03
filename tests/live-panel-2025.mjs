import assert from 'node:assert/strict';
import {readFile} from 'node:fs/promises';
import {createRequire} from 'node:module';
import {resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

const {WebSocketServer} = createRequire(new URL('../bridge/package.json',import.meta.url))('ws');
const source = await readFile(new URL('../plugin/panelConnection.js',import.meta.url),'utf8');
const server = new WebSocketServer({host:'127.0.0.1',port:0});
await new Promise(ready => server.once('listening',ready));
let connections = 0;
server.on('connection', socket => {
    connections++;
    if (connections === 1) setTimeout(() => socket.close(), 250);
    else setTimeout(() => socket.send('proof'), 100);
});
const client = new Client({name:'panel-check',version:'1'});
try {
    await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
    const code = `
        const module = { exports: {} };
        ${source}
        let view, socket, received = false;
        const states = [];
        const panel = module.exports.createPanelConnection(
            () => {socket = new WebSocket('ws://127.0.0.1:${server.address().port}'); return socket;},
            (ws,event) => {received = event.data === 'proof';},
            text => {if(view) view.textContent = text; states.push(text);}
        );
        try {
            panel.show();
            view = document.createElement('sp-body');
            panel.show();
            for(let i=0; i<60 && !received; i++) await new Promise(resolve=>setTimeout(resolve,150));
            const replacement = document.createElement('sp-body');
            view = replacement;
            panel.show();
            return {received,states,display:view.textContent,installedStatus:document.getElementById('status')?.textContent};
        } finally {
            if(socket) { socket.onclose=()=>{}; socket.close(); }
        }
    `;
    const reply = await client.callTool({name:'execute_indesign_code',arguments:{code,dangerousConfirmation:'I understand this executes arbitrary InDesign code'}});
    assert(!reply.isError,reply.content[0].text);
    const result = JSON.parse(reply.content[0].text).result;
    assert(result.received, JSON.stringify(result));
    assert.equal(connections,2);
    assert(result.states.some(text=>text.includes('потеряна')));
    assert.equal(result.display,'MCP подключён');
    assert.equal(result.installedStatus,'MCP подключён','Installed panel must show its live connection status');
    console.log('Verified initial connection, interruption, automatic reconnect, message delivery and panel remount in InDesign.');
} finally {
    await client.close();
    for (const socket of server.clients) socket.terminate();
    await new Promise(done=>server.close(done));
}
