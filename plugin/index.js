const { app } = require("indesign");
const { entrypoints } = require("uxp");

const { createPanelConnection } = require("./panelConnection.js");

function serializeResult(value) {
  if (value === null || value === undefined) return null;
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  if (Array.isArray(value)) return value.map(serializeResult);
  if (typeof value === 'object') {
    try {
      return JSON.parse(JSON.stringify(value));
    } catch (e) {
      return String(value);
    }
  }
  return String(value);
}

// Whitelist: only 'indesign' and 'uxp' modules are allowed inside execute calls.
// Passing raw require into new Function() would otherwise expose the full module system.
const ALLOWED_MODULES = new Set(['indesign', 'uxp']);
function sandboxedRequire(moduleName) {
  if (!ALLOWED_MODULES.has(moduleName)) {
    throw new Error(`require('${moduleName}') is not allowed inside execute calls`);
  }
  return require(moduleName);
}

async function handleExecute(ws, msg) {
  let timerId;
  try {
    // Pass sandboxedRequire so code inside new Function() can call require('indesign') etc.
    // new Function() runs in global scope and loses UXP's module-scoped require.
    const fn = new Function('app', 'require', `return (async () => { ${msg.code} })()`);
    const result = await Promise.race([
      fn(app, sandboxedRequire).finally(() => clearTimeout(timerId)),
      new Promise((_, reject) => {
        timerId = setTimeout(() => reject(new Error('Execution timed out in plugin (25s)')), 25000);
      }),
    ]);
    ws.send(JSON.stringify({ type: 'result', id: msg.id, result: serializeResult(result) }));
  } catch (e) {
    clearTimeout(timerId);
    ws.send(JSON.stringify({ type: 'error', id: msg.id, error: e.message || String(e) }));
  }
}

async function receiveMessage(ws, event) {
  let msg;
  try {
    msg = JSON.parse(event.data);
  } catch (e) {
    console.error("[Plugin] Invalid JSON:", event.data);
    return;
  }

  console.log("[Plugin] Received:", event.data.slice(0, 200));

  if (msg.type === 'ping') {
    ws.send(JSON.stringify({ type: 'pong', id: msg.id }));
  } else if (msg.type === 'execute') {
    handleExecute(ws, msg);
  }
}

const panel = createPanelConnection(
  () => new WebSocket("ws://127.0.0.1:3001"),
  receiveMessage,
  text => {
    const status = document.getElementById("status");
    if (status && status.textContent !== text) status.textContent = text;
  }
);

document.addEventListener("DOMContentLoaded", panel.render);
entrypoints.setup({ panels: { mainPanel: { show: panel.show } } });
