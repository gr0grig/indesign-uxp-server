import {Client} from "@modelcontextprotocol/sdk/client/index.js";
import {StdioClientTransport} from "@modelcontextprotocol/sdk/client/stdio.js";
import fs from "node:fs";
import path from "node:path";
const client=new Client({name:"spread-check",version:"1"});
try {
 await client.connect(new StdioClientTransport({command:process.execPath,args:[path.resolve(import.meta.dirname,"../launch.mjs")]}));
 const tools=await client.listTools();
 console.log("MCP tools:",tools.tools.length);
 const code=fs.readFileSync(process.argv[2],"utf8");
 const res=await client.callTool({name:"execute_indesign_code",arguments:{code,dangerousConfirmation:"I understand this executes arbitrary InDesign code"}});
 console.log(res.content[0].text);
} finally {await client.close()}
