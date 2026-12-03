import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';
import {resolve} from 'node:path';
const c=new Client({name:'read-audit',version:'1'});
await c.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
try {
const {tools}=await c.listTools();
for(const tool of tools.filter(t=>/^(get_|list_|view_document|validate_document)/.test(t.name))){
 const params={pageIndex:0,itemIndex:0,spreadIndex:0};
 const required=tool.inputSchema.required??[];
 if(required.some(key=>!(key in params))) continue;
 const args=Object.fromEntries(required.map(key=>[key,params[key]]));
 const r=await c.callTool({name:tool.name,arguments:args});
 console.log(tool.name,r.isError?'ERROR':'OK',r.content[0].text.replace(/\s+/g,' ').slice(0,200));
}
}finally{await c.close()}
