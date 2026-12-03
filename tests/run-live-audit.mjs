// Run from the repository root. Tests share one live InDesign and must run serially.
import {spawnSync} from 'node:child_process';
import {appendFileSync,mkdtempSync,readdirSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {Client} from '@modelcontextprotocol/sdk/client/index.js';
import {StdioClientTransport} from '@modelcontextprotocol/sdk/client/stdio.js';

if (process.env.INDESIGN_TEST_CALL_LOG) {
    const callTool=Client.prototype.callTool;
    Client.prototype.callTool=async function(request,...options) {
        const response=await callTool.call(this,request,...options);
        if (!response.isError) appendFileSync(process.env.INDESIGN_TEST_CALL_LOG,request.name+'\n');
        return response;
    };
} else {
    const client=new Client({name:'live-coverage',version:'1'});
    let names;
    try {
        await client.connect(new StdioClientTransport({command:process.execPath,args:[resolve('../launch.mjs')]}));
        names=(await client.listTools()).tools.map(t=>t.name);
    } finally {await client.close();}
    const suites=readdirSync('tests').filter(f=>/^live-.*-2025\.mjs$/.test(f)).sort();
    const dir=mkdtempSync(join(tmpdir(),'indesign-coverage-')),covered=new Set(),failed=[];
    try {
        for(const file of suites) {
            const log=join(dir,file+'.log');
            const run=spawnSync(process.execPath,['--import',import.meta.url,join('tests',file)],{
                stdio:'inherit',env:{...process.env,INDESIGN_TEST_CALL_LOG:log}});
            if (run.status!==0) {failed.push(file);continue;}
            for(const name of readFileSync(log,'utf8').trim().split('\n'))covered.add(name);
        }
        const unverified=names.filter(name=>!covered.has(name));
        console.log(JSON.stringify({suites:suites.length,failed,registered:names.length,successfulTools:names.length-unverified.length,unverified}));
        if (failed.length) process.exitCode=1;
    } finally {rmSync(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
