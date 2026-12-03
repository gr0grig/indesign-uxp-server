import {createHash} from 'node:crypto';
import {createReadStream} from 'node:fs';
import {tmpdir} from 'node:os';
import {mkdir,mkdtemp,open,readFile,rename,rm,stat,writeFile} from 'node:fs/promises';
import {basename,dirname,extname,join,relative,resolve,sep} from 'node:path';
import {nativeBookAction} from './bookSession.js';
import {listFiles,publish} from './packageDocument.js';
import {formatResponse} from '../utils/stringUtils.js';

export async function checkSignature(file,format) {
    const fd=await open(file,'r');
    try {
        const header=Buffer.alloc(64);
        await fd.read(header,0,header.length,0);
        const valid=format==='EPUB' ? header.readUInt32LE(0)===0x04034b50 && header.includes('application/epub+zip') :
            format==='PS' ? header.includes('%!PS-Adobe-') : header.subarray(0,5).toString()==='%PDF-';
        if (!valid) throw Error('InDesign did not write a valid '+format+' file');
    } finally {await fd.close();}
}

async function treeHash(root) {
    const hash=createHash('sha256');
    for (const name of (await listFiles(root)).sort()) {
        const file=join(root,name);
        hash.update(JSON.stringify([name,(await stat(file)).size]));
        for await (const data of createReadStream(file)) hash.update(data);
    }
    return hash.digest('hex');
}

function escapeHtml(text) {
    return text.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;');
}

async function publishHtml(options,chapters,outputPath) {
    for (let i=0;i<chapters.length;i++) {
        const html=await readFile(join(options.output,'chapter-'+(i+1)+'.html'),'utf8');
        if (!/<html[\s>]/i.test(html)) throw Error('Invalid chapter HTML: '+chapters[i]);
    }
    const digest=await treeHash(options.output);
    const assetsName=basename(outputPath,extname(outputPath))+'-chapters-'+digest.slice(0,16);
    const assets=join(dirname(outputPath),assetsName);
    const title=escapeHtml(basename(options.bookPath,extname(options.bookPath)));
    const links=chapters.map((name,i)=>`<li><a href="${escapeHtml(encodeURIComponent(assetsName))}/chapter-${i+1}.html">${escapeHtml(basename(name,extname(name)))}</a></li>`);
    const index=join(options.work,'index.html');
    await writeFile(index,'<!doctype html>\n<meta charset="utf-8">\n<title>'+title+'</title>\n<h1>'+title+'</h1>\n<nav><ol>\n'+links.join('\n')+'\n</ol></nav>\n');
    try {await rename(options.output,assets);}
    catch(error) {
        if (!['EEXIST','ENOTEMPTY','EPERM'].includes(error.code) || await treeHash(assets)!==digest) throw error;
    }
    await rename(index,outputPath);
    return {assets};
}

export async function bookOutput(action,args) {
    const bookPath=resolve(args.bookPath);
    const outputPath=action==='print' && args.outputPath===undefined ? null : resolve(args.outputPath);
    if (extname(bookPath).toLowerCase()!=='.indb') throw Error('Provide an INDB book path');
    const format=args.format??'PDF';
    const suffix=outputPath ? extname(outputPath).toLowerCase() : '';
    if (action==='print' && outputPath && (suffix!=='.ps' || args.printDialog===true)) {
        throw Error('PostScript output requires a .ps file and unattended file printing');
    }
    if (action==='export' && !({PDF:['.pdf'],EPUB:['.epub'],HTML:['.html','.htm']}[format]?.includes(suffix))) throw Error('Output extension must match the book export format');
    const parent=outputPath ? dirname(outputPath) : tmpdir();
    await mkdir(parent,{recursive:true});
    const work=await mkdtemp(join(parent,'.indesign-book-'));
    try {
        const output=outputPath ? join(work,action==='package'?'package':format==='HTML'?'chapters':'book'+suffix) : null;
        const options={copyingFonts:true,copyingLinkedGraphics:true,copyingProfiles:true,updatingGraphics:true,
            includingHiddenLayers:false,ignorePreflightErrors:false,creatingReport:true,includeIdml:false,includePdf:false,
            printerPreset:'DEFAULT_VALUE',printDialog:!outputPath,...args,bookPath,work,format,output};
        if (action==='export' && format==='HTML') await mkdir(output);
        const chapters=await nativeBookAction(action,options);
        const details={outputPath,chapters};
        if (action==='print') {
            if (outputPath) {
                await checkSignature(output,'PS');
                await rename(output,outputPath);
            }
            return {...formatResponse(outputPath?'PostScript file written':options.printDialog?'Print dialog finished':'Print command completed','Print Book'),details};
        } else if (action==='package') {
            const files=await listFiles(output);
            const book=files.find(f=>extname(f).toLowerCase()==='.indb');
            if (!book) throw Error('The package contains no INDB');
            const [, , contents]=await nativeBookAction('info',{bookPath:join(output,book)});
            const packagedChapters=contents.map(c=>relative(output,c[2]));
            if (contents.length!==chapters.length || new Set(packagedChapters).size!==chapters.length ||
                packagedChapters.some(name=>!files.includes(name))) {
                throw Error('The packaged book does not contain local copies of all chapters');
            }
            if (options.includeIdml && packagedChapters.some(name=>!files.includes(name.replace(/\.indd$/i,'.idml')))) {
                throw Error('InDesign omitted a requested chapter IDML');
            }
            if (options.includePdf) {
                const pdf=files.find(f=>extname(f).toLowerCase()==='.pdf' && !f.includes(sep));
                if (!pdf) throw Error('InDesign omitted the requested book PDF');
                await checkSignature(join(output,pdf),'PDF');
            }
            await publish(output,outputPath,files);
            details.bookPath=join(outputPath,book);
            details.files=files.map(f=>join(outputPath,f));
        } else if (format==='HTML') {
            Object.assign(details,await publishHtml(options,chapters,outputPath));
        } else {
            await checkSignature(output,format);
            await rename(output,outputPath);
        }
        return {...formatResponse(action==='package'?'Book packaged successfully':'Book exported successfully',action==='package'?'Package Book':'Export Book'),details};
    } finally {await rm(work,{recursive:true,force:true,maxRetries:5,retryDelay:200});}
}
