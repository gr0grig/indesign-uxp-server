import {mkdtemp, mkdir, rename, rm, stat} from 'node:fs/promises';
import {isAbsolute,join} from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function selectPages(spec,count) {
    if(spec==='all') return Array.from({length:count},(_,i)=>i+1);
    const pages=new Set();
    for(const entry of spec.split(',')) {
        const match=/^\s*(\d+)(?:\s*-\s*(\d+))?\s*$/.exec(entry);
        if(!match) throw Error('Invalid page range: '+entry);
        const first=Number(match[1]),last=Number(match[2]??match[1]);
        if(first<1 || last>count || first>last) throw Error('Page range outside document: '+entry);
        for(let n=first;n<=last;n++) pages.add(n);
    }
    return [...pages];
}
async function renderPages(options) {
    const {ExportFormat,ExportRangeOrAllPages,JPEGOptionsQuality}=require('indesign');
    const doc=app.documents.itemByID(options.documentId);
    if(!doc.isValid) throw Error('Document has been closed');
    const jpeg=options.format==='JPEG';
    const prefs=jpeg?app.jpegExportPreferences:app.pngExportPreferences;
    const range=jpeg?'jpegExportRange':'pngExportRange';
    const quality=jpeg?'jpegQuality':'pngQuality';
    const values={exportingSpread:false,useDocumentBleeds:false,exportResolution:options.resolution,
        [range]:ExportRangeOrAllPages.EXPORT_RANGE, pageString:prefs.pageString};
    if(jpeg) values[quality]=JPEGOptionsQuality[options.quality>=80?'MAXIMUM':options.quality>=55?'HIGH':options.quality>=30?'MEDIUM':'LOW'];
    const previous={};
    try {
        for(const [key,value] of Object.entries(values)){previous[key]=prefs[key];prefs[key]=value;}
        for(const page of options.pages) {
            prefs.pageString='+'+page;
            await doc.exportFile(jpeg?ExportFormat.JPG:ExportFormat.PNG_FORMAT,options.directory+'/page_'+page+(jpeg?'.jpeg':'.png'),false);
        }
    } finally {for(const [key,value] of Object.entries(previous).reverse()) prefs[key]=value;}
    return true;
}
export async function exportPageImages(args) {
    const folder=args.outputPath??args.folderPath, format=args.format??'JPEG';
    const resolution=args.resolution??300,quality=args.quality??80;
    if(typeof folder!=='string'||!isAbsolute(folder)) throw Error('Provide an absolute output directory');
    if(!['JPEG','PNG','TIFF'].includes(format)||!Number.isFinite(resolution)||resolution<1||resolution>2400||!Number.isFinite(quality)||quality<1||quality>100) throw Error('Invalid image export settings');
    const doc=await ScriptExecutor.executeViaUXP("if(!app.documents.length) throw Error('Open a document first');return {id:app.activeDocument.id,count:app.activeDocument.pages.length}");
    const pages=selectPages(args.pages??args.pageRange??'all',doc.count);
    await mkdir(folder,{recursive:true});
    const directory=await mkdtemp(join(folder,'.indesign-images-'));
    const ext=format.toLowerCase();
    const files=pages.map(n=>'page_'+n+'.'+ext);
    try {
        const opts={documentId:doc.id,format,resolution,quality,pages,directory};
        await ScriptExecutor.executeViaUXP('return ('+renderPages.toString()+')('+JSON.stringify(opts)+')');
        if(format==='TIFF') {
            for(const n of pages) await promisify(execFile)('python',['-c',
                'from PIL import Image;import sys;im=Image.open(sys.argv[1]);im.save(sys.argv[2],format="TIFF",compression="tiff_lzw",dpi=(float(sys.argv[3]),)*2)',
                join(directory,'page_'+n+'.png'),join(directory,'page_'+n+'.tiff'),String(resolution)],{windowsHide:true});
        }
        for(const file of files) if(!(await stat(join(directory,file))).size) throw Error('Empty image: '+file);
        for(const file of files) await rename(join(directory,file),join(folder,file));
        return formatResponse({files:files.map(f=>join(folder,f)),count:files.length,format,resolution},'Export Images');
    } finally {await rm(directory,{recursive:true,force:true,maxRetries:3});}
}
