import {execFile} from 'node:child_process';
import {mkdtemp, mkdir, rename, rm, writeFile} from 'node:fs/promises';
import {basename,dirname,extname,isAbsolute,join,resolve} from 'node:path';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function inspectTree(doc,options) {
    const tags=options.includeTags===false?null:doc.xmlTags.everyItem().getElements().map(t=>t.name);
    const roots=doc.xmlElements.everyItem().getElements();
    let count=0;
    function inspect(element) {
        count++;
        const children=element.xmlElements.everyItem().getElements();
        const attributes=element.xmlAttributes.everyItem().getElements().map(a=>({name:a.name,value:a.value}));
        const text=element.contents;
        return {id:element.id,tag:element.markupTag.name,attributes,
            text:typeof text==='string'?text.replace(/\uFEFF/g,''):null,children:children.map(inspect)};
    }
    const elements=options.includeElements===false?null:roots.map(inspect);
    return {success:true,documentId:doc.id,tags,rootCount:roots.length,elementCount:elements?count:null,elements};
}

async function nativeExport(options) {
    const I=require('indesign');
    if (!app.documents.length) throw Error('Open a document first');
    const original=app.activeDocument, pref=app.scriptPreferences,ui=pref.userInteractionLevel;
    let copy;
    try {
        pref.userInteractionLevel=I.UserInteractionLevels.NEVER_INTERACT;
        await original.saveACopy(options.copyPath);
        copy=await app.open(options.copyPath,false);
        const info=[];
        function visit(element,path) {
            const children=element.xmlElements.everyItem().getElements();
            const content=element.xmlContent;
            const kind=content?.constructor.name;
            const graphic=content && (['Image','EPS','PDF','ImportedPage','PICT','WMF','SVG','Movie','Graphic'].includes(kind) ||
                ((kind==='Rectangle'||kind==='Oval'||kind==='Polygon') && content.allGraphics.length>0));
            const runs=[];
            if (options.includeStyles && element.texts.length && !graphic) {
                for (const range of element.textStyleRanges.everyItem().getElements()) {
                    if (typeof range.contents!=='string') continue;
                    const p=range.appliedParagraphStyle,c=range.appliedCharacterStyle;
                    runs.push({text:range.contents.replace(/\uFEFF/g,'').replace(/\r/g,'\u2029'),
                        p:p && p.id!==copy.paragraphStyles.firstItem().id && p.id!==copy.paragraphStyles.item(1).id?p.name:null,
                        c:c && c.id!==copy.characterStyles.firstItem().id?c.name:null});
                }
            }
            if (graphic || runs.some(r=>r.p||r.c)) info.push({path,graphic:!!graphic,runs});
            const seen=new Map();
            for (const child of children) {
                const name=child.markupTag.name,index=seen.get(name)||0;
                seen.set(name,index+1);
                visit(child,[...path,[name,index]]);
            }
        }
        for (const root of copy.xmlElements.everyItem().getElements()) visit(root,[]);
        const prefs=copy.xmlExportPreferences;
        prefs.properties={viewAfterExport:false,exportFromSelected:false,allowTransform:false,copyOriginalImages:options.includeImages,
            copyFormattedImages:false,copyOptimizedImages:false,fileEncoding:I.XMLFileEncoding.UTF8};
        await copy.exportFile(I.ExportFormat.XML,options.nativePath,false);
        return info;
    } finally {
        try {if(copy?.isValid) await copy.close(I.SaveOptions.NO);}
        finally {pref.userInteractionLevel=ui;}
    }
}

export async function inspectDocumentXml(options={}) {
    const code='if(!app.documents.length)throw Error("No document open");return ('+inspectTree.toString()+')(app.activeDocument,'+JSON.stringify(options)+')';
    return formatResponse(await ScriptExecutor.executeViaUXP(code),'Get Document XML Structure');
}

export async function exportDocumentXml({filePath,includeImages=true,includeStyles=true}) {
    if (!isAbsolute(filePath) || extname(filePath).toLowerCase()!=='.xml') throw Error('Provide an absolute .xml output path');
    filePath=resolve(filePath);
    await mkdir(dirname(filePath),{recursive:true});
    const dir=await mkdtemp(join(dirname(filePath),'.indesign-xml-'));
    try {
        const options={copyPath:join(dir,'working.indd'),nativePath:join(dir,'native.xml'),includeImages,includeStyles};
        const info=await ScriptExecutor.executeViaUXP('return await ('+nativeExport.toString()+')('+JSON.stringify(options)+')');
        await writeFile(join(dir,'metadata.json'),JSON.stringify({info,includeStyles,includeImages,name:basename(filePath)}));
        const script=fileURLToPath(new URL('./prepareXmlExport.py',import.meta.url));
        const {stdout}=await promisify(execFile)('python',['-X','utf8',script,dir],{windowsHide:true});
        const images=JSON.parse(stdout);
        await rename(join(dir,'result.xml'),filePath);
        return formatResponse({success:true,filePath,images,includeStyles,includeImages,message:'Document exported as XML successfully'},'Export Document XML');
    } finally {await rm(dir,{recursive:true,maxRetries:5,retryDelay:200});}
}
