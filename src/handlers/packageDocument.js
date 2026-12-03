import {constants} from 'node:fs';
import {copyFile,lstat,mkdir,mkdtemp,readdir,rename,rm,rmdir,unlink} from 'node:fs/promises';
import {basename,dirname,isAbsolute,join,resolve} from 'node:path';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

async function packageCopy(options) {
    const {UserInteractionLevels,SaveOptions} = require('indesign');
    const original = app.documents.itemByID(options.id);
    if (!original.isValid) throw Error('Document is no longer open');
    const prefs = app.scriptPreferences;
    const old = prefs.userInteractionLevel;
    let copy;
    try {
        prefs.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;
        await original.saveACopy(options.copyPath);
        copy = await app.open(options.copyPath,false);
        const ok = await copy.packageForPrint(options.packagePath,options.includeFonts,options.includeLinks,
            options.includeProfiles,options.includeLinks,options.includeHiddenLayers,options.ignorePreflightErrors,
            options.includeReport,options.includeIdml,false);
        if (!ok) throw Error('InDesign could not package the document');
    } finally {
        try {if (copy?.isValid) await copy.close(SaveOptions.NO);}
        finally {prefs.userInteractionLevel = old;}
    }
    return true;
}

export async function listFiles(root,relative='') {
    const files = [];
    for (const entry of await readdir(join(root,relative),{withFileTypes:true})) {
        const name = join(relative,entry.name);
        if (entry.isDirectory()) files.push(...await listFiles(root,name));
        else if (entry.isFile()) files.push(name);
        else throw Error('Unexpected non-file in package: '+name);
    }
    return files;
}

export async function publish(source,destination,files) {
    let dir;
    try {dir = await lstat(destination);}
    catch (error) {if (error.code !== 'ENOENT') throw error;}
    if (!dir) {await rename(source,destination);return;}
    if (!dir.isDirectory() || dir.isSymbolicLink()) throw Error('Package destination must be a directory');
    const newDirs = [], newFiles = [];
    const ensureDir = async path=>{
        if (path === destination) return;
        await ensureDir(dirname(path));
        try {await mkdir(path);newDirs.push(path);}
        catch (error) {
            if (error.code!=='EEXIST' || !(await lstat(path)).isDirectory()) throw error;
        }
    };
    try {
        for (const relative of files) {
            const path = join(destination,relative);
            await ensureDir(dirname(path));
            await copyFile(join(source,relative),path,constants.COPYFILE_EXCL);
            newFiles.push(path);
        }
    } catch (error) {
        for (const file of newFiles.reverse()) await unlink(file);
        for (const path of newDirs.reverse()) await rmdir(path);
        if (error.code === 'EEXIST') throw Error('A package file already exists at '+(error.dest??error.path));
        throw error;
    }
}

export async function packageDocument(args) {
    const target = args.outputPath ?? args.folderPath;
    if (typeof target!=='string' || !isAbsolute(target)) throw Error('Provide an absolute output directory');
    const outputPath = resolve(target);
    const doc = await ScriptExecutor.executeViaUXP("if(!app.documents.length)throw Error('Open a document first');return {id:app.activeDocument.id,name:app.activeDocument.name}");
    await mkdir(dirname(outputPath),{recursive:true});
    const temp = await mkdtemp(join(dirname(outputPath),'.indesign-package-'));
    const name = basename(doc.name).replace(/\.ind[dt]$/i,'')+'.indd';
    const packagePath = join(temp,'package'),copyPath = join(temp,name);
    try {
        const opts = {includeFonts:true,includeLinks:true,includeProfiles:true,includeHiddenLayers:false,
            includeReport:true,includeIdml:false,ignorePreflightErrors:true,...args,id:doc.id,copyPath,packagePath};
        await ScriptExecutor.executeViaUXP('return ('+packageCopy.toString()+')('+JSON.stringify(opts)+')');
        const files = await listFiles(packagePath);
        if (!files.includes(name) || !(await lstat(join(packagePath,name))).size) throw Error('InDesign did not write the packaged INDD');
        await publish(packagePath,outputPath,files);
        return {...formatResponse('Document packaged successfully to: '+outputPath,'Package Document'),
            details:{document:join(outputPath,name),files:files.map(f=>join(outputPath,f))}};
    } finally {await rm(temp,{recursive:true,force:true,maxRetries:5,retryDelay:150});}
}
