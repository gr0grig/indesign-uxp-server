import {randomUUID} from 'node:crypto';
import {sessionManager} from '../core/sessionManager.js';
import {ScriptExecutor} from '../core/scriptExecutor.js';
import {formatResponse} from '../utils/stringUtils.js';

function getTable(doc, {tableId, pageIndex=0, tableIndex=0}) {
    if (tableId !== undefined) {
        function find(tables) {
            for (let i=0; i<tables.length; i++) {
                const table = tables.item(i);
                if (table.id === tableId) return table;
            }
            for (let i=0; i<tables.length; i++) {
                const table = tables.item(i);
                for (const cell of table.cells.everyItem().getElements()) {
                    if (cell.tables?.length) {
                        const nested = find(cell.tables);
                        if (nested) return nested;
                    }
                }
            }
        }
        // Most tables are top-level. Avoid visiting every cell of unrelated stories.
        const stories = doc.stories.everyItem().getElements();
        for (const story of stories) {
            const table = story.tables.itemByID(tableId);
            if (table.isValid) return table;
        }
        for (const story of stories) {
            const table = find(story.tables);
            if (table) return table;
        }
        throw Error('Table ID not found in the document');
    }
    const page = doc.pages.item(pageIndex);
    if (!page.isValid) throw Error('Page index out of range');
    const seen = new Set();
    for (let i=0; i<page.textFrames.length; i++) {
        const tables = page.textFrames.item(i).tables;
        for (let j=0; j<tables.length; j++) {
            const table = tables.item(j);
            if (seen.has(table.id)) continue;
            if (seen.size === tableIndex) return table;
            seen.add(table.id);
        }
    }
    throw Error('Table index not found on the requested page');
}

function activeTableDocument(documentId) {
    if (!app.documents.length) throw Error('Open a document first');
    const doc = documentId === undefined ? app.activeDocument : app.documents.itemByID(documentId);
    if (!doc.isValid) throw Error('Document is no longer open');
    return doc;
}

function checkIndices(options, names) {
    for (const key of names) {
        const value = options[key];
        if (value !== undefined && (!Number.isInteger(value) || value < 0)) throw Error('Invalid ' + key);
    }
}

async function create(options) {
    const {rows,columns,headerRows,headerColumns,position,pageIndex} = options;
    const I = require('indesign');
    const doc = activeTableDocument();
    const page = pageIndex == null ? app.activeWindow.activePage : doc.pages.item(pageIndex);
    if (!page?.isValid) throw Error('Page index out of range');
    let frame, createdStyle;
    const previousUnit = app.scriptPreferences.measurementUnit;
    try {
        app.scriptPreferences.measurementUnit = I.MeasurementUnits.MILLIMETERS;
        const [top,left] = page.bounds;
        const {x,y,width,height} = position;
        frame = page.textFrames.add({geometricBounds:[top+y,left+x,top+y+height,left+x+width]});
        const table = frame.insertionPoints.item(0).tables.add({bodyRowCount:rows-headerRows, columnCount:columns, headerRowCount:headerRows});
        table.width = width;
        if (options.sizeTableHeight) table.height = height;
        frame.textFramePreferences.autoSizingReferencePoint = I.AutoSizingReferenceEnum.TOP_LEFT_POINT;
        frame.textFramePreferences.autoSizingType = I.AutoSizingTypeEnum.HEIGHT_ONLY;
        if (headerColumns) {
            const name = 'MCP Row Heading';
            let style = doc.cellStyles.itemByName(name);
            if (!style.isValid) {
                style = doc.cellStyles.add({name, fillColor:doc.swatches.itemByName('Black'), fillTint:10});
                createdStyle = style;
            }
            for (let col=0; col<headerColumns; col++) table.columns.item(col).cells.everyItem().appliedCellStyle = style;
        }
        frame.parentStory.recompose();
        return {documentId:doc.id,tableId:table.id,frameId:frame.id,pageIndex:page.documentOffset,
            rows:table.rows.length,columns:table.columns.length,headerRows:table.headerRowCount,headerColumns,
            widthMm:table.width,heightMm:table.height,overset:frame.overflows};
    } catch (error) {
        if (frame?.isValid) frame.remove();
        if (createdStyle?.isValid) createdStyle.remove();
        throw error;
    } finally {app.scriptPreferences.measurementUnit = previousUnit;}
}

async function populate(options) {
    const {data,startRow=0,startColumn=0,undoName} = options;
    const doc = activeTableDocument(options.documentId);
    const table = getTable(doc, options);
    const addressed = new Set();
    const writes = [table.toSpecifier()];
    let skipped = 0;
    for (let row=0;row<data.length;row++) {
        for (let col=0;col<data[row].length;col++) {
            const r = startRow+row, c = startColumn+col;
            if (r >= table.rows.length || c >= table.columns.length) { skipped++; continue; }
            const cell = table.cells.itemByName(c+':'+r);
            if (!cell.isValid || String(cell.cellType) !== 'TEXT_TYPE_CELL') throw Error('Expected a text cell at column '+c+', row '+r);
            if (addressed.has(cell.name)) throw Error('Two input values address the same merged cell: '+cell.name);
            addressed.add(cell.name);
            writes.push(cell.name,data[row][col]);
        }
    }
    if (writes.length > 1) {
        const I = require('indesign');
        // One undo step preserves rich text and embedded objects if a later assignment fails.
        const script = "var table=resolve(arguments[0]); for(var i=1;i<arguments.length;i+=2){table.cells.itemByName(arguments[i]).contents=arguments[i+1];}";
        try {
            await app.doScript(script,I.ScriptLanguage.JAVASCRIPT,writes,I.UndoModes.ENTIRE_SCRIPT,undoName);
        } catch (error) {
            if (doc.undoHistory[0] === undoName) await doc.undo();
            throw error;
        }
    }
    return {documentId:doc.id,tableId:table.id,changed:addressed.size,skipped};
}

function inspect(options) {
    const doc = activeTableDocument(options.documentId);
    const table = getTable(doc,options);
    const {startRow=0,startColumn=0,rowCount=20,columnCount=20} = options;
    const values = [];
    for (let row=startRow; row<Math.min(table.rows.length,startRow+rowCount); row++) {
        const line = [];
        for (let col=startColumn; col<Math.min(table.columns.length,startColumn+columnCount); col++) {
            const cell = table.cells.itemByName(col+':'+row);
            line.push(String(cell.cellType)==='TEXT_TYPE_CELL' ? String(cell.contents) : null);
        }
        values.push(line);
    }
    return {documentId:doc.id,tableId:table.id,rows:table.rows.length,columns:table.columns.length,
        headerRows:table.headerRowCount,startRow,startColumn,values};
}

function execute(fn, options) {
    const code = activeTableDocument.toString()+'\n'+getTable.toString()+'\nreturn ('+fn.toString()+')('+JSON.stringify(options)+')';
    return ScriptExecutor.executeViaUXP(code);
}

export async function createTable(args) {
    const {rows=3,columns=3,headerRows=Math.min(1,rows-1),headerColumns=0,x,y,width,height,pageIndex} = args;
    checkIndices(args,['pageIndex','rows','columns','headerRows','headerColumns']);
    if (rows < 1 || columns < 1 || headerRows >= rows || headerColumns > columns) throw Error('Provide at least one body row and a valid number of heading rows and columns');
    const position = [x,y,width,height].every(Number.isFinite) ? {x,y,width,height} : sessionManager.getCalculatedPositioning({x,y,width,height});
    if (!(position.width>0 && position.height>0)) throw Error('Invalid table dimensions');
    const result = await execute(create,{rows,columns,headerRows,headerColumns,pageIndex,position,sizeTableHeight:height!==undefined});
    sessionManager.setLastCreatedItem({type:'table',rows,columns,position,headerRows,headerColumns,tableId:result.tableId});
    return {...formatResponse('Table created successfully','Create Table'),details:result};
}

export async function populateTable(args) {
    checkIndices(args,['documentId','tableId','pageIndex','tableIndex','startRow','startColumn']);
    if (!Array.isArray(args.data) || args.data.some(row => !Array.isArray(row) || row.some(cell =>
        cell !== null && !['string','number','boolean'].includes(typeof cell)))) throw Error('Provide a matrix of text, numbers, booleans or null');
    const data = args.data.map(row=>row.map(cell=>cell===null?'':String(cell).replace(/\r\n|\n/g,'\r')));
    const result = await execute(populate,{...args,data,undoName:'Populate table '+randomUUID()});
    return {...formatResponse('Table populated successfully ('+result.changed+' cells updated)','Populate Table'),details:result};
}

export async function readTable(args) {
    checkIndices(args,['documentId','tableId','pageIndex','tableIndex','startRow','startColumn','rowCount','columnCount']);
    return formatResponse(await execute(inspect,args),'Get Table');
}
