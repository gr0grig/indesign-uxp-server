import { randomUUID } from 'node:crypto';
import { ScriptExecutor } from '../core/scriptExecutor.js';
import { formatResponse, formatErrorResponse } from '../utils/stringUtils.js';

// Runs as one native undo step. Releasing a single-object state reparents
// the original item and retains its spread coordinates, including rotations.
function transferNative(itemSpec, parentSpec) {
    var item = resolve(itemSpec), parent = resolve(parentSpec);
    var stage = parent.multiStateObjects.add(item.itemLayer, { geometricBounds: item.geometricBounds });
    stage.addItemsAsState([item]);
    stage.states.lastItem().releaseAsObject();
    stage.remove();
}

async function editGroup(operation, options, undoName) {
    const {pageIndex, itemIndex, itemIndices, groupIndex} = options;
    if (!app.documents.length) throw Error('No document open');
    const doc = app.activeDocument;
    if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= doc.pages.length) throw Error('Page index out of range');
    const page = doc.pages.item(pageIndex), items = page.allPageItems;
    function at(list, index) {
        if (!Number.isInteger(index) || index < 0 || index >= list.length) throw Error('Item index out of range');
        return list[index];
    }
    function describe(group) {
        return {id:group.id,name:group.name || 'Unnamed',visible:group.visible,locked:group.locked,
            geometricBounds:group.geometricBounds,itemCount:group.allPageItems.length};
    }
    if (operation === 'list') {
        const groups = [];
        items.forEach((item, index) => {
            if (item.constructor.name === 'Group') groups.push({pageItemIndex:index,...describe(item)});
        });
        return {groups,count:groups.length};
    }
    if (operation === 'create' || operation === 'selected') {
        const chosen = operation === 'create' ? itemIndices.map(index=>at(items,index)) : app.selection;
        if (chosen.length < 2) throw Error('Choose at least two items');
        const pageIds = new Set(items.map(item=>item.id));
        const ids = chosen.map(item=>item.id);
        if (new Set(ids).size !== ids.length || !ids.every(id=>pageIds.has(id))) throw Error('Choose distinct items on the specified page');
        const parent = chosen[0].parent;
        if (!chosen.every(item=>item.parent.toSpecifier() === parent.toSpecifier())) throw Error('Selected items must have the same parent');
        const group = parent.groups.add(chosen);
        return describe(group);
    }
    const group = at(items,groupIndex);
    if (group.constructor.name !== 'Group') throw Error('Selected item is not a group');
    if (operation === 'info') {
        const contents = group.allPageItems.map((item,index)=>({index,type:item.constructor.name,id:item.id,parentId:item.parent.id}));
        return {...describe(group),contents};
    }
    if (operation === 'properties') {
        const changes = {};
        for (const key of ['name','visible','locked']) if (options[key] != null) changes[key]=options[key];
        group.properties = changes;
        return describe(group);
    }
    if (operation === 'ungroup') {
        const releasedItemCount = group.pageItems.length;
        group.ungroup();
        return {releasedItemCount};
    }
    const adding = operation === 'add';
    const item = adding ? at(items,itemIndex) : at(group.allPageItems,itemIndex);
    const groupId = group.id, itemId = item.id;
    if (!adding && item.parent.id !== groupId) throw Error('Choose a direct member of this group');
    if (adding && (itemId === groupId || group.allPageItems.some(x=>x.id === itemId) ||
        (item.allPageItems || []).some(x=>x.id === groupId))) throw Error('Cannot add a group to itself or re-add its member');
    const destination = adding ? group : group.parent;
    if (item.locked || group.locked || item.itemLayer.locked) throw Error('Item, group or layer is locked');
    const I = require('indesign');
    try {
        await app.doScript('('+transferNative.toString()+')(arguments[0],arguments[1])',I.ScriptLanguage.JAVASCRIPT,
            [item.toSpecifier(),destination.toSpecifier()],I.UndoModes.ENTIRE_SCRIPT,undoName);
        const moved = page.allPageItems.find(x=>x.id === itemId);
        if (!moved || moved.parent.id !== destination.id) throw Error('InDesign did not transfer the item to its intended parent');
    } catch (error) {
        if (doc.undoHistory[0] === undoName) await doc.undo();
        throw error;
    }
    return adding ? {groupId,itemId} : {groupId,removedItemId:itemId};
}

async function run(operation, title, args) {
    const undoName = 'MCP group '+randomUUID();
    try {
        const code = transferNative.toString()+'\nreturn await ('+editGroup.toString()+')('+[operation,args,undoName].map(x=>JSON.stringify(x)).join(',')+')';
        const result = await ScriptExecutor.executeViaUXP(code);
        return formatResponse({success:true,...result},title);
    } catch (error) {
        return formatErrorResponse(error.message,title);
    }
}

export class GroupHandlers {
    static createGroup(args) { return run('selected','Create Group',args); }
    static createGroupFromItems(args) { return run('create','Create Group From Items',args); }
    static listGroups(args) { return run('list','List Groups',args); }
    static getGroupInfo(args) { return run('info','Get Group Info',args); }
    static setGroupProperties(args) { return run('properties','Set Group Properties',args); }
    static ungroup(args) { return run('ungroup','Ungroup',args); }
    static addItemToGroup(args) { return run('add','Add Item to Group',args); }
    static removeItemFromGroup(args) { return run('remove','Remove Item from Group',args); }
}
