import * as catalog from '../types/index.js';
import {formatResponse,formatErrorResponse} from '../utils/stringUtils.js';

const categories={
    document:catalog.documentToolDefinitions,page:catalog.pageToolDefinitions,text:[],graphics:[],styles:[],
    layout:[...catalog.pageItemGroupToolDefinitions,...catalog.masterSpreadToolDefinitions,...catalog.spreadToolDefinitions,...catalog.layerToolDefinitions],
    export:catalog.exportToolDefinitions,book:catalog.bookToolDefinitions,utility:[...catalog.utilityToolDefinitions]
};
for (const tool of catalog.contentToolDefinitions) {
    const group=tool.name==='help'?'utility':/style|color/.test(tool.name)?'styles':
        /image|rectangle|ellipse|polygon/.test(tool.name)?'graphics':'text';
    categories[group].push(tool);
}

const examples={
    create_document:{width:210,height:297,pages:3,facingPages:true},
    create_text_frame:{content:'Example text',pageIndex:0,x:20,y:25,width:130,height:40},
    save_document:{filePath:'C:/Layout/Example.indd'},
    place_image:{filePath:'C:/Layout/Photo.jpg',pageIndex:0,x:20,y:70,width:80,height:55},
    set_document_preferences:{preferenceType:'HYPHENATION',preferences:{hyphenation:true,hyphenateAfterFirst:3}},
    help:{tool:'create_document',format:'detailed'}
};
function example(tool) {
    const required=tool.inputSchema.required||[], schema=tool.inputSchema.properties||{};
    const args=examples[tool.name];
    let body;
    if (args) body=JSON.stringify(args,null,2);
    else {
        const entries=required.map(k=>{
            const field=schema[k]||{},value=field.default??field.enum?.[0];
            return '  '+JSON.stringify(k)+': '+(value===undefined?'values['+JSON.stringify(k)+']':JSON.stringify(value));
        });
        body=entries.length?'{\n'+entries.join(',\n')+'\n}':'{}';
    }
    const note=body.includes('values[')?'Supply the required values from your document.\n\n':'';
    return note+'```javascript\nawait client.callTool({name: '+JSON.stringify(tool.name)+', arguments: '+body+'});\n```';
}

function render(tool,format) {
    const lines=['## '+tool.name,'',tool.description];
    if (format==='detailed' || format==='examples') {
        const schema=tool.inputSchema,required=new Set(schema.required||[]);
        for (const [key,field] of Object.entries(schema.properties||{})) {
            const type=Array.isArray(field.type)?field.type.join(' | '):field.type||'value';
            const details=[type,required.has(key)?'required':'optional'];
            if (field.enum) details.push(field.enum.join(' | '));
            if (field.default!==undefined) details.push('default '+JSON.stringify(field.default));
            lines.push('', '- `'+key+'` ('+details.join(', ')+'). '+(field.description||''));
        }
    }
    if (format==='examples') lines.push('',example(tool));
    return lines.join('\n');
}

export class HelpHandlers {
    static getHelp({tool,category='all',format='summary'}={}) {
        if (!['summary','detailed','examples'].includes(format)) return formatErrorResponse('Unknown help format: '+format,'Get Help');
        if (tool) {
            const definition=catalog.allToolDefinitions.find(t=>t.name===tool);
            return definition?formatResponse(render(definition,format),'Get Help'):formatErrorResponse('Unknown tool: '+tool,'Get Help');
        }
        if (category!=='all' && !Object.hasOwn(categories,category)) return formatErrorResponse('Unknown category: '+category,'Get Help');
        const groups=category==='all'?Object.entries(categories):[[category,categories[category]]];
        const sections=groups.map(([name,tools])=>{
            const entries=tools.map(t=>format==='summary'?'- `'+t.name+'` — '+t.description:render(t,format));
            return '# '+name+'\n\n'+entries.join(format==='summary'?'\n':'\n\n');
        });
        return formatResponse(sections.join('\n\n'),'Get Help');
    }
}
