/**
 * Content tool definitions for InDesign MCP Server
 * Text, graphics, styling, and content management functionality
 */

const tableSelection = {
    documentId: {type:'integer', minimum:0, description:'Document ID. Defaults to the active document.'},
    tableId: {type:'integer', minimum:0, description:'Persistent table ID from create_table or get_table. Takes precedence over page and table indices.'},
    pageIndex: {type:'integer', minimum:0, description:'Page to search by index, default 0.'},
    tableIndex: {type:'integer', minimum:0, description:'Table index within that page, default 0.'},
    startRow: {type:'integer', minimum:0, description:'Starting row, zero-based.'},
    startColumn: {type:'integer', minimum:0, description:'Starting column, zero-based.'}
};

export const contentToolDefinitions = [
    // =================== TEXT MANAGEMENT ===================
    {
        name: 'create_text_frame',
        description: 'Create a text frame on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                content: { type: 'string', description: 'Text content for the frame' },
                x: { type: 'number', description: 'X position in mm', default: 10 },
                y: { type: 'number', description: 'Y position in mm', default: 10 },
                width: { type: 'number', description: 'Width in mm', default: 100 },
                height: { type: 'number', description: 'Height in mm', default: 50 },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                fontSize: { type: 'number', description: 'Font size in points', default: 12 },
                fontName: { type: 'string', description: 'Font name (use format: FontName\\tStyle)', default: 'Arial\\tRegular' },
                textColor: { type: 'string', description: 'Text color (RGB hex or name)', default: 'Black' },
                alignment: { type: 'string', enum: ['LEFT', 'CENTER', 'RIGHT', 'JUSTIFY'], default: 'LEFT' },
                paragraphStyle: { type: 'string', description: 'Paragraph style name to apply during creation' },
                characterStyle: { type: 'string', description: 'Character style name to apply during creation' },
            },
            required: ['content'],
        },
    },
    {
        name: 'edit_text_frame',
        description: 'Edit an existing text frame',
        inputSchema: {
            type: 'object',
            properties: {
                frameIndex: { type: 'number', description: 'Index of the text frame to edit' },
                pageIndex: { type: 'integer', minimum: 0, description: 'Page containing the frame (zero-based, defaults to page 0).' },
                content: { type: 'string', description: 'New text content' },
                fontSize: { type: 'number', description: 'Font size in points' },
                fontName: { type: 'string', description: 'Font name' },
                textColor: { type: 'string', description: 'Text color (RGB hex or name)' },
                alignment: { type: 'string', enum: ['LEFT', 'CENTER', 'RIGHT', 'JUSTIFY'] },
            },
            required: ['frameIndex'],
        },
    },
    {
        name: 'link_text_frames',
        description: 'Continue a story from its last frame into the first frame of another story. Use frame IDs from get_document_stories.',
        inputSchema: {
            type: 'object',
            properties: {
                documentId: {type:'integer',description:'Document ID from get_document_info'},
                sourceFrameId: {type:'integer',description:'Frame with the outgoing text'},
                targetFrameId: {type:'integer',description:'Frame that will receive the text'}
            },
            required: ['documentId','sourceFrameId','targetFrameId']
        }
    },
    {
        name: 'find_replace_text',
        description: 'Find and replace text in the document',
        inputSchema: {
            type: 'object',
            properties: {
                findText: { type: 'string', description: 'Text to find' },
                replaceText: { type: 'string', description: 'Text to replace with' },
                caseSensitive: { type: 'boolean', description: 'Case sensitive search', default: false },
                wholeWord: { type: 'boolean', description: 'Whole word search', default: false },
            },
            required: ['findText', 'replaceText'],
        },
    },
    {
        name: 'create_table',
        description: 'Create a table on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                rows: { type: 'number', description: 'Total number of rows including header rows', default: 3 },
                columns: { type: 'number', description: 'Number of columns', default: 3 },
                x: { type: 'number', description: 'X position in mm' },
                y: { type: 'number', description: 'Y position in mm' },
                width: { type: 'number', description: 'Table width in mm' },
                height: { type: 'number', description: 'Table height in mm' },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                headerRows: { type: 'number', description: 'Repeating header rows. At least one body row is required. Defaults to 1, or 0 for a single-row table.' },
                headerColumns: { type: 'number', description: 'Leading columns to mark with the MCP Row Heading cell style', default: 0 },
            },
            required: ['rows', 'columns'],
        },
    },
    {
        name: 'populate_table',
        description: 'Populate a table with data',
        inputSchema: {
            type: 'object',
            properties: {
                ...tableSelection,
                data: {type:'array', items:{type:'array'}, description:'Rows of values. Null clears a cell. Values outside the table are counted as skipped.'},
            },
            required: ['data'],
        },
    },

    {
        name: 'get_table',
        description: 'Read table dimensions, repeating header rows and a window of cell values.',
        inputSchema: {
            type: 'object',
            properties: {
                ...tableSelection,
                rowCount: {type:'integer', minimum:0, default:20},
                columnCount: {type:'integer', minimum:0, default:20}
            }
        }
    },

    // =================== GRAPHICS MANAGEMENT ===================
    {
        name: 'place_image',
        description: 'Place an image on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                filePath: { type: 'string', description: 'Path to the image file' },
                x: { type: 'number', description: 'X position in mm', default: 10 },
                y: { type: 'number', description: 'Y position in mm', default: 10 },
                width: { type: 'number', description: 'Width in mm' },
                height: { type: 'number', description: 'Height in mm' },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                linkImage: { type: 'boolean', description: 'Link the image', default: true },
                scale: { type: 'number', minimum:1, maximum:1000, description: 'Scale the fitted graphic about its center, in percent. FIT_FRAME scales the original graphic and resizes its frame.', default: 100 },
                applyObjectStyle: {type:'string', description:'Optional object style for the image frame'},
                fitMode: {
                    type: 'string',
                    description: 'Image fitting mode',
                    enum: ['PROPORTIONALLY', 'FILL_FRAME', 'FIT_CONTENT', 'FIT_FRAME'],
                    default: 'PROPORTIONALLY'
                },
            },
            required: ['filePath'],
        },
    },
    {
        name: 'help',
        description: 'Get help information about available tools and their usage',
        inputSchema: {
            type: 'object',
            properties: {
                tool: {
                    type: 'string',
                    description: 'Specific tool name to get help for (optional)',
                },
                category: {
                    type: 'string',
                    description: 'Category of tools to list (optional)',
                    enum: ['document', 'page', 'text', 'graphics', 'styles', 'layout', 'export', 'book', 'utility', 'all'],
                    default: 'all'
                },
                format: {
                    type: 'string',
                    description: 'Output format',
                    enum: ['summary', 'detailed', 'examples'],
                    default: 'summary'
                }
            },
        },
    },
    {
        name: 'create_rectangle',
        description: 'Create a rectangle on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                x: { type: 'number', description: 'X position in mm' },
                y: { type: 'number', description: 'Y position in mm' },
                width: { type: 'number', description: 'Width in mm' },
                height: { type: 'number', description: 'Height in mm' },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                fillColor: { type: 'string', description: 'Fill color (RGB hex or swatch name)' },
                strokeColor: { type: 'string', description: 'Stroke color' },
                strokeWidth: { type: 'number', description: 'Stroke width in points', default: 1 },
                cornerRadius: { type: 'number', description: 'Corner radius in mm', default: 0 },
            },
            required: ['x', 'y', 'width', 'height'],
        },
    },
    {
        name: 'create_ellipse',
        description: 'Create an ellipse on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                x: { type: 'number', description: 'X position in mm' },
                y: { type: 'number', description: 'Y position in mm' },
                width: { type: 'number', description: 'Width in mm' },
                height: { type: 'number', description: 'Height in mm' },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                fillColor: { type: 'string', description: 'Fill color (RGB hex or swatch name)' },
                strokeColor: { type: 'string', description: 'Stroke color' },
                strokeWidth: { type: 'number', description: 'Stroke width in points', default: 1 },
            },
            required: ['x', 'y', 'width', 'height'],
        },
    },
    {
        name: 'create_polygon',
        description: 'Create a polygon on the specified page (defaults to active page in InDesign UI)',
        inputSchema: {
            type: 'object',
            properties: {
                x: { type: 'number', description: 'X position in mm' },
                y: { type: 'number', description: 'Y position in mm' },
                width: { type: 'number', description: 'Width in mm' },
                height: { type: 'number', description: 'Height in mm' },
                pageIndex: { type: 'number', description: 'Page index (0-based). Omit to use the active page in InDesign.' },
                sides: { type: 'integer', minimum:3, maximum:100, description: 'Number of sides', default: 6 },
                fillColor: { type: 'string', description: 'Fill color (RGB hex or swatch name)' },
                strokeColor: { type: 'string', description: 'Stroke color' },
                strokeWidth: { type: 'number', description: 'Stroke width in points', default: 1 },
            },
            required: ['x', 'y', 'width', 'height'],
        },
    },
    {
        name: 'create_object_style',
        description: 'Create an object style for consistent formatting',
        inputSchema: {
            type: 'object',
            properties: {
                name: { type: 'string', description: 'Object style name' },
                fillColor: { type: 'string', description: 'Fill color (swatch name)' },
                strokeColor: { type: 'string', description: 'Stroke color (swatch name)' },
                strokeWeight: { type: 'number', description: 'Stroke weight in points', default: 1 },
                cornerRadius: { type: 'number', description: 'Corner radius in mm', default: 0 },
                transparency: { type: 'number', description: 'Transparency percentage (0-100)', default: 100 },
            },
            required: ['name'],
        },
    },
    {
        name: 'list_object_styles',
        description: 'List all object styles in the document',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'apply_object_style',
        description: 'Apply an object style to a page item',
        inputSchema: {
            type: 'object',
            properties: {
                styleName: { type: 'string', description: 'Object style name' },
                itemType: { type: 'string', enum: ['rectangle', 'ellipse', 'polygon','textFrame','group'], default: 'rectangle' },
                pageIndex: {type:'integer', minimum:0, description:'Zero-based page index, defaults to page 0'},
                itemId: {type:'integer', description:'Page item ID. Takes precedence over type and index.'},
                itemIndex: { type: 'number', description: 'Item index', default: 0 },
            },
            required: ['styleName'],
        },
    },
    {
        name: 'get_image_info',
        description: 'Get detailed information about an image',
        inputSchema: {
            type: 'object',
            properties: {
                itemIndex: { type: 'number', description: 'Image index', default: 0 },
                pageIndex: {type:'integer', minimum:0, description:'Zero-based page index, defaults to page 0'},
                graphicId: {type:'integer', description:'Graphic ID returned by place_image, takes precedence over itemIndex on the chosen page'},
            },
        },
    },

    // =================== STYLES MANAGEMENT ===================
    {
        name: 'create_paragraph_style',
        description: 'Create a paragraph style',
        inputSchema: {
            type: 'object',
            properties: {
                name: { type: 'string', description: 'Style name' },
                fontFamily: { type: 'string', description: 'Font family (use format: FontName\\tStyle)', default: 'Arial\\tRegular' },
                fontSize: { type: 'number', description: 'Font size in points', default: 12 },
                textColor: { type: 'string', description: 'Text color', default: 'Black' },
                alignment: { type: 'string', enum: ['LEFT_ALIGN', 'CENTER_ALIGN', 'RIGHT_ALIGN', 'JUSTIFY','LEFT_JUSTIFIED','CENTER_JUSTIFIED','RIGHT_JUSTIFIED','FULLY_JUSTIFIED'], default: 'LEFT_ALIGN' },
                hyphenation: {type:'boolean', description:'Enable automatic hyphenation'},
                alignToBaseline: {type:'boolean', description:'Align text to the baseline grid'},
                firstLineIndent: {type:'number', description:'First line indent in points'},
                keepWithNext: {type:'integer', minimum:0, description:'Number of lines to keep with the next paragraph'},
                keepFirstLines: {type:'integer', minimum:1, description:'Minimum lines kept at the beginning of a split paragraph'},
                keepLastLines: {type:'integer', minimum:1, description:'Minimum lines kept at the end of a split paragraph'},
                leading: { type: 'number', description: 'Line spacing in points' },
                spaceBefore: { type: 'number', description: 'Space before paragraph in points' },
                spaceAfter: { type: 'number', description: 'Space after paragraph in points' },
            },
            required: ['name'],
        },
    },
    {
        name: 'create_character_style',
        description: 'Create a character style',
        inputSchema: {
            type: 'object',
            properties: {
                name: { type: 'string', description: 'Style name' },
                fontFamily: { type: 'string', description: 'Font family (use format: FontName\\tStyle)', default: 'Arial\\tRegular' },
                fontSize: { type: 'number', description: 'Font size in points', default: 12 },
                textColor: { type: 'string', description: 'Text color', default: 'Black' },
                bold: { type: 'boolean', description: 'Bold text', default: false },
                italic: { type: 'boolean', description: 'Italic text', default: false },
                underline: { type: 'boolean', description: 'Underline text', default: false },
            },
            required: ['name'],
        },
    },
    {
        name: 'apply_paragraph_style',
        description: 'Apply a paragraph style to text',
        inputSchema: {
            type: 'object',
            properties: {
                styleName: { type: 'string', description: 'Paragraph style name' },
                styleId: {type:'integer', description:'Style ID from list_styles; disambiguates names in different groups'},
                pageIndex: {type:'integer',minimum:0,default:0},
                paragraphIndex: {type:'integer',minimum:0,description:'Apply to a single paragraph. Omit to apply throughout the frame.'},
                frameIndex: { type: 'number', description: 'Text frame index' },
            },
            anyOf: [{required:['styleName']},{required:['styleId']}],
        },
    },
    {
        name:'apply_character_style',
        description:'Apply a character style to an inclusive character range in a text frame.',
        inputSchema:{
            type:'object',
            properties:{
                styleName:{type:'string'},styleId:{type:'integer'},
                pageIndex:{type:'integer',minimum:0,default:0},frameIndex:{type:'integer',minimum:0,default:0},
                startIndex:{type:'integer',minimum:0,default:0},endIndex:{type:'integer',minimum:-1,default:-1,description:'-1 means through the last character'}
            },
            anyOf:[{required:['styleName']},{required:['styleId']}]
        }
    },
    {
        name: 'list_styles',
        description: 'List all paragraph and character styles',
        inputSchema: {
            type: 'object',
            properties: {
                styleType: { type: 'string', enum: ['PARAGRAPH', 'CHARACTER', 'ALL'], default: 'ALL' },
            },
        },
    },

    // =================== COLORS MANAGEMENT ===================
    {
        name: 'create_color_swatch',
        description: 'Create a color swatch',
        inputSchema: {
            type: 'object',
            properties: {
                name: { type: 'string', description: 'Swatch name' },
                colorType: { type: 'string', enum: ['PROCESS', 'SPOT'], default: 'PROCESS' },
                colorSpace: {type:'string',enum:['CMYK','RGB'],default:'CMYK'},
                colorValue: {type:'array',items:{type:'number'},description:'Exact CMYK percentages or RGB channels in the chosen space; alternatively supply red, green and blue.'},
                red: { type: 'number', description: 'Red value (0-255)' },
                green: { type: 'number', description: 'Green value (0-255)' },
                blue: { type: 'number', description: 'Blue value (0-255)' },
            },
            required: ['name'],
            anyOf: [{required:['colorValue']},{required:['red','green','blue']}],
        },
    },
    {
        name: 'list_color_swatches',
        description: 'List all color swatches',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'apply_color',
        description: 'Apply color to an object',
        inputSchema: {
            type: 'object',
            properties: {
                objectIndex: { type: 'number', description: 'Object index' },
                pageIndex: {type:'integer',minimum:0,description:'Page index, defaults to page 0'},
                itemId: {type:'integer',description:'Page item ID, takes precedence over objectIndex'},
                targetType: {type:'string',enum:['text','rectangle','polygon','ellipse'],description:'Alternatively select by type and frameIndex. Text applies the swatch to the characters.'},
                frameIndex: {type:'integer',minimum:0,default:0},
                colorName: { type: 'string', description: 'Color swatch name' },
                colorType: { type: 'string', enum: ['FILL', 'STROKE'], default: 'FILL' },
            },
            required: ['colorName'],
        },
    },
];
