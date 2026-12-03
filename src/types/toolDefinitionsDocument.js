/**
 * Document tool definitions for InDesign MCP Server
 * Document management and advanced functionality
 */

export const documentToolDefinitions = [
    // =================== DOCUMENT MANAGEMENT ===================
    {
        name: 'get_document_info',
        description: 'Get information about the active document',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'create_document',
        description: 'Create a new document',
        inputSchema: {
            type: 'object',
            properties: {
                width: { type: 'number', description: 'Document width in mm', default: 210 },
                height: { type: 'number', description: 'Document height in mm', default: 297 },
                pages: { type: 'number', description: 'Number of pages', default: 1 },
                facingPages: { type: 'boolean', description: 'Enable facing pages', default: false },
                pageOrientation: { type: 'string', enum: ['PORTRAIT', 'LANDSCAPE'], default: 'PORTRAIT' },
                bleedTop: { type: 'number', description: 'Top bleed in mm', default: 3 },
                bleedBottom: { type: 'number', description: 'Bottom bleed in mm', default: 3 },
                bleedInside: { type: 'number', description: 'Inside bleed in mm', default: 3 },
                bleedOutside: { type: 'number', description: 'Outside bleed in mm', default: 3 },
                marginTop: { type: 'number', description: 'Top margin in mm', default: 20 },
                marginBottom: { type: 'number', description: 'Bottom margin in mm', default: 20 },
                marginLeft: { type: 'number', description: 'Left margin in mm', default: 20 },
                marginRight: { type: 'number', description: 'Right margin in mm', default: 20 },
            },
        },
    },
    {
        name: 'open_document',
        description: 'Open an existing document',
        inputSchema: {
            type: 'object',
            properties: {
                filePath: { type: 'string', description: 'Path to the document file' },
            },
            required: ['filePath'],
        },
    },
    {
        name: 'relink_file',
        description: 'Point one existing document link to a replacement file and update it.',
        inputSchema: {
            type: 'object',
            properties: {
                documentId: {type:'integer', description:'ID of the open document'},
                linkId: {type:'integer', description:'ID from open_document linkIssues or validate_document findings'},
                filePath: {type:'string', description:'Full path to the replacement file'}
            },
            required: ['documentId', 'linkId', 'filePath']
        }
    },
    {
        name: 'save_document',
        description: 'Save the active document',
        inputSchema: {
            type: 'object',
            properties: {
                filePath: { type: 'string', description: 'Destination for first save or Save As. Omit to save in place.' },
            },
        },
    },
    {
        name: 'close_document',
        description: 'Close the active document. Use saveOptions to control unsaved-changes behavior.',
        inputSchema: {
            type: 'object',
            properties: {
                saveOptions: {
                    type: 'string',
                    enum: ['ASK', 'SAVE', 'DISCARD'],
                    description: 'What to do with unsaved changes. ASK (default) keeps a modified document open and requests a decision in the MCP response. SAVE saves first. DISCARD throws away changes.',
                    default: 'ASK',
                },
            },
        },
    },

    // =================== DOCUMENT ADVANCED TOOLS ===================
    {
        name: 'preflight_document',
        description: 'Run preflight on the document',
        inputSchema: {
            type: 'object',
            properties: {
                profile: { type: 'string', description: 'Preflight profile name', default: 'Basic' },
                includeWarnings: { type: 'boolean', description: 'Include warnings in report', default: true },
            },
        },
    },
    {
        name: 'zoom_to_page',
        description: 'Zoom to fit page in view',
        inputSchema: {
            type: 'object',
            properties: {
                pageIndex: { type: 'number', description: 'Page index to zoom to' },
                zoomLevel: { type: 'number', description: 'Zoom level (percentage)', default: 100 },
            },
            required: ['pageIndex'],
        },
    },
    {
        name: 'data_merge',
        description: 'Perform data merge operation',
        inputSchema: {
            type: 'object',
            properties: {
                mode: { type: 'string', enum: ['auto','pages','native'], default: 'auto', description: 'Auto uses native Data Merge for placed data fields and fills literal <<field>> pages in place otherwise. Native creates a separate document using the template layout.' },
                dataSource: { type: 'string', description: 'Path to CSV, tab-delimited text or XML with one flat element per record' },
                targetPage: { type: 'integer', minimum: 0, description: 'Zero-based first template page containing <<field>> markers', default: 0 },
                createNewPages: { type: 'boolean', description: 'Duplicate the first template page for records that exceed available template pages', default: false },
                removeUnusedPages: { type: 'boolean', description: 'Remove surplus template pages after the last record', default: false },
            },
            required: ['dataSource'],
        },
    },

    // =================== DOCUMENT ELEMENTS & STYLES ===================
    {
        name: 'get_document_elements',
        description: 'Get all elements in the document',
        inputSchema: {
            type: 'object',
            properties: {
                elementType: { type: 'string', description: 'Type of elements to get (e.g., "all", "text", "graphics", "tables")', default: 'all' },
            },
        },
    },
    {
        name: 'get_document_styles',
        description: 'Get all styles in the document',
        inputSchema: {
            type: 'object',
            properties: {
                styleType: { type: 'string', enum: ['PARAGRAPH', 'CHARACTER', 'OBJECT', 'TABLE', 'CELL'], description: 'Type of styles to get', default: 'PARAGRAPH' },
            },
        },
    },
    {
        name: 'get_document_colors',
        description: 'Get all colors and swatches in the document',
        inputSchema: {
            type: 'object',
            properties: {
                includeSwatches: { type: 'boolean', description: 'Include swatches', default: true },
                includeGradients: { type: 'boolean', description: 'Include gradients', default: true },
                includeTints: { type: 'boolean', description: 'Include tints', default: true },
            },
        },
    },

    // =================== DOCUMENT PREFERENCES ===================
    {
        name: 'get_document_preferences',
        description: 'Get document preferences and settings',
        inputSchema: {
            type: 'object',
            properties: {
                preferenceType: { type: 'string', enum: ['GENERAL', 'GRID', 'GUIDES', 'HYPHENATION', 'STORY', 'TEXT', 'VIEW', 'MARGINS'], description: 'Type of preferences to get', default: 'GENERAL' },
            },
        },
    },
    {
        name: 'set_document_preferences',
        description: 'Set document preferences',
        inputSchema: {
            type: 'object',
            properties: {
                preferenceType: { type: 'string', enum: ['GENERAL', 'GRID', 'GUIDES', 'HYPHENATION', 'STORY', 'TEXT', 'VIEW', 'MARGINS'], description: 'Type of preferences to set' },
                preferences: { type: 'object', description: 'Use keys from get_document_preferences for the group. Numeric lengths are millimeters. Explicit unit strings such as 12 pt are accepted. STORY, HYPHENATION and MARGINS edit document defaults.' },
            },
            required: ['preferenceType', 'preferences'],
        },
    },

    // =================== DOCUMENT STORIES & TEXT ===================
    {
        name: 'get_document_stories',
        description: 'Get all stories in the document',
        inputSchema: {
            type: 'object',
            properties: {
                includeOverset: { type: 'boolean', description: 'Include overset text', default: true },
                includeHidden: { type: 'boolean', description: 'Include hidden text', default: false },
            },
        },
    },
    {
        name: 'find_text_in_document',
        description: 'Find text across the entire document',
        inputSchema: {
            type: 'object',
            properties: {
                searchText: { type: 'string', description: 'Text to search for' },
                replaceText: { type: 'string', description: 'Text to replace with (optional)' },
                caseSensitive: { type: 'boolean', description: 'Case sensitive search', default: false },
                wholeWord: { type: 'boolean', description: 'Whole word search', default: false },
                useRegex: { type: 'boolean', description: 'Use regular expressions', default: false },
            },
            required: ['searchText'],
        },
    },

    // =================== DOCUMENT LAYERS & ORGANIZATION ===================
    {
        name: 'get_document_layers',
        description: 'Get all layers in the document',
        inputSchema: {
            type: 'object',
            properties: {
                includeHidden: { type: 'boolean', description: 'Include hidden layers', default: true },
                includeLocked: { type: 'boolean', description: 'Include locked layers', default: true },
            },
        },
    },
    {
        name: 'organize_document_layers',
        description: 'Organize and clean up document layers',
        inputSchema: {
            type: 'object',
            properties: {
                deleteEmptyLayers: { type: 'boolean', description: 'Delete layers with no objects or guides, retaining at least one layer', default: false },
                mergeSimilarLayers: { type: 'boolean', description: 'Merge names differing by case, whitespace or an English/Russian copy suffix into the original layer, adopting its settings', default: false },
                sortLayers: { type: 'boolean', description: 'Sort layers alphabetically from top to bottom with numeric ordering', default: false },
            },
        },
    },

    // =================== DOCUMENT HYPERLINKS & INTERACTIVITY ===================
    {
        name: 'get_document_hyperlinks',
        description: 'Get all hyperlinks in the document',
        inputSchema: {
            type: 'object',
            properties: {
                includeDestinations: { type: 'boolean', description: 'Include link destinations', default: true },
                includeSources: { type: 'boolean', description: 'Include link sources', default: true },
            },
        },
    },
    {
        name: 'create_document_hyperlink',
        description: 'Create a hyperlink in the document',
        inputSchema: {
            type: 'object',
            properties: {
                sourceText: { type: 'string', description: 'Exact source text to link' },
                sourceStoryId: { type: 'integer', description: 'Restrict source lookup to this story ID' },
                sourceOccurrence: { type: 'integer', minimum: 0, description: 'Zero-based match when source text repeats' },
                destinationStoryId: { type: 'integer', description: 'Story ID for a new text anchor' },
                destinationOccurrence: { type: 'integer', minimum: 0, description: 'Zero-based match for a new text anchor' },
                destination: { type: 'string', description: 'URL, page label, existing text anchor name or exact target text' },
                linkType: { type: 'string', enum: ['URL', 'PAGE', 'TEXT'], description: 'Type of hyperlink', default: 'URL' },
                pageIndex: { type: 'integer', minimum: 0, description: 'Zero-based target page index for PAGE links. May replace destination' },
            },
            required: ['sourceText'],
        },
    },

    // =================== DOCUMENT SECTIONS & NUMBERING ===================
    {
        name: 'get_document_sections',
        description: 'Get all sections in the document',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'create_document_section',
        description: 'Create a new section in the document',
        inputSchema: {
            type: 'object',
            properties: {
                startPage: { type: 'integer', minimum: 0, description: 'Zero-based physical page. An existing section at this page is updated.' },
                includeSectionPrefix: { type: 'boolean', description: 'Include the section prefix in page labels' },
                sectionPrefix: { type: 'string', description: 'Section prefix' },
                startNumber: { type: 'integer', minimum: 1, maximum: 999999, description: 'Starting page number', default: 1 },
                numberingStyle: { type: 'string', enum: ['ARABIC', 'ROMAN_UPPER', 'ROMAN_LOWER', 'LETTER_UPPER', 'LETTER_LOWER'], description: 'Numbering style', default: 'ARABIC' },
            },
            required: ['startPage'],
        },
    },

    // =================== DOCUMENT XML & STRUCTURE ===================
    {
        name: 'get_document_xml_structure',
        description: 'Get XML structure of the document',
        inputSchema: {
            type: 'object',
            properties: {
                includeTags: { type: 'boolean', description: 'Include XML tags', default: true },
                includeElements: { type: 'boolean', description: 'Include XML elements', default: true },
            },
        },
    },
    {
        name: 'export_document_xml',
        description: 'Export document as XML',
        inputSchema: {
            type: 'object',
            properties: {
                filePath: { type: 'string', description: 'Path to save XML file' },
                includeImages: { type: 'boolean', description: 'Include images in export', default: true },
                includeStyles: { type: 'boolean', description: 'Include style information', default: true },
            },
            required: ['filePath'],
        },
    },

    // =================== DOCUMENT CLOUD & COLLABORATION ===================
    {
        name: 'save_document_to_cloud',
        description: 'Save document to Adobe Creative Cloud',
        inputSchema: {
            type: 'object',
            properties: {
                cloudName: { type: 'string', description: 'Adobe cloud path or document name' },
                includeAssets: { type: 'boolean', description: 'Include linked assets', default: true },
            },
            required: ['cloudName'],
        },
    },
    {
        name: 'open_cloud_document',
        description: 'Open a document from Adobe Creative Cloud',
        inputSchema: {
            type: 'object',
            properties: {
                cloudDocumentId: { type: 'string', description: 'Adobe asset reference or cloudDocumentId returned by save_document_to_cloud' },
            },
            required: ['cloudDocumentId'],
        },
    },

    // =================== DOCUMENT GRID & LAYOUT ===================
    {
        name: 'get_document_grid_settings',
        description: 'Get comprehensive grid settings for the document',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'set_document_grid_settings',
        description: 'Set comprehensive grid settings for the document',
        inputSchema: {
            type: 'object',
            properties: {
                documentGrid: { type: 'boolean', description: 'Enable/disable document grid' },
                documentGridColor: { type: 'string', description: 'Document grid color' },
                documentGridIncrement: { type: 'string', description: 'Document grid increment (e.g., "12pt")' },
                documentGridSubdivision: { type: 'number', description: 'Document grid subdivision' },
                baselineGrid: { type: 'boolean', description: 'Enable/disable baseline grid' },
                baselineGridColor: { type: 'string', description: 'Baseline grid color' },
                baselineGridIncrement: { type: 'string', description: 'Baseline grid increment (e.g., "12pt")' },
                baselineGridOffset: { type: 'string', description: 'Baseline grid offset (e.g., "0pt")' },
                baselineGridViewThreshold: { type: 'number', description: 'Baseline grid view threshold' },
                horizontalGridlineDivision: {type:'string', description:'Horizontal grid interval with unit'},
                verticalGridlineDivision: {type:'string', description:'Vertical grid interval with unit'},
                horizontalGridSubdivision: {type:'integer', minimum:1},
                verticalGridSubdivision: {type:'integer', minimum:1},
                snapToDocumentGrid: {type:'boolean', description:'Snap objects to document grid'},
            },
        },
    },
    {
        name: 'get_document_layout_preferences',
        description: 'Get layout preferences and settings for the document',
        inputSchema: { type: 'object', properties: {} },
    },
    {
        name: 'set_document_layout_preferences',
        description: 'Set layout preferences for the document',
        inputSchema: {
            type: 'object',
            properties: {
                adjustLayout: { type: 'boolean', description: 'Enable/disable adjust layout' },
                adjustLayoutMargins: { type: 'boolean', description: 'Enable/disable adjust layout margins' },
                allowLockedObjectsToAdjust: {type:'boolean'},
                allowFontSizeAndLeadingAdjustment: {type:'boolean'},
                imposeFontSizeRestriction: {type:'boolean'},
                minimumFontSize: {type:'number'},
                maximumFontSize: {type:'number'},
                alignDistributeBounds: {type:'string',enum:['ITEM_BOUNDS','MARGIN_BOUNDS','PAGE_BOUNDS','SPREAD_BOUNDS','BLEED_BOUNDS','KEY_OBJECT','ALIGN_TO_SELECTION','ALIGN_TO_PAGE','ALIGN_TO_MARGINS'],description:'Application-wide alignment reference'},
                distributeSpaceAbsolute: {type:'boolean',description:'Application-wide fixed spacing for distribution'},
                distributeSpaceAbsoluteMeasurement: {type:'number',description:'Application-wide distribution spacing in current units'},
                smartGuidePreferences: {type:'boolean',description:'Enable or disable application-wide smart guides'},
            },
        },
    },

    // =================== DOCUMENT VALIDATION & CLEANUP ===================
    {
        name: 'validate_document',
        description: 'Validate document structure and content',
        inputSchema: {
            type: 'object',
            properties: {
                checkLinks: { type: 'boolean', description: 'Check for broken links', default: true },
                checkFonts: { type: 'boolean', description: 'Check for missing fonts', default: true },
                checkImages: { type: 'boolean', description: 'Check for missing images', default: true },
                checkOverset: {type:'boolean', description:'Check stories for overset text', default:true},
                checkStyles: { type: 'boolean', description: 'List paragraph and character styles without direct assignments in story text for review', default: false },
            },
        },
    },
    {
        name: 'cleanup_document',
        description: 'Clean up document (remove unused elements)',
        inputSchema: {
            type: 'object',
            properties: {
                removeUnusedStyles: { type: 'boolean', description: 'Remove unused styles', default: false },
                removeUnusedColors: { type: 'boolean', description: 'Remove unused colors', default: false },
                removeUnusedLayers: { type: 'boolean', description: 'Remove unused layers', default: false },
                removeHiddenElements: { type: 'boolean', description: 'Remove hidden elements', default: false },
            },
        },
    },
];
