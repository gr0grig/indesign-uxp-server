import {exportPDF} from './pdfExport.js';
import {packageDocument} from './packageDocument.js';
import {exportPageImages} from './imageExport.js';
export class ExportHandlers {
    static exportPDF = exportPDF;

    static async exportImages(args) {
        return exportPageImages(args);
    }

    /**
     * Package document for printing
     */
    static packageDocument = packageDocument;
}
