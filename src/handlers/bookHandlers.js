import {preflightBook} from './bookPreflight.js';
import {bookOutput} from './bookOutput.js';
import {bookAction} from './bookSession.js';
/**
 * Book management handlers
 */

export class BookHandlers {
    static closeBook(args) {return bookAction('close',args,'Close Book');}
    /**
     * Create a book
     */
    static createBook(args) { return bookAction('create',args,'Create Book'); }

    /**
     * Open a book
     */
    static openBook(args) { return bookAction('open',args,'Open Book'); }

    /**
     * Add a document to a book
     */
    static addDocumentToBook(args) { return bookAction('add',args,'Add Document to Book'); }

    /**
     * Synchronize a book
     */
    static synchronizeBook(args) { return bookAction('synchronize',args,'Synchronize Book'); }

    /**
     * Export a book
     */
    static exportBook(args) {
        return bookOutput('export',args);
    }

    /**
     * Package a book for print
     */
    static packageBook(args) {
        return bookOutput('package',args);
    }

    /**
     * Get book information
     */
    static getBookInfo(args) { return bookAction('info',args,'Get Book Info'); }

    /**
     * List all books
     */
    static listBooks(args) { return bookAction('list',args,'List Books'); }

    /**
     * Repaginate a book
     */
    static repaginateBook(args) { return bookAction('repaginate',args,'Repaginate Book'); }

    /**
     * Update all cross references in a book
     */
    static updateAllCrossReferences(args) { return bookAction('updateAllCrossReferences',args,'Update All Cross References'); }

    /**
     * Update all numbers in a book
     */
    static updateAllNumbers(args) { return bookAction('updateAllNumbers',args,'Update All Numbers'); }

    /**
     * Update chapter and paragraph numbers in a book
     */
    static updateChapterAndParagraphNumbers(args) { return bookAction('updateChapterAndParagraphNumbers',args,'Update Chapter and Paragraph Numbers'); }

    /**
     * Preflight a book
     */
    static preflightBook(args) {
        return preflightBook(args);
    }

    /**
     * Print a book
     */
    static printBook(args) {
        return bookOutput('print',args);
    }

    /**
     * Set book properties
     */
    static setBookProperties(args) { return bookAction('properties',args,'Set Book Properties'); }
}
