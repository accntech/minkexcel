import { cellAddress, parseAddress, validateRow, validateColumn, columnLetter, XlsxError } from './model-address.js';
export { cellAddress, parseAddress, XlsxError, XlsxLimitError } from './model-address.js';
import { checkStructure, shiftedMerges, validateSplice, moveRows, moveColumns, cloneRow, unmergeMembers } from './structure.js';
import { DefinedNames, Table, protectionHash } from './model-features.js';
import { sharedFormula } from './formula.js';
export * from './model-features.js';
function validateWorksheetName(name) {
    if (!name || name.length > 31 || /[\\/*?:\[\]]/.test(name) || name.startsWith("'") || name.endsWith("'"))
        throw new XlsxError('Invalid or duplicate worksheet name.');
}
function supportedValue(value) {
    if (value === null || value instanceof Date || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean')
        return true;
    if (typeof value !== 'object' || Array.isArray(value))
        return false;
    return 'formula' in value || 'sharedFormula' in value || 'error' in value || 'richText' in value || 'hyperlink' in value;
}
function formulaFillValue(value, first, range, shareType) {
    if (shareType !== 'array')
        return value;
    return first ? { ...value, shareType, ref: range } : value.result ?? null;
}
function formulaResult(results, row, column, start, width) {
    if (typeof results === 'function')
        return results(row, column);
    if (!results)
        return undefined;
    return Array.isArray(results[0]) ? results[row - start.row]?.[column - start.column] : results[(row - start.row) * width + column - start.column];
}
class Styled {
    style = {};
    get fill() { return this.style.fill; }
    set fill(value) { this.style.fill = value; }
    get protection() { return (this.style.protection ??= {}); }
    set protection(value) { this.style.protection = value; }
    get border() {
        return (this.style.border ??= {});
    }
    set border(value) {
        this.style.border = value;
    }
    get font() {
        return (this.style.font ??= {});
    }
    set font(value) {
        this.style.font = value;
    }
    get alignment() {
        return (this.style.alignment ??= {});
    }
    set alignment(value) {
        this.style.alignment = value;
    }
    get numFmt() {
        return this.style.numFmt ?? 'General';
    }
    set numFmt(value) {
        this.style.numFmt = value;
    }
}
export class Column extends Styled {
    number;
    sheet;
    width;
    key;
    header;
    hidden = false;
    outlineLevel = 0;
    get collapsed() { return this.outlineLevel > 0 && this.outlineLevel >= (this.sheet?.properties.outlineLevelCol ?? 0); }
    constructor(number, sheet) {
        super();
        this.number = number;
        this.sheet = sheet;
        columnLetter(number);
    }
    get letter() {
        return columnLetter(this.number);
    }
    eachCell(options, callback) {
        if (!this.sheet)
            throw new XlsxError('Column iteration requires an owning worksheet.');
        const visit = typeof options === 'function' ? options : callback;
        if (typeof options !== 'function' && options.includeEmpty) {
            const last = this.sheet.rowCount;
            for (let row = 1; row <= last; row++)
                visit(this.sheet.getCell(row, this.number), row);
        }
        else {
            for (const [number, row] of [...this.sheet.rows].sort(([a], [b]) => a - b)) {
                const cell = row.cells.get(this.number);
                if (cell && cell.value !== null)
                    visit(cell, number);
            }
        }
    }
}
export class Cell extends Styled {
    row;
    column;
    content = null;
    master;
    dataValidation;
    note;
    get protection() { return (this.style.protection ??= { ...this.resolvedStyle.protection }); }
    set protection(value) { this.style.protection = value; }
    get hyperlink() { const value = this.value; return value && typeof value === 'object' && 'hyperlink' in value ? value.hyperlink : undefined; }
    get fullAddress() { return { sheetName: this.row.sheet.name, address: this.address }; }
    get names() { return this.row.sheet.workbook?.definedNames.getNamesEx(this.fullAddress) ?? []; }
    set names(names) { this.row.sheet.workbook?.definedNames.removeAllNames(this.fullAddress); for (const name of names)
        this.addName(name); }
    get name() { return this.names[0]; }
    set name(name) { this.names = name === undefined ? [] : [name]; }
    addName(name) { if (!this.row.sheet.workbook)
        throw new XlsxError('Named cells require an owning workbook.'); this.row.sheet.workbook.definedNames.addEx(this.fullAddress, name); }
    removeName(name) { this.row.sheet.workbook?.definedNames.removeEx(this.fullAddress, name); }
    removeAllNames() { this.row.sheet.workbook?.definedNames.removeAllNames(this.fullAddress); }
    constructor(row, column) {
        super();
        this.row = row;
        this.column = column;
    }
    get address() {
        return cellAddress(this.row.number, this.column);
    }
    get value() {
        return this.master ? this.master.value : this.content;
    }
    set value(value) {
        if (this.master)
            this.master.value = value;
        else
            this.content = value;
    }
    get text() {
        const value = this.value;
        if (value === null)
            return '';
        if (typeof value !== 'object' || value instanceof Date)
            return String(value);
        if ('richText' in value)
            return value.richText.map(run => run.text).join('');
        if ('hyperlink' in value)
            return value.text;
        if ('error' in value)
            return value.error;
        return typeof value.result === 'object' ? value.result.error : String(value.result ?? '');
    }
    get resolvedStyle() {
        return {
            ...this.row.sheet.getColumn(this.column).style,
            ...this.row.style,
            ...this.master?.style,
            ...this.style
        };
    }
    get border() {
        return (this.style.border ??= structuredClone(this.resolvedStyle.border ?? {}));
    }
    set border(value) {
        this.style.border = value;
    }
    get font() {
        return (this.style.font ??= { ...this.resolvedStyle.font });
    }
    set font(value) {
        this.style.font = value;
    }
    get alignment() {
        return (this.style.alignment ??= { ...this.resolvedStyle.alignment });
    }
    set alignment(value) {
        this.style.alignment = value;
    }
    get numFmt() {
        return this.resolvedStyle.numFmt ?? 'General';
    }
    set numFmt(value) {
        this.style.numFmt = value;
    }
    get fill() { return this.resolvedStyle.fill; }
    set fill(value) { this.style.fill = value; }
}
export class Row extends Styled {
    sheet;
    number;
    cells = new Map();
    height;
    hidden = false;
    outlineLevel = 0;
    get collapsed() { return this.outlineLevel > 0 && this.outlineLevel >= (this.sheet.properties.outlineLevelRow ?? 0); }
    addPageBreak() { if (!this.sheet.rowBreaks.some(item => item.id === this.number))
        this.sheet.rowBreaks.push({ id: this.number, max: 16_383, man: true }); }
    constructor(sheet, number) {
        super();
        this.sheet = sheet;
        this.number = number;
        validateRow(number);
    }
    get cellCount() {
        return Math.max(0, ...this.cells.keys());
    }
    getCell(column) {
        if (typeof column === 'string')
            column = this.sheet.getColumn(column).number;
        validateColumn(column);
        let cell = this.cells.get(column);
        if (!cell) {
            cell = new Cell(this, column);
            this.cells.set(column, cell);
        }
        return cell;
    }
    set values(values) {
        if (Array.isArray(values)) {
            this.replaceArrayValues(values);
            return;
        }
        const entries = [...this.sheet.columnDefinitions].filter(([, column]) => column.key !== undefined && Object.hasOwn(values, column.key)).map(([number, column]) => [number, values[column.key]]);
        for (const [, value] of entries)
            if (value !== undefined && !supportedValue(value))
                throw new XlsxError('Unsupported cell value.');
        this.cells.clear();
        for (const [number, value] of entries)
            if (value !== undefined && value !== null)
                this.getCell(number).value = value;
    }
    replaceArrayValues(values) {
        // Snapshot getters once, without allocating a tuple for every cell.
        const snapshot = values.slice();
        for (const value of snapshot)
            if (value !== undefined && !supportedValue(value))
                throw new XlsxError('Unsupported cell value.');
        this.cells.clear();
        for (let index = 0; index < snapshot.length; index++) {
            const value = snapshot[index];
            if (value !== undefined && value !== null)
                this.getCell(index + 1).value = value;
        }
    }
    get values() {
        const values = [];
        for (const [column, cell] of this.cells)
            if (cell.value !== null)
                values[column] = cell.value;
        return values;
    }
    get actualCellCount() { let count = 0; for (const cell of this.cells.values())
        if (cell.value !== null)
            count++; return count; }
    eachCell(options, callback) {
        const visit = typeof options === 'function' ? options : callback;
        if (typeof options !== 'function' && options.includeEmpty) {
            const last = this.cellCount;
            for (let column = 1; column <= last; column++)
                visit(this.getCell(column), column);
            return;
        }
        for (const [column, cell] of [...this.cells].sort(([a], [b]) => a - b))
            if (cell.value !== null)
                visit(cell, column);
    }
}
export class Worksheet {
    workbook;
    id;
    sheetName = '';
    get name() { return this.sheetName; }
    set name(name) {
        validateWorksheetName(name);
        if (this.workbook?.worksheets.some(sheet => sheet !== this && sheet.name.toLowerCase() === name.toLowerCase()))
            throw new XlsxError('Invalid or duplicate worksheet name.');
        if (this.sheetName && this.sheetName !== name)
            checkStructure(this);
        this.sheetName = name;
    }
    lastRow = 0;
    rows = new Map();
    columnDefinitions = new Map();
    merges = [];
    views;
    pageSetup;
    headerFooter = {};
    properties;
    state;
    tables = new Map();
    conditionalFormattings = [];
    images = [];
    backgroundImageId;
    sheetProtection;
    rowBreaks = [];
    colBreaks = [];
    autoFilter;
    constructor(name, options = {}, workbook, id = 0) {
        this.workbook = workbook;
        this.id = id;
        this.name = name;
        this.views = options.views;
        this.pageSetup = options.pageSetup ?? {};
        this.headerFooter = options.headerFooter ?? {};
        this.properties = options.properties ?? {};
        this.state = options.state ?? 'visible';
    }
    get rowCount() {
        return this.lastRow;
    }
    get actualRowCount() {
        let count = 0;
        for (const row of this.rows.values())
            if ([...row.cells.values()].some((cell) => cell.value !== null))
                count++;
        return count;
    }
    get columnCount() {
        let count = 0;
        for (const row of this.rows.values())
            count = Math.max(count, row.cellCount);
        return count;
    }
    getRow(number) {
        validateRow(number);
        let row = this.rows.get(number);
        if (!row) {
            row = new Row(this, number);
            this.rows.set(number, row);
            this.lastRow = Math.max(this.lastRow, number);
        }
        return row;
    }
    addRow(values) {
        const row = this.getRow(this.rowCount + 1);
        row.values = values;
        return row;
    }
    getCell(address, column) {
        const position = typeof address === 'string'
            ? parseAddress(address)
            : { row: address, column: column };
        return this.getRow(position.row).getCell(position.column);
    }
    getColumn(number) {
        if (typeof number === 'string') {
            const keyed = [...this.columnDefinitions.values()].find(column => column.key === number);
            if (keyed)
                return keyed;
            number = parseAddress(number + '1').column;
        }
        let column = this.columnDefinitions.get(number);
        if (!column) {
            column = new Column(number, this);
            this.columnDefinitions.set(number, column);
        }
        return column;
    }
    get columns() { return [...this.columnDefinitions.values()].sort((a, b) => a.number - b.number); }
    set columns(columns) {
        this.columnDefinitions.clear();
        columns.forEach((definition, index) => {
            const column = this.getColumn(index + 1);
            Object.assign(column, definition);
            if (definition.header !== undefined) {
                const headers = Array.isArray(definition.header) ? definition.header : [definition.header];
                headers.forEach((header, row) => { this.getCell(row + 1, index + 1).value = header; });
            }
        });
    }
    eachRow(options, callback) {
        const visit = typeof options === 'function' ? options : callback;
        if (typeof options !== 'function' && options.includeEmpty) {
            const last = this.rowCount;
            for (let row = 1; row <= last; row++)
                visit(this.getRow(row), row);
            return;
        }
        for (const [number, row] of [...this.rows].sort(([a], [b]) => a - b))
            if (row.values.length > 0)
                visit(row, number);
    }
    addRows(rows) { return rows.map(values => this.addRow(values)); }
    get actualColumnCount() { const columns = new Set(); for (const row of this.rows.values())
        for (const [column, cell] of row.cells)
            if (cell.value !== null)
                columns.add(column); return columns.size; }
    insertRow(position, values) { this.spliceRows(position, 0, values); return this.getRow(position); }
    insertRows(position, values) { this.spliceRows(position, 0, ...values); return values.map((_, index) => this.getRow(position + index)); }
    spliceRows(start, count, ...inserts) {
        validateSplice(start, count, 1_048_576);
        checkStructure(this);
        const merges = shiftedMerges(this, 'row', start, count, inserts.length);
        const prepared = inserts.map((values, index) => { const row = new Row(this, start + index); row.values = values; return row; });
        this.lastRow = moveRows(this, start, count, inserts.length);
        this.merges.splice(0, this.merges.length, ...merges);
        for (const row of prepared) {
            this.rows.set(row.number, row);
            this.lastRow = Math.max(this.lastRow, row.number);
        }
    }
    spliceColumns(start, count, ...inserts) {
        validateSplice(start, count, 16_384);
        checkStructure(this);
        const merges = shiftedMerges(this, 'column', start, count, inserts.length);
        for (const column of inserts) {
            if (column.length)
                validateRow(column.length);
            for (const value of column)
                if (value !== undefined && !supportedValue(value))
                    throw new XlsxError('Unsupported cell value.');
        }
        moveColumns(this, start, count, inserts.length);
        this.merges.splice(0, this.merges.length, ...merges);
        inserts.forEach((column, index) => column.forEach((value, row) => { if (value !== undefined)
            this.getCell(row + 1, start + index).value = value; }));
    }
    duplicateRow(number, count, insert = false) {
        if (!Number.isInteger(count) || count < 0)
            throw new XlsxError('Invalid duplicate count.');
        checkStructure(this);
        const source = this.getRow(number);
        this.spliceRows(number + 1, insert ? 0 : count, ...Array.from({ length: count }, () => []));
        for (let index = 1; index <= count; index++)
            cloneRow(source, this.getRow(number + index));
    }
    unMergeCells(range) {
        const [first, last = first] = range.split(':').map(parseAddress);
        for (let index = this.merges.length - 1; index >= 0; index--) {
            const [a, b] = this.merges[index].split(':').map(parseAddress);
            if (a.row > last.row || b.row < first.row || a.column > last.column || b.column < first.column)
                continue;
            unmergeMembers(this, a, b);
            this.merges.splice(index, 1);
        }
    }
    addConditionalFormatting(format) { this.conditionalFormattings.push(format); }
    removeConditionalFormatting(index) { if (index === undefined)
        this.conditionalFormattings = [];
    else
        this.conditionalFormattings.splice(index, 1); }
    addTable(model) {
        const sheets = this.workbook?.worksheets ?? [this];
        if (sheets.some(sheet => [...sheet.tables.keys()].some(name => name.toLowerCase() === model.name.toLowerCase())))
            throw new XlsxError('Duplicate table name.');
        const table = new Table(this, model);
        this.tables.set(model.name, table);
        return table;
    }
    getTable(name) { return this.tables.get(name); }
    getTables() { return [...this.tables.values()]; }
    removeTable(name) { this.tables.delete(name); }
    addImage(imageId, range) { this.checkImage(imageId); this.images.push({ imageId, range }); }
    getImages() { return this.images; }
    addBackgroundImage(imageId) { this.checkImage(imageId); this.backgroundImageId = imageId; }
    getBackgroundImageId() { return this.backgroundImageId; }
    checkImage(imageId) { if (!this.workbook?.getImage(imageId))
        throw new XlsxError('Unknown workbook image.'); }
    async protect(password, options = {}) { this.sheetProtection = await protectionHash(password, options); }
    unprotect() { this.sheetProtection = undefined; }
    fillFormula(range, formula, results, shareType = 'shared') {
        const [start, end = start] = range.split(':').map(parseAddress);
        const translate = sharedFormula(formula, start);
        if (start.row > end.row || start.column > end.column)
            throw new XlsxError('Invalid formula range.');
        const width = end.column - start.column + 1;
        for (let row = start.row; row <= end.row; row++)
            for (let column = start.column; column <= end.column; column++) {
                const result = formulaResult(results, row, column, start, width);
                const cache = result === undefined ? {} : { result };
                const value = { formula: translate({ row, column }), ...cache };
                this.getCell(row, column).value = formulaFillValue(value, row === start.row && column === start.column, range, shareType);
            }
    }
    mergeCells(range, left, bottom, right) {
        const [start, end] = typeof range === 'string'
            ? range.split(':').map(parseAddress)
            : [
                { row: range, column: left },
                { row: bottom, column: right }
            ];
        if (!end || start.row > end.row || start.column > end.column)
            throw new XlsxError('Invalid merge range.');
        const master = this.getCell(start.row, start.column);
        for (let row = start.row; row <= end.row; row++)
            for (let column = start.column; column <= end.column; column++) {
                const cell = this.getCell(row, column);
                if (cell.master ||
                    (cell === master &&
                        this.merges.some((merge) => merge.startsWith(master.address + ':'))))
                    throw new XlsxError('Overlapping merge ranges.');
                if (cell !== master)
                    cell.master = master;
            }
        this.merges.push(`${master.address}:${cellAddress(end.row, end.column)}`);
    }
}
export class Workbook {
    worksheets = [];
    nextSheetId = 1;
    definedNames = new DefinedNames();
    media = [];
    theme;
    properties = {};
    views = [];
    lastPrinted;
    title;
    subject;
    description;
    keywords;
    category;
    company;
    manager;
    addImage(image) {
        if (!['png', 'jpeg', 'gif'].includes(image.extension) || (!image.buffer && !image.base64))
            throw new XlsxError('Invalid workbook image.');
        this.media.push(image);
        return this.media.length - 1;
    }
    getImage(id) { return this.media[id]; }
    getWorksheetById(id) { return this.worksheets.find(sheet => sheet.id === id); }
    removeWorksheet(id) { const index = this.worksheets.findIndex(sheet => sheet.id === id); if (index >= 0) {
        checkStructure(this.worksheets[index]);
        this.worksheets.splice(index, 1);
    } }
    eachSheet(callback) { this.worksheets.forEach(sheet => callback(sheet, sheet.id)); }
    creator = 'MinkExcel';
    lastModifiedBy;
    created = new Date();
    modified = this.created;
    calcProperties = { fullCalcOnLoad: true };
    addWorksheet(name, options) {
        if (!name ||
            name.length > 31 ||
            /[\\/*?:\[\]]/.test(name) ||
            name.startsWith("'") ||
            name.endsWith("'") ||
            this.worksheets.some((sheet) => sheet.name.toLowerCase() === name.toLowerCase()))
            throw new XlsxError('Invalid or duplicate worksheet name.');
        for (const sheet of this.worksheets)
            this.nextSheetId = Math.max(this.nextSheetId, sheet.id + 1);
        const sheet = new Worksheet(name, options, this, this.nextSheetId++);
        this.worksheets.push(sheet);
        return sheet;
    }
    getWorksheet(name) {
        return typeof name === 'number'
            ? Number.isInteger(name) && name > 0 ? this.worksheets[name - 1] : undefined
            : this.worksheets.find((sheet) => sheet.name === name);
    }
}
