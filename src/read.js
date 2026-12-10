import { isCompoundFile } from './compound-file.js';
import { serialDate } from './date-format.js';
import { readXls } from './xls.js';
import { validateSheetId, validateSheetState } from './workbook-state.js';
import { validateImportLimit } from './limits.js';
import { validateTheme } from './theme.js';
import { readStyleTable, parseFont } from './styles.js';
import { readRowPresentation, readWorksheetPresentation, readWorkbookPresentation } from './presentation.js';
import { readWorksheetFeatures } from './features.js';
import { sharedFormula } from './formula.js';
import { ZipArchive } from './zip.js';
import { checkpoint } from './async.js';
import { Workbook, XlsxError, XlsxLimitError, parseAddress } from './model.js';
import { child, children, decodeExcelText, parseXml, stringText } from './xml.js';
import { templates, valueKey, metadataKey, presentationKey, workbookPresentationKey } from './template.js';
const defaultLimits = {
    fileBytes: 5 * 1024 * 1024,
    entries: 1_000,
    entryBytes: 20 * 1024 * 1024,
    totalBytes: 50 * 1024 * 1024,
    compressionRatio: 200,
    rows: 10_000,
    columns: 100,
    cells: 100_000
};
/** Resolve only package-local targets; no filesystem reads or network requests. */
function targetPath(owner, target) {
    if (!target || /[\\:#?]/.test(target))
        throw new XlsxError('Invalid workbook relationship target.');
    const parts = (target.startsWith('/') ? target.slice(1) : owner.slice(0, owner.lastIndexOf('/') + 1) + target).split('/');
    const resolved = [];
    for (const part of parts) {
        if (part === '..') {
            if (!resolved.length)
                throw new XlsxError('Workbook relationship leaves the archive.');
            resolved.pop();
        }
        else if (part && part !== '.')
            resolved.push(part);
    }
    return resolved.join('/');
}
function relsPath(owner) {
    const slash = owner.lastIndexOf('/');
    return owner.slice(0, slash + 1) + '_rels/' + owner.slice(slash + 1) + '.rels';
}
function relationships(root, owner) {
    if (root.name !== 'Relationships')
        throw new XlsxError('Invalid workbook relationships.');
    return children(root, 'Relationship')
        .filter((entry) => entry.attributes.TargetMode !== 'External')
        .map((entry) => ({
        id: entry.attributes.Id,
        type: entry.attributes.Type,
        target: targetPath(owner, entry.attributes.Target)
    }));
}
function isoDate(text) {
    const date = new Date(text);
    if (!Number.isFinite(date.getTime()))
        throw new XlsxError('Invalid date cell.');
    return date;
}
function sharedString(raw, strings) {
    const index = Number(raw);
    if (raw === undefined || !Number.isInteger(index) || index < 0 || index >= strings.length)
        throw new XlsxError('Invalid shared-string index.');
    return strings[index];
}
function numberValue(raw) {
    if (raw === undefined || raw === '')
        return null;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new XlsxError('Invalid numeric cell.');
    return value;
}
function scalarValue(node, context) {
    const raw = child(node, 'v')?.text;
    switch (node.attributes.t) {
        case 'inlineStr': {
            const inline = child(node, 'is');
            return inline ? richString(inline, context.presentation) : '';
        }
        case 's': return sharedString(raw, context.strings);
        case 'str': return decodeExcelText(raw ?? '');
        case 'b':
            if (raw !== '0' && raw !== '1')
                throw new XlsxError('Invalid boolean cell.');
            return raw === '1';
        case 'e': return { error: raw ?? '#VALUE!' };
        case 'd': return isoDate(raw ?? '');
        case 'n':
        case undefined: return numberValue(raw);
        default: throw new XlsxError('Unsupported workbook cell type.');
    }
}
function cellValue(node, context) {
    const value = scalarValue(node, context);
    const formula = child(node, 'f');
    if (formula) {
        const grouping = context.presentation && formula.attributes.t === 'array' ? { shareType: 'array', ref: formula.attributes.ref } : {};
        if (value === null || value instanceof Date)
            return { formula: formula.text, ...grouping };
        return { formula: formula.text, ...grouping, result: value };
    }
    if (typeof value === 'number' && context.dateStyles[Number(node.attributes.s ?? 0)])
        return serialDate(value, context.date1904);
    return value;
}
function validateReadOptions(options) {
    if (options.validationMetadata !== undefined && typeof options.validationMetadata !== 'boolean')
        throw new XlsxError('validationMetadata must be a boolean.');
    if (options.sheetSelection !== undefined) {
        const selectionError = 'sheetSelection must be an array of worksheet names or zero-based indexes.';
        if (!Array.isArray(options.sheetSelection))
            throw new XlsxError(selectionError);
        for (const item of options.sheetSelection)
            if (typeof item !== 'string' && (!Number.isSafeInteger(item) || item < 0))
                throw new XlsxError(selectionError);
        if (options.preservePresentation || options.preserveTemplate)
            throw new XlsxError('sheetSelection cannot be combined with workbook preservation.');
    }
}

function importLimits(bytes, options) {
    if (options.preservePresentation !== undefined && typeof options.preservePresentation !== 'boolean')
        throw new XlsxError('preservePresentation must be a boolean.');
    if (options.preservePresentation && options.preserveTemplate)
        throw new XlsxError('Choose preservePresentation or preserveTemplate, not both.');
    if (options.preserveTemplate !== undefined && typeof options.preserveTemplate !== 'boolean')
        throw new XlsxError('preserveTemplate must be a boolean.');
    const limits = { ...defaultLimits };
    for (const key of Object.keys(defaultLimits)) {
        const value = options[key];
        if (value === undefined)
            continue;
        validateImportLimit(key, value);
        limits[key] = value;
    }
    if (bytes.byteLength > limits.fileBytes)
        throw new XlsxLimitError(`File exceeds the ${limits.fileBytes} bytes import limit.`);
    return limits;
}
class ImportContext {
    limits;
    preserve;
    signal;
    presentation;
    validationMetadata;
    sheetSelection;
    zip;
    parts = new Map();
    sources = new Map();
    remaining;
    expandedFormulaCharacters = 0;
    constructor(bytes, limits, preserve, signal, presentation = false, options = {}) {
        this.limits = limits;
        this.preserve = preserve;
        this.signal = signal;
        this.presentation = presentation;
        this.validationMetadata = options.validationMetadata;
        this.sheetSelection = options.sheetSelection;
        this.zip = new ZipArchive(bytes, limits);
        this.remaining = limits.totalBytes;
    }
    reserveFormula(formula) {
        this.expandedFormulaCharacters += formula.length;
        if (this.expandedFormulaCharacters > this.limits.totalBytes)
            throw new XlsxLimitError('Expanded shared formula text exceeds the totalBytes import limit.');
    }
    async readBytes(path) {
        const cached = this.parts.get(path);
        if (cached)
            return cached;
        const data = await this.zip.read(path, Math.min(this.limits.entryBytes, this.remaining), this.signal);
        this.remaining -= data.length;
        if (this.preserve)
            this.parts.set(path, data.slice());
        return data;
    }
    async readPart(path, onClose) {
        const source = new TextDecoder('utf-8', { fatal: true }).decode(await this.readBytes(path));
        if (this.preserve)
            this.sources.set(path, source.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n'));
        return parseXml(source, onClose, this.preserve);
    }
    retainedPart(path, document) {
        const source = this.sources.get(path);
        if (source === undefined)
            throw new XlsxError('Missing retained template XML.');
        return { path, xml: source, document };
    }
}
async function sharedStrings(rels, context) {
    const relation = rels.find((entry) => entry.type.endsWith('/sharedStrings'));
    if (!relation)
        return [];
    const strings = [];
    const document = await context.readPart(relation.target, (node, parent, depth) => {
        if (node.name !== 'si' || parent?.name !== 'sst' || depth !== 1)
            return false;
        strings.push(richString(node, context.presentation));
        return true;
    });
    if (document.name !== 'sst')
        throw new XlsxError('Invalid shared-string document.');
    return strings;
}
async function styleInformation(rels, context) {
    const relation = rels.find(entry => entry.type.endsWith('/styles'));
    if (!relation)
        return { styles: [], differentialStyles: [], dateStyles: [] };
    return readStyleTable(await context.readPart(relation.target));
}
function richString(node, presentation) {
    const runs = node.children.filter(entry => entry.name === 't' || entry.name === 'r');
    if (!presentation || !runs.some(run => run.name === 'r'))
        return stringText(node);
    return { richText: runs.map(run => {
            if (run.name === 't')
                return { text: decodeExcelText(run.text) };
            const properties = child(run, 'rPr');
            return { text: stringText(run), ...(properties ? { font: parseFont(properties) } : {}) };
        }) };
}
function worksheetRelation(node, rels) {
    // Namespace prefixes can differ between producers; match ids by local name.
    const id = Object.entries(node.attributes).find(([name]) => name.includes(':') && name.split(':').at(-1) === 'id')?.[1];
    const relation = rels.find((entry) => entry.id === id && entry.type.endsWith('/worksheet'));
    if (!relation)
        throw new XlsxError('Missing worksheet relationship.');
    return relation;
}
function sharedRange(ref) {
    try {
        const range = ref.split(':');
        if (range.length > 2)
            throw new Error();
        const start = parseAddress(range[0]), end = parseAddress(range[1] ?? range[0]);
        if (start.row > end.row || start.column > end.column)
            throw new Error();
        return { start, end };
    }
    catch {
        throw new XlsxError('Invalid shared formula range.');
    }
}
function inSharedRange(cell, range) {
    return cell.row.number >= range.start.row && cell.row.number <= range.end.row &&
        cell.column >= range.start.column && cell.column <= range.end.column;
}
class WorksheetReader {
    sheet;
    context;
    cells;
    rows = new Map();
    values = new Map();
    sharedFormulas = new Map();
    previousRow = 0;
    maximumColumn = 0;
    constructor(sheet, context, cells) {
        this.sheet = sheet;
        this.context = context;
        this.cells = cells;
    }
    checkExtent(row) {
        const limit = this.context.limits.cells;
        if (row * Math.max(this.maximumColumn, 1) > limit)
            throw new XlsxLimitError(`The worksheet exceeds the ${limit}-cell limit.`);
    }
    cellAddress(node, row, previousColumn) {
        const address = node.attributes.r ? parseAddress(node.attributes.r) : { row, column: previousColumn + 1 };
        if (address.row !== row || address.column <= previousColumn)
            throw new XlsxError('Invalid worksheet cell order.');
        if (address.column > this.context.limits.columns)
            throw new XlsxLimitError(`The worksheet exceeds the ${this.context.limits.columns}-column limit.`);
        this.maximumColumn = Math.max(this.maximumColumn, address.column);
        this.checkExtent(row);
        return address;
    }
    readRow(node) {
        const number = node.attributes.r === undefined ? this.previousRow + 1 : Number(node.attributes.r);
        if (number <= this.previousRow)
            throw new XlsxError('Invalid worksheet row order.');
        if (number - 1 > this.context.limits.rows)
            throw new XlsxLimitError(`The worksheet exceeds the ${this.context.limits.rows}-row limit.`);
        this.checkExtent(number);
        this.previousRow = number;
        const row = this.sheet.getRow(number);
        if (this.context.presentation)
            readRowPresentation(row, node, this.cells.styles);
        const retained = this.context.preserve ? new Map() : undefined;
        let previousColumn = 0;
        for (const cellNode of children(node, 'c')) {
            const address = this.cellAddress(cellNode, number, previousColumn);
            previousColumn = address.column;
            const cell = row.getCell(address.column);
            cell.value = cellValue(cellNode, this.cells);
            if (this.context.validationMetadata && cell.value instanceof Date && cellNode.attributes.t !== 'd')
                cell.importDateSerial = Number(child(cellNode, 'v')?.text);
            if (this.context.presentation && cellNode.attributes.s !== undefined)
                cell.style = structuredClone(this.cells.styles[Number(cellNode.attributes.s)] ?? {});
            else if (this.context.validationMetadata) {
                const format = this.cells.styles[Number(cellNode.attributes.s ?? 0)]?.numFmt;
                if (format)
                    cell.numFmt = format;
            }
            this.collectSharedFormula(cell, cellNode);
            if (retained) {
                retained.set(address.column, cellNode);
                this.values.set(cell.address, valueKey(cell.value));
            }
        }
        if (retained)
            this.rows.set(number, { node, cells: retained });
    }
    async read(path) {
        const retained = this.context.signal || this.context.preserve || this.context.presentation;
        // Value-only imports consume completed rows without retaining the XML tree.
        const visit = (node, parent, depth) => {
            if (node.name !== 'row' || parent?.name !== 'sheetData' || depth !== 2)
                return false;
            this.readRow(node);
            return true;
        };
        const document = await this.context.readPart(path, retained ? undefined : visit);
        if (document.name !== 'worksheet')
            throw new XlsxError('Invalid worksheet document.');
        const data = children(document, 'sheetData');
        if (data.length !== 1)
            throw new XlsxError('Invalid or missing worksheet data.');
        if (retained)
            await this.readRows(data[0]);
        await this.resolveSharedFormulas();
        if (this.context.presentation) {
            readWorksheetPresentation(this.sheet, document, this.cells.styles, this.context.limits);
            await readWorksheetFeatures(this.sheet.workbook, this.sheet, document, path, {
                readXml: (part) => this.context.readPart(part), readBytes: (part) => this.context.readBytes(part),
                resolveTarget: targetPath, hasPart: (part) => this.context.zip.names().includes(part),
                differentialStyles: this.cells.differentialStyles, limits: this.context.limits
            });
        }
        return document;
    }
    collectSharedFormula(cell, node) {
        const formula = child(node, 'f');
        if (formula?.attributes.t !== 'shared')
            return;
        const raw = formula.attributes.si;
        const index = Number(raw);
        if (raw === undefined || !/^\d+$/.test(raw) || !Number.isSafeInteger(index) || index > 0xffffffff)
            throw new XlsxError('Invalid shared formula index.');
        let group = this.sharedFormulas.get(index);
        if (!group)
            this.sharedFormulas.set(index, group = { followers: [] });
        if (formula.attributes.ref === undefined) {
            group.followers.push(cell);
            return;
        }
        if (group.master)
            throw new XlsxError('Duplicate shared formula master.');
        if (!formula.text || !formula.attributes.ref)
            throw new XlsxError('Invalid shared formula master.');
        group.master = cell;
        group.range = formula.attributes.ref;
    }
    async resolveSharedFormulas() {
        let count = 0;
        for (const group of this.sharedFormulas.values()) {
            const master = group.master;
            if (!master)
                throw new XlsxError('Missing shared formula master.');
            const value = master.value;
            const translate = sharedFormula(value.formula, { row: master.row.number, column: master.column });
            const range = sharedRange(group.range);
            for (const cell of [master, ...group.followers]) {
                if (count++ % 128 === 0)
                    await checkpoint(this.context.signal);
                const position = { row: cell.row.number, column: cell.column };
                if (!inSharedRange(cell, range))
                    throw new XlsxError('Cell outside shared formula range.');
                if (cell === master)
                    continue;
                const formula = translate(position);
                this.setSharedFormula(cell, formula);
            }
        }
    }
    setSharedFormula(cell, formula) {
        this.context.reserveFormula(formula);
        cell.value = { ...cell.value, formula };
        if (this.context.preserve)
            this.values.set(cell.address, valueKey(cell.value));
    }
    async readRows(data) {
        for (const node of children(data, 'row')) {
            if (this.previousRow % 256 === 0)
                await checkpoint(this.context.signal);
            this.readRow(node);
        }
    }
}
function coreMetadata(book, document) {
    for (const key of ['title', 'subject', 'description', 'keywords', 'category']) {
        const value = child(document, key)?.text;
        if (value !== undefined)
            book[key] = value;
    }
    const printed = child(document, 'lastPrinted')?.text;
    if (printed)
        book.lastPrinted = isoDate(printed);
    book.creator = child(document, 'creator')?.text ?? book.creator;
    book.lastModifiedBy = child(document, 'lastModifiedBy')?.text;
    for (const name of ['created', 'modified']) {
        const text = child(document, name)?.text;
        if (!text)
            continue;
        const date = new Date(text);
        if (!Number.isFinite(date.getTime()))
            throw new XlsxError('Invalid template metadata date.');
        book[name] = date;
    }
}
async function retainTemplate(book, sheets, cells, workbook, rootRels, context) {
    const relation = rootRels.find((entry) => entry.type.endsWith('/core-properties'));
    let core;
    if (relation) {
        const document = await context.readPart(relation.target);
        core = context.retainedPart(relation.target, document);
        coreMetadata(book, document);
    }
    // Validate CRCs for every retained part, including binary media and comments.
    for (const name of context.zip.names())
        await context.readBytes(name);
    templates.set(book, {
        parts: context.parts, sheets, date1904: cells.date1904, dateStyles: cells.dateStyles,
        workbook, core, metadata: metadataKey(book), calculation: JSON.stringify(book.calcProperties), bookPresentation: workbookPresentationKey(book)
    });
}
async function editableMetadata(book, document, rels, rootRels, context) {
    readWorkbookPresentation(book, document);
    const theme = rels.find(entry => entry.type.endsWith('/theme'));
    if (theme)
        book.theme = validateTheme(new TextDecoder('utf-8', { fatal: true }).decode(await context.readBytes(theme.target)));
    const core = rootRels.find(entry => entry.type.endsWith('/core-properties'));
    if (core)
        coreMetadata(book, await context.readPart(core.target));
    const app = rootRels.find(entry => entry.type.endsWith('/extended-properties'));
    if (app) {
        const properties = await context.readPart(app.target);
        book.company = child(properties, 'Company')?.text;
        book.manager = child(properties, 'Manager')?.text;
    }
    const calc = child(document, 'calcPr')?.attributes.fullCalcOnLoad;
    if (calc !== undefined)
        book.calcProperties.fullCalcOnLoad = calc === '1' || calc === 'true';
}
async function importWorkbook(context) {
    const rootRels = relationships(await context.readPart('_rels/.rels'), '');
    const workbookRel = rootRels.find((entry) => entry.type.endsWith('/officeDocument'));
    if (!workbookRel)
        throw new XlsxError('Missing workbook relationship.');
    const document = await context.readPart(workbookRel.target);
    if (document.name !== 'workbook')
        throw new XlsxError('Invalid workbook document.');
    const rels = relationships(await context.readPart(relsPath(workbookRel.target)), workbookRel.target);
    const cells = {
        strings: await sharedStrings(rels, context),
        ...await styleInformation(rels, context),
        presentation: context.presentation,
        date1904: ['1', 'true'].includes(child(document, 'workbookPr')?.attributes.date1904 ?? '')
    };
    const book = new Workbook();
    if (context.presentation || context.validationMetadata)
        book.properties.date1904 = cells.date1904;
    const retainedSheets = [];
    const sheets = child(document, 'sheets');
    if (!sheets)
        throw new XlsxError('Missing workbook sheets.');
    for (const [index, node] of children(sheets, 'sheet').entries()) {
        if (context.sheetSelection && !context.sheetSelection.includes(index) && !context.sheetSelection.includes(node.attributes.name))
            continue;
        const relation = worksheetRelation(node, rels);
        const sheet = book.addWorksheet(node.attributes.name);
        if (context.presentation) {
            const id = validateSheetId(node.attributes.sheetId);
            if (book.worksheets.some(candidate => candidate !== sheet && candidate.id === id))
                throw new XlsxError('Duplicate worksheet id.');
            sheet.id = id;
            sheet.state = validateSheetState(node.attributes.state);
        }
        const reader = new WorksheetReader(sheet, context, cells);
        const document = await reader.read(relation.target);
        if (context.preserve)
            retainedSheets.push({
                ...context.retainedPart(relation.target, document), sheet: reader.sheet,
                rows: reader.rows, values: reader.values, presentation: presentationKey(reader.sheet)
            });
    }
    if (context.presentation) {
        await editableMetadata(book, document, rels, rootRels, context);
    }
    if (context.preserve)
        await retainTemplate(book, retainedSheets, cells, context.retainedPart(workbookRel.target, document), rootRels, context);
    return book;
}
/** Imports XLSX workbooks and Excel 97–2003 (.xls) worksheet values. Preservation options apply to XLSX. */
export async function readWorkbook(bytes, options = {}, signal) {
    signal?.throwIfAborted();
    try {
        validateReadOptions(options);
        const limits = importLimits(bytes, options);
        if (isCompoundFile(bytes)) {
            if (options.preserveTemplate || options.preservePresentation)
                throw new XlsxError('.xls import supports values only. Preservation modes require .xlsx.');
            return await readXls(bytes, limits, signal, options);
        }
        const context = new ImportContext(bytes, limits, options.preserveTemplate === true, signal, options.preservePresentation === true, options);
        return await importWorkbook(context);
    }
    catch (cause) {
        if (signal?.aborted)
            throw signal.reason;
        throw cause instanceof XlsxError ? cause : new XlsxError('Invalid workbook.', { cause });
    }
}
