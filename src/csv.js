import { Workbook, XlsxError, XlsxLimitError } from './model.js';
import { validateImportLimit } from './limits.js';
import { checkpoint } from './async.js';
const defaultLimits = { fileBytes: 5 * 1024 * 1024, rows: 10_000, columns: 100, cells: 100_000 };
function delimiter(value = ',') {
    if (typeof value !== 'string' || value.length !== 1 || /["\r\n]/.test(value))
        throw new XlsxError('CSV delimiter must be one character other than a quote or newline.');
    return value;
}
function readLimits(options) {
    const limits = { ...defaultLimits };
    for (const key of Object.keys(limits)) {
        if (options[key] === undefined)
            continue;
        const value = options[key];
        validateImportLimit(key, value);
        limits[key] = value;
    }
    return limits;
}
function csvText(input, limits) {
    const bytes = typeof input === 'string' ? new TextEncoder().encode(input) : input;
    if (!(bytes instanceof Uint8Array))
        throw new XlsxError('CSV input must be a string or Uint8Array.');
    if (bytes.byteLength > limits.fileBytes)
        throw new XlsxLimitError('CSV file exceeds the fileBytes import limit.');
    try {
        return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    }
    catch (cause) {
        throw new XlsxError('CSV input is not valid UTF-8.', { cause });
    }
}
class CsvParser {
    sheet;
    options;
    separator;
    limits;
    state = 'start';
    field = '';
    fields = [];
    pendingCR = false;
    pendingRecord = false;
    sourceRows = 0;
    cells = 0;
    constructor(sheet, options, separator, limits) {
        this.sheet = sheet;
        this.options = options;
        this.separator = separator;
        this.limits = limits;
    }
    consume(character) {
        if (this.pendingCR) {
            this.pendingCR = false;
            if (character === '\n')
                return;
        }
        this.pendingRecord = true;
        if (this.state === 'quoted') {
            if (character === '"')
                this.state = 'closed';
            else
                this.field += character;
            return;
        }
        if (this.state === 'closed' && character === '"') {
            this.field += '"';
            this.state = 'quoted';
            return;
        }
        if (character === this.separator) {
            this.addField();
            return;
        }
        if (character === '\r' || character === '\n') {
            this.addRecord();
            this.pendingCR = character === '\r';
            return;
        }
        this.consumeText(character);
    }
    consumeText(character) {
        if (character === '"' && this.state === 'start') {
            this.state = 'quoted';
            return;
        }
        if (character === '"' || this.state === 'closed')
            throw new XlsxError('Malformed quoted CSV field.');
        this.field += character;
        this.state = 'text';
    }
    addField() {
        if (this.fields.length >= this.limits.columns)
            throw new XlsxLimitError('CSV exceeds the columns import limit.');
        if (++this.cells > this.limits.cells)
            throw new XlsxLimitError('CSV exceeds the cells import limit.');
        this.fields.push(this.field);
        this.field = '';
        this.state = 'start';
    }
    addRecord() {
        this.addField();
        this.sourceRows++;
        if (!(this.options.headers && this.sourceRows === 1))
            this.appendRow();
        this.fields = [];
        this.pendingRecord = false;
    }
    appendRow() {
        const number = this.sheet.rowCount + 1;
        if (number > this.limits.rows)
            throw new XlsxLimitError('CSV exceeds the rows import limit.');
        const values = this.options.map ? this.fields.map((value, index) => this.options.map(value, index + 1, number)) : this.fields;
        this.sheet.addRow(values);
    }
    finish() {
        if (this.state === 'quoted')
            throw new XlsxError('Unterminated quoted CSV field.');
        if (this.pendingRecord)
            this.addRecord();
    }
}
/** Import literal CSV text; conversion happens only through an explicit map callback. */
export async function readCsv(input, options = {}, signal) {
    signal?.throwIfAborted();
    const limits = readLimits(options), separator = delimiter(options.delimiter);
    if (options.headers !== undefined && typeof options.headers !== 'boolean')
        throw new XlsxError('CSV headers must be a boolean.');
    if (options.map !== undefined && typeof options.map !== 'function')
        throw new XlsxError('CSV map must be a function.');
    const text = csvText(input, limits), book = new Workbook();
    const parser = new CsvParser(book.addWorksheet(options.sheetName ?? 'Sheet1'), options, separator, limits);
    for (let start = 0; start < text.length; start += 16_384) {
        await checkpoint(signal);
        const end = Math.min(start + 16_384, text.length);
        for (let index = start; index < end; index++)
            parser.consume(text[index]);
    }
    await checkpoint(signal);
    parser.finish();
    return book;
}
function valueText(value) {
    if (value === null || value === undefined)
        return '';
    if (value instanceof Date)
        return value.toISOString();
    if (typeof value !== 'object')
        return String(value);
    if ('formula' in value || 'sharedFormula' in value)
        return valueText('result' in value ? value.result : undefined);
    if ('error' in value)
        return String(value.error);
    if ('hyperlink' in value && 'text' in value)
        return String(value.text);
    if ('richText' in value && Array.isArray(value.richText))
        return value.richText.map(run => valueText(run.text)).join('');
    throw new XlsxError('Unsupported CSV cell value.');
}
function escapeField(value, separator) {
    return value.includes(separator) || /["\r\n]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value;
}
function exportOptions(options) {
    const separator = delimiter(options.delimiter), ending = options.lineEnding ?? '\r\n';
    if (ending !== '\n' && ending !== '\r\n')
        throw new XlsxError('CSV lineEnding must be LF or CRLF.');
    if (options.map !== undefined && typeof options.map !== 'function')
        throw new XlsxError('CSV map must be a function.');
    return { separator, ending };
}
function csvRow(sheet, number, width, options, separator) {
    const row = sheet.rows.get(number);
    if (options.includeEmptyRows === false && (!row || ![...row.cells.values()].some(cell => cell.value !== null)))
        return undefined;
    const fields = [];
    for (let column = 1; column <= width; column++) {
        const value = row?.cells.get(column)?.value ?? null;
        const text = options.map ? options.map(value, number, column) : valueText(value);
        if (typeof text !== 'string')
            throw new XlsxError('CSV export map must return a string.');
        fields.push(escapeField(text, separator));
    }
    const record = fields.join(separator);
    return record === '' ? '""' : record;
}
/** Export displayed scalar content and formula caches without evaluating formulas. */
export async function writeCsv(sheet, options = {}, signal) {
    signal?.throwIfAborted();
    const { separator, ending } = exportOptions(options);
    const output = [], width = sheet.columnCount;
    for (let number = 1; number <= sheet.rowCount; number++) {
        if ((number - 1) % 256 === 0)
            await checkpoint(signal);
        const line = csvRow(sheet, number, width, options, separator);
        if (line !== undefined)
            output.push(line);
    }
    await checkpoint(signal);
    return (options.bom ? '\uFEFF' : '') + output.join(ending);
}
