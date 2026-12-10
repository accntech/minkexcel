import { Workbook, XlsxError, XlsxLimitError } from './model.js';
import { readCompoundWorkbook } from './compound-file.js';
import { isDateFormat, serialDate } from './date-format.js';
import { checkpoint } from './async.js';

const bof = 0x0809;
const eof = 0x000a;
const continuation = 0x003c;
const formulaString = 0x0207;
const errors = new Map([
    [0x00, '#NULL!'], [0x07, '#DIV/0!'], [0x0f, '#VALUE!'], [0x17, '#REF!'],
    [0x1d, '#NAME?'], [0x24, '#NUM!'], [0x2a, '#N/A'], [0x2b, '#GETTING_DATA']
]);

function invalid() {
    throw new XlsxError('Invalid .xls workbook data.');
}

class Records {
    constructor(bytes, start, end) {
        this.data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
        this.offset = start;
        this.end = end;
    }

    nextType() {
        return this.offset + 4 <= this.end ? this.data.getUint16(this.offset, true) : undefined;
    }

    read() {
        const type = this.nextType();
        if (type === undefined)
            invalid();
        const size = this.data.getUint16(this.offset + 2, true);
        const start = this.offset + 4;
        this.offset = start + size;
        if (size > 8224 || this.offset > this.end)
            invalid();
        return { type, data: new DataView(this.data.buffer, this.data.byteOffset + start, size) };
    }

    begin(substream) {
        const { type, data } = this.read();
        if (type !== bof || data.byteLength < 4 || data.getUint16(2, true) !== substream)
            invalid();
        if (data.getUint16(0, true) !== 0x0600)
            throw new XlsxError('Unsupported .xls version. Excel 97–2003 (BIFF8) is required.');
    }
}

// BIFF8 stores compressed Unicode as low bytes of UTF-16 code units. A Continue
// record starts with an encoding flag only when it resumes the character data.
class StringReader {
    constructor(data, offset, records) {
        this.data = data;
        this.offset = offset;
        this.records = records;
    }

    advance() {
        if (this.records?.nextType() !== continuation)
            invalid();
        this.data = this.records.read().data;
        this.offset = 0;
    }

    integer(width) {
        let value = 0;
        for (let index = 0; index < width; index++) {
            if (this.offset === this.data.byteLength)
                this.advance();
            value += this.data.getUint8(this.offset++) * 256 ** index;
        }
        return value;
    }

    skip(length) {
        while (length) {
            if (this.offset === this.data.byteLength)
                this.advance();
            const available = Math.min(length, this.data.byteLength - this.offset);
            length -= available;
            this.offset += available;
        }
    }

    string(length) {
        const flags = this.integer(1);
        let wide = flags & 1;
        const runs = flags & 8 ? this.integer(2) : 0;
        const extension = flags & 4 ? this.integer(4) : 0;
        let result = '';
        while (length) {
            if (this.offset === this.data.byteLength) {
                this.advance();
                wide = this.data.getUint8(this.offset++);
                if (wide > 1)
                    invalid();
            }
            const width = wide ? 2 : 1;
            const count = Math.min(length, Math.floor((this.data.byteLength - this.offset) / width), 4096);
            if (!count)
                invalid();
            const units = [];
            for (let index = 0; index < count; index++) {
                units.push(wide ? this.data.getUint16(this.offset, true) : this.data.getUint8(this.offset));
                this.offset += width;
            }
            result += String.fromCharCode(...units);
            length -= count;
        }
        this.skip(4 * runs + extension);
        return result;
    }
}

async function sharedStrings(data, records, signal) {
    const count = data.getUint32(4, true);
    // Each unique string consumes at least a two-byte length and a flag.
    if (count > data.getUint32(0, true) || count > (data.byteLength - 8 + records.end - records.offset) / 3)
        invalid();
    const reader = new StringReader(data, 8, records);
    const strings = [];
    for (let index = 0; index < count; index++) {
        if (signal && index % 1024 === 0)
            await checkpoint(signal);
        strings.push(reader.string(reader.integer(2)));
    }
    return strings;
}

async function readGlobals(records, signal) {
    records.begin(0x0005);
    const sheets = [];
    const formats = new Map();
    const xfs = [];
    let strings = [];
    let date1904 = false;
    for (let index = 0;; index++) {
        if (signal && index % 1024 === 0)
            await checkpoint(signal);
        const { type, data } = records.read();
        switch (type) {
            case eof:
                return { sheets, strings, date1904, formats: xfs.map(id => formats.get(id)), dates: xfs.map(id => isDateFormat(id, formats.get(id))) };
            case 0x002f:
                throw new XlsxError('Encrypted .xls workbooks are unsupported.');
            case 0x0022:
                date1904 = data.getUint16(0, true) === 1;
                break;
            case 0x041e: {
                const reader = new StringReader(data, 2, records);
                formats.set(data.getUint16(0, true), reader.string(reader.integer(2)));
                break;
            }
            case 0x00e0:
                xfs.push(data.getUint16(2, true));
                break;
            case 0x0085: {
                const name = new StringReader(data, 7).string(data.getUint8(6));
                sheets.push({ name, start: data.getUint32(0, true), state: data.getUint8(4), type: data.getUint8(5) });
                break;
            }
            case 0x00fc:
                strings = await sharedStrings(data, records, signal);
                break;
        }
    }
}

function rkValue(data, offset) {
    const bits = data.getInt32(offset, true);
    let value = bits >> 2;
    if (!(bits & 2)) {
        const number = new DataView(new ArrayBuffer(8));
        number.setInt32(4, bits & ~3, true);
        value = number.getFloat64(0, true);
    }
    return bits & 1 ? value / 100 : value;
}

function booleanOrError(value, isError) {
    if (isError === 1 && errors.has(value))
        return { error: errors.get(value) };
    if (isError === 0 && value <= 1)
        return value === 1;
    invalid();
}

function formulaValue(data, records) {
    if (data.getUint16(12, true) !== 0xffff)
        return data.getFloat64(6, true);
    const type = data.getUint8(6);
    switch (type) {
        case 0: {
            // Shared/array formula or what-if table records may precede the cached string.
            while ([0x04bc, 0x0221, 0x0236].includes(records.nextType()))
                records.read();
            const result = records.read();
            if (result.type !== formulaString)
                invalid();
            const reader = new StringReader(result.data, 0, records);
            return reader.string(reader.integer(2));
        }
        case 1: return booleanOrError(data.getUint8(8), 0);
        case 2: return booleanOrError(data.getUint8(8), 1);
        case 3: return '';
        default: invalid();
    }
}

class SheetValues {
    constructor(sheet, globals, limits, validationMetadata) {
        this.sheet = sheet;
        this.globals = globals;
        this.limits = limits;
        this.validationMetadata = validationMetadata;
        this.highestRow = 0;
        this.highestColumn = 0;
    }

    set(rowIndex, columnIndex, xf, value, formula = false) {
        const row = rowIndex + 1;
        const column = columnIndex + 1;
        const limits = this.limits;
        if (column > 256)
            invalid();
        if (rowIndex > limits.rows)
            throw new XlsxLimitError(`The worksheet exceeds the ${limits.rows}-row limit.`);
        if (column > limits.columns)
            throw new XlsxLimitError(`The worksheet exceeds the ${limits.columns}-column limit.`);
        this.highestRow = Math.max(row, this.highestRow);
        this.highestColumn = Math.max(column, this.highestColumn);
        if (this.highestRow * this.highestColumn > limits.cells)
            throw new XlsxLimitError(`The worksheet exceeds the ${limits.cells}-cell limit.`);
        let dateSerial;
        if (typeof value === 'number') {
            if (!Number.isFinite(value))
                invalid();
            if (this.globals.dates[xf]) {
                dateSerial = value;
                value = serialDate(value, this.globals.date1904);
            }
        }
        const cell = this.sheet.getCell(row, column);
        cell.value = value;
        if (this.validationMetadata) {
            if (dateSerial !== undefined)
                cell.importDateSerial = dateSerial;
            if (formula)
                cell.legacyFormula = true;
            const format = this.globals.formats[xf];
            if (format)
                cell.numFmt = format;
        }
    }

    readCell(type, data, records) {
        let value;
        switch (type) {
            case 0x0203: value = data.getFloat64(6, true); break; // Number
            case 0x027e: value = rkValue(data, 6); break; // RK
            case 0x00bd: { // MulRK
                const row = data.getUint16(0, true);
                const first = data.getUint16(2, true);
                const last = data.getUint16(data.byteLength - 2, true);
                if (last < first || last > 255 || data.byteLength !== 6 + (last - first + 1) * 6)
                    invalid();
                for (let column = first, offset = 4; column <= last; column++, offset += 6)
                    this.set(row, column, data.getUint16(offset, true), rkValue(data, offset + 2));
                return;
            }
            case 0x00fd: // LabelSst
                value = this.globals.strings[data.getUint32(6, true)];
                if (value === undefined)
                    invalid();
                break;
            case 0x0204: // Label
            case 0x00d6: { // RString
                const reader = new StringReader(data, 6, records);
                value = reader.string(reader.integer(2));
                break;
            }
            case 0x0205: value = booleanOrError(data.getUint8(6), data.getUint8(7)); break; // BoolErr
            case 0x0006: value = formulaValue(data, records); break;
            default: return;
        }
        this.set(data.getUint16(0, true), data.getUint16(2, true), data.getUint16(4, true), value, type === 0x0006);
    }

    async read(records, signal) {
        records.begin(0x0010);
        let depth = 0;
        for (let index = 0;; index++) {
            if (signal && index % 1024 === 0)
                await checkpoint(signal);
            const { type, data } = records.read();
            if (type === eof && depth === 0)
                return;
            if (type === eof)
                depth--;
            else if (type === bof)
                depth++;
            else if (!depth)
                this.readCell(type, data, records);
        }
    }
}

export async function readXls(bytes, limits, signal, options = {}) {
    const stream = await readCompoundWorkbook(bytes, limits, signal);
    const records = new Records(stream, 0, stream.length);
    const globals = await readGlobals(records, signal);
    const ordered = [...globals.sheets].sort((a, b) => a.start - b.start);
    const sheetEnds = new Map();
    for (const [index, sheet] of ordered.entries()) {
        const end = ordered[index + 1]?.start ?? stream.length;
        if (sheet.start < records.offset || sheet.start >= end || end > stream.length)
            invalid();
        sheetEnds.set(sheet.start, end);
    }
    if (!globals.sheets.some(sheet => sheet.type === 0))
        throw new XlsxError('No worksheets found in the .xls workbook.');
    const book = new Workbook();
    book.properties.date1904 = globals.date1904;
    for (const [index, { name, start, state, type }] of globals.sheets.entries()) {
        if (type !== 0 || (options.sheetSelection && !options.sheetSelection.includes(index) && !options.sheetSelection.includes(name)))
            continue;
        if (state > 2)
            invalid();
        const sheet = book.addWorksheet(name);
        sheet.state = ['visible', 'hidden', 'veryHidden'][state];
        await new SheetValues(sheet, globals, limits, options.validationMetadata).read(new Records(stream, start, sheetEnds.get(start)), signal);
    }
    signal?.throwIfAborted();
    return book;
}
