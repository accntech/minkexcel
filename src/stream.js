import { Workbook, XlsxError, XlsxLimitError, cellAddress, parseAddress } from './model.js';
import { validateImportLimit } from './limits.js';
import { readCentralHeader } from './zip-headers.js';
import { checkpoint } from './async.js';
import { sharedFormula } from './formula.js';
import { attributes, child, children, declaration, decodeExcelText, excelText, parseXml, relationshipNamespace, spreadsheetNamespace, stringText, xml } from './xml.js';
const encoder = /* @__PURE__ */ new TextEncoder();
const crcTable = /* @__PURE__ */ Uint32Array.from({ length: 256 }, (_, value) => {
    for (let bit = 0; bit < 8; bit++)
        value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    return value >>> 0;
});
function crcUpdate(crc, bytes) {
    for (const byte of bytes)
        crc = crcTable[(crc ^ byte) & 255] ^ (crc >>> 8);
    return crc;
}
function zipError() { throw new XlsxError('Invalid streaming workbook archive.'); }
function bytesView(bytes) { return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
function uint32(value) {
    if (!Number.isSafeInteger(value) || value < 0 || value >= 0xffffffff)
        throw new XlsxLimitError('ZIP64 streaming workbooks are not supported.');
    return value;
}
class ZipOutput {
    signal;
    offset = 0;
    entries = [];
    constructor(signal) {
        this.signal = signal;
    }
    advance(bytes) { this.offset = uint32(this.offset + bytes.length); return bytes; }
    async *entry(path, chunks) {
        if (this.entries.length >= 65534)
            throw new XlsxLimitError('ZIP64 streaming workbooks are not supported.');
        const name = encoder.encode(path), offset = this.offset;
        const header = new Uint8Array(30 + name.length), view = bytesView(header);
        view.setUint32(0, 0x04034b50, true);
        view.setUint16(4, 20, true);
        view.setUint16(6, 0x808, true);
        view.setUint16(12, 33, true);
        view.setUint16(26, name.length, true);
        header.set(name, 30);
        yield this.advance(header);
        let crc = 0xffffffff, size = 0, count = 0;
        for await (const chunk of chunks) {
            if (count++ % 128 === 0)
                await checkpoint(this.signal);
            else
                this.signal?.throwIfAborted();
            const bytes = typeof chunk === 'string' ? encoder.encode(chunk) : chunk;
            crc = crcUpdate(crc, bytes);
            size = uint32(size + bytes.length);
            yield this.advance(bytes);
        }
        crc = (crc ^ 0xffffffff) >>> 0;
        const descriptor = new Uint8Array(16), end = bytesView(descriptor);
        end.setUint32(0, 0x08074b50, true);
        end.setUint32(4, crc, true);
        end.setUint32(8, size, true);
        end.setUint32(12, size, true);
        yield this.advance(descriptor);
        this.entries.push({ name, offset, crc, size });
    }
    *finish() {
        const start = this.offset;
        for (const entry of this.entries) {
            const bytes = new Uint8Array(46 + entry.name.length), view = bytesView(bytes);
            view.setUint32(0, 0x02014b50, true);
            view.setUint16(4, 20, true);
            view.setUint16(6, 20, true);
            view.setUint16(8, 0x808, true);
            view.setUint16(14, 33, true);
            view.setUint32(16, entry.crc, true);
            view.setUint32(20, entry.size, true);
            view.setUint32(24, entry.size, true);
            view.setUint16(28, entry.name.length, true);
            view.setUint32(42, entry.offset, true);
            bytes.set(entry.name, 46);
            yield this.advance(bytes);
        }
        const end = new Uint8Array(22), view = bytesView(end);
        view.setUint32(0, 0x06054b50, true);
        view.setUint16(8, this.entries.length, true);
        view.setUint16(10, this.entries.length, true);
        view.setUint32(12, this.offset - start, true);
        view.setUint32(16, start, true);
        yield this.advance(end);
    }
}
function finite(value) {
    if (!Number.isFinite(value))
        throw new XlsxError('Streaming cell numbers and dates must be finite.');
    return String(value);
}
function dateSerial(value, date1904) {
    const serial = (value.getTime() - (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31))) / 86_400_000;
    return finite(!date1904 && serial >= 60 ? serial + 1 : serial);
}
function cachedXml(value) {
    if (value === undefined)
        return { content: '' };
    if (typeof value === 'number')
        return { content: `<v>${finite(value)}</v>` };
    if (typeof value === 'boolean')
        return { type: 'b', content: `<v>${Number(value)}</v>` };
    if (typeof value === 'string')
        return { type: 'str', content: `<v>${excelText(value)}</v>` };
    return { type: 'e', content: `<v>${xml(value.error)}</v>` };
}
function inFormulaRange(position, range) {
    const bounds = range.split(':');
    if (bounds.length > 2)
        throw new XlsxError('Invalid streaming formula range.');
    const first = parseAddress(bounds[0]), last = parseAddress(bounds[1] ?? bounds[0]);
    return position.row >= first.row && position.row <= last.row && position.column >= first.column && position.column <= last.column;
}
class RowOutput {
    options;
    shared = new Map();
    constructor(options) {
        this.options = options;
    }
    row(values, row) {
        cellAddress(row, Math.max(values.length, 1));
        return `<row r="${row}">${values.map((value, index) => this.cell(value, row, index + 1)).join('')}</row>`;
    }
    cell(value, row, column) {
        const address = cellAddress(row, column), tag = `<c r="${address}"`;
        if (value === null || value === undefined)
            return `${tag}/>`;
        if (value instanceof Date)
            return `${tag} s="1"><v>${dateSerial(value, !!this.options.date1904)}</v></c>`;
        if (typeof value === 'number')
            return `${tag}><v>${finite(value)}</v></c>`;
        if (typeof value === 'boolean')
            return `${tag} t="b"><v>${Number(value)}</v></c>`;
        if (typeof value === 'string')
            return `${tag} t="inlineStr"><is><t xml:space="preserve">${excelText(value)}</t></is></c>`;
        return this.object(value, tag, address, row, column);
    }
    object(value, tag, address, row, column) {
        if ('error' in value)
            return `${tag} t="e"><v>${xml(value.error)}</v></c>`;
        if ('hyperlink' in value)
            return `${tag} t="inlineStr"><is><t xml:space="preserve">${excelText(value.text)}</t></is></c>`;
        if ('richText' in value)
            return `${tag} t="inlineStr"><is>${value.richText.map(run => `<r><t xml:space="preserve">${excelText(run.text)}</t></r>`).join('')}</is></c>`;
        if (!('formula' in value) && !('sharedFormula' in value))
            throw new XlsxError('Unsupported streaming cell value.');
        const cache = cachedXml(value.result);
        if ('sharedFormula' in value) {
            const master = this.shared.get(value.sharedFormula);
            if (!master)
                throw new XlsxError('Streaming shared formula follower requires a preceding shared master.');
            if (!inFormulaRange({ row, column }, master.range))
                throw new XlsxError('Streaming shared formula follower is outside its master range.');
            return `${tag}${attributes({ t: cache.type })}><f t="shared" si="${master.index}"/>${cache.content}</c>`;
        }
        return `${tag}${attributes({ t: cache.type })}><f${attributes(this.formulaAttributes(value, address, row, column))}>${xml(value.formula)}</f>${cache.content}</c>`;
    }
    formulaAttributes(value, address, row, column) {
        if (!value.shareType)
            return {};
        if (!value.ref)
            throw new XlsxError('Streaming grouped formulas require a range.');
        if (!inFormulaRange({ row, column }, value.ref))
            throw new XlsxError('Streaming formula master is outside its range.');
        const attrs = { t: value.shareType, ref: value.ref };
        if (value.shareType !== 'shared')
            return attrs;
        if (this.shared.size >= (this.options.sharedFormulas ?? 1000))
            throw new XlsxLimitError('Too many streaming shared formula masters.');
        attrs.si = this.shared.size;
        this.shared.set(address, { formula: value.formula, position: { row, column }, range: value.ref, index: this.shared.size });
        return attrs;
    }
}
async function* worksheetOutput(sheet, options, signal) {
    yield `${declaration}<worksheet xmlns="${spreadsheetNamespace}"><sheetData>`;
    let row = 0;
    const output = new RowOutput(options);
    for await (const values of sheet.rows) {
        signal?.throwIfAborted();
        if (!Array.isArray(values))
            throw new XlsxError('Streaming worksheet rows must be arrays.');
        yield output.row(values, ++row);
    }
    yield '</sheetData></worksheet>';
}
function staticParts(names, options) {
    const sheetTypes = names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
    const sheets = names.map((name, i) => `<sheet name="${xml(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('');
    const rels = names.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${relationshipNamespace}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('');
    const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships';
    return new Map([
        ['[Content_Types].xml', `${declaration}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${sheetTypes}</Types>`],
        ['_rels/.rels', `${declaration}<Relationships xmlns="${relationships}"><Relationship Id="book" Type="${relationshipNamespace}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="core" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`],
        ['docProps/core.xml', `${declaration}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${xml(options.creator ?? 'MinkExcel')}</dc:creator></cp:coreProperties>`],
        ['xl/workbook.xml', `${declaration}<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}"><workbookPr date1904="${Number(!!options.date1904)}"/><sheets>${sheets}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`],
        ['xl/_rels/workbook.xml.rels', `${declaration}<Relationships xmlns="${relationships}">${rels}<Relationship Id="styles" Type="${relationshipNamespace}/styles" Target="styles.xml"/></Relationships>`],
        ['xl/styles.xml', `${declaration}<styleSheet xmlns="${spreadsheetNamespace}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`]
    ]);
}
function validateWriteOptions(options) {
    if (options.sharedFormulas !== undefined && (!Number.isSafeInteger(options.sharedFormulas) || options.sharedFormulas < 0))
        throw new XlsxLimitError('Invalid streaming sharedFormulas export limit.');
    if (options.date1904 !== undefined && typeof options.date1904 !== 'boolean')
        throw new XlsxError('Streaming date1904 must be a boolean.');
    if (options.creator !== undefined && typeof options.creator !== 'string')
        throw new XlsxError('Streaming creator must be a string.');
}
/** Incremental STORE ZIP output; only the current row, sheet names and shared masters are retained. */
export async function* writeWorkbookStream(sheets, options = {}, signal) {
    signal?.throwIfAborted();
    validateWriteOptions(options);
    const names = [], validation = new Workbook(), zip = new ZipOutput(signal);
    for await (const sheet of sheets) {
        validation.addWorksheet(sheet.name);
        names.push(sheet.name);
        yield* zip.entry(`xl/worksheets/sheet${names.length}.xml`, worksheetOutput(sheet, options, signal));
    }
    if (!names.length)
        throw new XlsxError('A streaming workbook needs at least one worksheet.');
    for (const [path, content] of staticParts(names, options))
        yield* zip.entry(path, [content]);
    yield* zip.finish();
}
const defaultLimits = { fileBytes: 512 * 1024 * 1024, entries: 10_000, entryBytes: 128 * 1024 * 1024, totalBytes: 512 * 1024 * 1024, compressionRatio: 200, rows: 1_048_576, columns: 16_384, cells: 10_000_000, sharedStringsBytes: 16 * 1024 * 1024, metadataBytes: 2 * 1024 * 1024, rowBytes: 1024 * 1024, chunkBytes: 65_536, sharedFormulas: 1000 };
function streamLimits(options) {
    const limits = { ...defaultLimits };
    for (const key of Object.keys(limits)) {
        const value = options[key];
        if (value === undefined)
            continue;
        validateImportLimit(key, value);
        if (key === 'chunkBytes' && value === 0)
            throw new XlsxLimitError('Streaming chunkBytes must be positive.');
        limits[key] = value;
    }
    return limits;
}
function randomSource(source) {
    if (source instanceof Uint8Array)
        return { size: source.length, async read(offset, length) { return source.subarray(offset, offset + length); } };
    if (typeof Blob !== 'undefined' && source instanceof Blob)
        return { size: source.size, async read(offset, length) { return new Uint8Array(await source.slice(offset, offset + length).arrayBuffer()); } };
    if (!source || !('read' in source) || typeof source.read !== 'function' || !Number.isSafeInteger(source.size) || source.size < 0)
        throw new XlsxError('Invalid streaming random-access source.');
    return source;
}
async function exactRead(source, offset, length, signal) {
    signal?.throwIfAborted();
    if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > source.size)
        return zipError();
    const bytes = await source.read(offset, length);
    signal?.throwIfAborted();
    if (!(bytes instanceof Uint8Array) || bytes.length !== length)
        return zipError();
    return bytes;
}
function pathName(bytes, flags) {
    if (!(flags & 0x800) && bytes.some(byte => byte >= 128))
        return zipError();
    let name;
    try {
        name = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    }
    catch {
        return zipError();
    }
    if (!name || name.startsWith('/') || /[\\:\u0000]/.test(name) || name.split('/').some(part => part === '.' || part === '..'))
        return zipError();
    return name;
}
function endDirectory(tail, size) {
    const view = bytesView(tail);
    for (let index = tail.length - 22; index >= 0; index--) {
        if (view.getUint32(index, true) !== 0x06054b50 || index + 22 + view.getUint16(index + 20, true) !== tail.length)
            continue;
        const count = view.getUint16(index + 10, true), length = view.getUint32(index + 12, true), start = view.getUint32(index + 16, true);
        if (view.getUint16(index + 4, true) || view.getUint16(index + 6, true) || view.getUint16(index + 8, true) !== count || count === 65535 || start === 0xffffffff || length === 0xffffffff || start + length !== size - tail.length + index)
            return zipError();
        return { start, size: length, count };
    }
    return zipError();
}
function centralEntry(bytes, cursor) {
    const header = readCentralHeader(bytesView(bytes), cursor, bytes.length);
    const name = pathName(bytes.subarray(cursor + 46, cursor + 46 + header.nameLength), header.flags);
    return { entry: { name, flags: header.flags, method: header.method, crc: header.crc, compressed: header.compressed, size: header.size, local: header.local, start: 0 }, next: header.next };
}
async function entryStart(source, entry, central, signal) {
    const header = await exactRead(source, entry.local, 30, signal), view = bytesView(header);
    if (view.getUint32(0, true) !== 0x04034b50 || view.getUint16(6, true) !== entry.flags || view.getUint16(8, true) !== entry.method)
        return zipError();
    const nameLength = view.getUint16(26, true), extraLength = view.getUint16(28, true);
    const name = pathName(await exactRead(source, entry.local + 30, nameLength, signal), entry.flags);
    const start = entry.local + 30 + nameLength + extraLength;
    if (name !== entry.name || start + entry.compressed > central || (entry.method === 0 && entry.size !== entry.compressed))
        return zipError();
    if (!(entry.flags & 8) && (view.getUint32(14, true) !== entry.crc || view.getUint32(18, true) !== entry.compressed || view.getUint32(22, true) !== entry.size))
        return zipError();
    return start;
}
async function readDirectoryEnd(source, signal) {
    const last = await exactRead(source, source.size - 22, 22, signal), view = bytesView(last);
    if (view.getUint32(0, true) === 0x06054b50 && view.getUint16(20, true) === 0)
        return endDirectory(last, source.size);
    const length = Math.min(source.size, 65_557);
    return endDirectory(await exactRead(source, source.size - length, length, signal), source.size);
}
async function archiveDirectory(source, limits, signal) {
    if (source.size > limits.fileBytes)
        throw new XlsxLimitError('Streaming file exceeds the fileBytes import limit.');
    if (source.size < 22)
        return zipError();
    const central = await readDirectoryEnd(source, signal);
    if (central.count > limits.entries)
        throw new XlsxLimitError('Streaming archive exceeds the entries import limit.');
    if (central.size > limits.metadataBytes)
        throw new XlsxLimitError('Streaming ZIP directory exceeds the metadataBytes import limit.');
    const bytes = await exactRead(source, central.start, central.size, signal), entries = new Map();
    let cursor = 0, total = 0;
    for (let index = 0; index < central.count; index++) {
        const parsed = centralEntry(bytes, cursor), entry = parsed.entry;
        cursor = parsed.next;
        total += entry.size;
        if (entry.size > limits.entryBytes || total > limits.totalBytes || entry.size / Math.max(entry.compressed, 1) > limits.compressionRatio)
            throw new XlsxLimitError('Streaming archive exceeds entry, total or compression-ratio import limits.');
        if (entries.has(entry.name))
            return zipError();
        entry.start = await entryStart(source, entry, central.start, signal);
        entries.set(entry.name, entry);
    }
    if (cursor !== bytes.length)
        return zipError();
    let previousEnd = 0;
    for (const entry of [...entries.values()].sort((a, b) => a.local - b.local)) {
        if (entry.local < previousEnd)
            return zipError();
        previousEnd = entry.start + entry.compressed;
    }
    return entries;
}
async function* compressedChunks(source, entry, chunkBytes, signal) {
    for (let offset = 0; offset < entry.compressed; offset += chunkBytes) {
        await checkpoint(signal);
        yield await exactRead(source, entry.start + offset, Math.min(chunkBytes, entry.compressed - offset), signal);
    }
}
async function* inflatedChunks(source, entry, limits, signal) {
    if (entry.method === 0) {
        yield* compressedChunks(source, entry, limits.chunkBytes, signal);
        return;
    }
    let inflater;
    try {
        inflater = new DecompressionStream('deflate-raw');
    }
    catch (cause) {
        throw new XlsxError('Streaming DEFLATE import requires DecompressionStream("deflate-raw").', { cause });
    }
    const iterator = compressedChunks(source, entry, limits.chunkBytes, signal);
    const input = new ReadableStream({
        async pull(controller) {
            const { value, done } = await iterator.next();
            if (done)
                controller.close();
            else
                controller.enqueue(new Uint8Array(value));
        },
        async cancel() { await iterator.return(undefined); }
    });
    const reader = input.pipeThrough(inflater, { signal }).getReader();
    try {
        for (;;) {
            const { value, done } = await reader.read();
            if (done)
                break;
            signal?.throwIfAborted();
            yield value;
        }
    }
    finally {
        await reader.cancel().catch(() => { });
        reader.releaseLock();
    }
}
async function* entryChunks(source, entry, limits, signal) {
    let size = 0, crc = 0xffffffff;
    for await (const bytes of inflatedChunks(source, entry, limits, signal)) {
        size += bytes.length;
        if (size > entry.size || size > limits.entryBytes)
            throw new XlsxLimitError('Streaming inflated entry exceeds its size limit.');
        crc = crcUpdate(crc, bytes);
        yield bytes;
    }
    if (size !== entry.size || ((crc ^ 0xffffffff) >>> 0) !== entry.crc)
        throw new XlsxError('Streaming archive checksum or size mismatch.');
}
async function xmlPart(source, entries, path, maximum, limits, signal) {
    const entry = entries.get(path);
    if (!entry)
        throw new XlsxError(`Missing streaming workbook part: ${path}`);
    if (entry.size > maximum)
        throw new XlsxLimitError('Streaming XML metadata exceeds its import limit.');
    const decoder = new TextDecoder('utf-8', { fatal: true });
    let text = '';
    for await (const bytes of entryChunks(source, entry, limits, signal))
        text += decoder.decode(bytes, { stream: true });
    text += decoder.decode();
    return parseXml(text);
}
function targetPath(owner, target) {
    if (!target || /[\\:#?]/.test(target))
        return zipError();
    const parts = (target.startsWith('/') ? target.slice(1) : owner.slice(0, owner.lastIndexOf('/') + 1) + target).split('/'), result = [];
    for (const part of parts) {
        if (part === '..') {
            if (!result.length)
                return zipError();
            result.pop();
        }
        else if (part && part !== '.')
            result.push(part);
    }
    return result.join('/');
}
function relationPath(owner) { const at = owner.lastIndexOf('/'); return owner.slice(0, at + 1) + '_rels/' + owner.slice(at + 1) + '.rels'; }
function relations(document, owner) {
    if (document.name !== 'Relationships')
        return zipError();
    return children(document, 'Relationship').filter(node => node.attributes.TargetMode !== 'External').map(node => ({ id: node.attributes.Id, type: node.attributes.Type, target: targetPath(owner, node.attributes.Target) }));
}
function tagEnd(text) {
    let quote = '';
    for (let index = 1; index < text.length; index++) {
        const character = text[index];
        if (quote) {
            if (character === quote)
                quote = '';
        }
        else if (character === '"' || character === "'")
            quote = character;
        else if (character === '>')
            return index + 1;
    }
    return undefined;
}
function specialTokenEnd(text, final) {
    for (const [prefix, ending] of [['<!--', '-->'], ['<![CDATA[', ']]>'], ['<?', '?>']]) {
        if (prefix.startsWith(text) && !final)
            return undefined;
        if (!text.startsWith(prefix))
            continue;
        const at = text.indexOf(ending, prefix.length);
        return at < 0 ? undefined : at + ending.length;
    }
    return false;
}
function tokenEnd(text, final) {
    if (!text.startsWith('<')) {
        const at = text.indexOf('<');
        return at < 0 ? final ? text.length : undefined : at;
    }
    const special = specialTokenEnd(text, final);
    if (special !== false)
        return special;
    if (text.startsWith('<!'))
        throw new XlsxError('Streaming workbook XML must not contain a DTD.');
    return tagEnd(text);
}
class RowTokens {
    maximum;
    buffer = '';
    stack = [];
    rootSeen = false;
    dataCount = 0;
    row;
    rowSize = 0;
    rowNamespaces = {};
    constructor(maximum) {
        this.maximum = maximum;
    }
    feed(text, final = false) {
        this.buffer += text;
        const rows = [];
        let offset = 0;
        while (offset < this.buffer.length) {
            const tail = this.buffer.slice(offset), end = tokenEnd(tail, final);
            if (end === undefined)
                break;
            const token = tail.slice(0, end);
            offset += end;
            if (encoder.encode(token).length > this.maximum)
                throw new XlsxLimitError('Streaming XML token exceeds the rowBytes import limit.');
            const row = this.token(token);
            if (row !== undefined)
                rows.push(row);
        }
        this.buffer = this.buffer.slice(offset);
        if (encoder.encode(this.buffer).length > this.maximum)
            throw new XlsxLimitError('Streaming XML token exceeds the rowBytes import limit.');
        if (final && (this.buffer || this.stack.length || !this.rootSeen || this.dataCount !== 1))
            throw new XlsxError('Invalid streaming worksheet XML.');
        return rows;
    }
    add(token) {
        if (!this.row)
            return;
        this.rowSize += encoder.encode(token).length;
        if (this.rowSize > this.maximum)
            throw new XlsxLimitError('Streaming row exceeds the rowBytes import limit.');
        this.row.push(token);
    }
    token(token) {
        if (token.startsWith('</'))
            return this.close(token);
        if (token.startsWith('<') && !token.startsWith('<?') && !token.startsWith('<!'))
            return this.open(token);
        this.add(token);
        if (!this.row) {
            if (!this.stack.length && !token.startsWith('<') && token.trim())
                throw new XlsxError('Text outside streaming worksheet.');
            if (token.startsWith('<?xml') && !this.rootSeen && !this.stack.length)
                parseXml(`${token}<streamRoot/>`);
            else
                parseXml(`<streamRoot>${token}</streamRoot>`);
        }
        return undefined;
    }
    open(token) {
        if (this.stack.length >= 64)
            throw new XlsxError('Streaming workbook XML is nested too deeply.');
        const inherited = this.stack.at(-1)?.namespaces ?? {};
        const empty = token.endsWith('/>'), standAlone = empty ? token : token.slice(0, -1) + '/>';
        const node = parseXml(`<streamRoot${attributes(inherited)}>${standAlone}</streamRoot>`).children[0];
        const qualified = /^<([^\s/>]+)/.exec(token)[1];
        this.startElement(node, inherited);
        this.add(token);
        const namespaces = { ...inherited };
        for (const [name, value] of Object.entries(node.attributes))
            if (name === 'xmlns' || name.startsWith('xmlns:'))
                namespaces[name] = value;
        if (!empty)
            this.stack.push({ qualified, name: node.name, namespaces });
        else if (this.row && this.stack.length === 2)
            return this.complete();
        return undefined;
    }
    startElement(node, inherited) {
        if (!this.stack.length) {
            if (this.rootSeen || node.name !== 'worksheet')
                throw new XlsxError('Invalid streaming worksheet root.');
            this.rootSeen = true;
        }
        if (this.stack.length === 1 && node.name === 'sheetData')
            this.dataCount++;
        if (!this.row && this.stack.length === 2 && this.stack[1].name === 'sheetData' && node.name === 'row') {
            this.row = [];
            this.rowSize = 0;
            this.rowNamespaces = inherited;
        }
    }
    close(token) {
        const match = /^<\/([^\s>]+)\s*>$/.exec(token), frame = this.stack.pop();
        if (!match || !frame || frame.qualified !== match[1])
            throw new XlsxError('Mismatched streaming XML tags.');
        this.add(token);
        if (this.row && this.stack.length === 2)
            return this.complete();
        return undefined;
    }
    complete() {
        const result = `<streamRoot${attributes(this.rowNamespaces)}>${this.row.join('')}</streamRoot>`;
        this.row = undefined;
        this.rowSize = 0;
        return result;
    }
}
function dateFormat(format) { return /[ymdhs]/i.test(format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, '')); }
function dateStyles(document) {
    const custom = new Map(children(child(document, 'numFmts') ?? { name: '', attributes: {}, text: '', children: [] }, 'numFmt').map(node => [Number(node.attributes.numFmtId), node.attributes.formatCode]));
    return (child(document, 'cellXfs')?.children ?? []).map(node => {
        const id = Number(node.attributes.numFmtId);
        return (id >= 14 && id <= 22) || (id >= 45 && id <= 47) || dateFormat(custom.get(id) ?? '');
    });
}
function numberValue(raw) {
    if (raw === undefined || raw === '')
        return null;
    const value = Number(raw);
    if (!Number.isFinite(value))
        throw new XlsxError('Invalid streaming numeric cell.');
    return value;
}
function sharedStringValue(raw, strings) {
    const index = Number(raw);
    if (raw === undefined || !/^\d+$/.test(raw) || !Number.isInteger(index) || index < 0 || index >= strings.length)
        throw new XlsxError('Invalid streaming shared-string index.');
    return strings[index];
}
function booleanValue(raw) {
    if (raw !== '0' && raw !== '1')
        throw new XlsxError('Invalid streaming boolean cell.');
    return raw === '1';
}
function isoDateValue(raw) {
    const date = new Date(raw ?? '');
    if (!Number.isFinite(date.getTime()))
        throw new XlsxError('Invalid streaming date.');
    return date;
}
function scalarValue(node, context) {
    const raw = child(node, 'v')?.text;
    switch (node.attributes.t) {
        case 'inlineStr': {
            const text = child(node, 'is');
            return text ? stringText(text) : '';
        }
        case 's': return sharedStringValue(raw, context.strings);
        case 'str': return decodeExcelText(raw ?? '');
        case 'b': return booleanValue(raw);
        case 'e': return { error: raw ?? '#VALUE!' };
        case 'd': return isoDateValue(raw);
        case 'n':
        case undefined: return numberValue(raw);
        default: throw new XlsxError('Unsupported streaming cell type.');
    }
}
function serialDate(value, date1904) {
    const serial = value + (!date1904 && value < 60 ? 1 : 0);
    const date = new Date(Math.round((date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) + serial * 86_400_000));
    if (!Number.isFinite(date.getTime()))
        throw new XlsxError('Invalid streaming serial date.');
    return date;
}
class RowInput {
    name;
    context;
    limits;
    previousRow = 0;
    cells = 0;
    shared = new Map();
    constructor(name, context, limits) {
        this.name = name;
        this.context = context;
        this.limits = limits;
    }
    read(source) {
        const row = parseXml(source).children[0], number = row.attributes.r === undefined ? this.previousRow + 1 : Number(row.attributes.r);
        if (!Number.isInteger(number) || number <= this.previousRow || number > 1_048_576)
            throw new XlsxError('Invalid streaming row order.');
        if (number > this.limits.rows)
            throw new XlsxLimitError('Streaming worksheet exceeds the rows import limit.');
        this.previousRow = number;
        const values = [];
        let previous = 0;
        for (const node of children(row, 'c')) {
            const position = this.position(node, number, previous);
            if (++this.cells > this.limits.cells)
                throw new XlsxLimitError('Streaming worksheet exceeds the cells import limit.');
            previous = position.column;
            values[position.column - 1] = this.value(node, position);
        }
        return { sheetName: this.name, rowNumber: number, values };
    }
    position(node, row, previous) {
        const position = node.attributes.r ? parseAddress(node.attributes.r) : { row, column: previous + 1 };
        if (position.column > 16_384)
            throw new XlsxError('Invalid streaming worksheet column.');
        if (position.row !== row || position.column <= previous)
            throw new XlsxError('Invalid streaming cell order.');
        if (position.column > this.limits.columns)
            throw new XlsxLimitError('Streaming worksheet exceeds the columns import limit.');
        return position;
    }
    value(node, position) {
        const value = scalarValue(node, this.context), formula = child(node, 'f');
        if (!formula)
            return typeof value === 'number' && this.context.dateStyles[Number(node.attributes.s ?? 0)] ? serialDate(value, this.context.date1904) : value;
        if (formula.attributes.t === 'dataTable')
            throw new XlsxError('Streaming data-table formulas are not supported.');
        const text = formula.attributes.t === 'shared' ? this.sharedValue(formula, position) : formula.text;
        const result = value === null || value instanceof Date ? {} : { result: value };
        if (formula.attributes.t === 'array')
            return { formula: text, shareType: 'array', ref: formula.attributes.ref, ...result };
        return { formula: text, ...result };
    }
    sharedValue(formula, position) {
        const raw = formula.attributes.si, index = Number(raw);
        if (raw === undefined || !/^\d+$/.test(raw) || !Number.isSafeInteger(index) || index > 0xffffffff)
            throw new XlsxError('Invalid streaming shared formula index.');
        if (formula.attributes.ref !== undefined) {
            if (this.shared.has(index) || !formula.text || !formula.attributes.ref)
                throw new XlsxError('Invalid streaming shared formula master.');
            if (this.shared.size >= this.limits.sharedFormulas)
                throw new XlsxLimitError('Too many streaming shared formula masters.');
            this.shared.set(index, { formula: formula.text, range: formula.attributes.ref, position, index, translate: sharedFormula(formula.text, position) });
        }
        const master = this.shared.get(index);
        if (!master)
            throw new XlsxError('Streaming shared formula followers require a preceding master.');
        if (!inFormulaRange(position, master.range))
            throw new XlsxError('Cell outside streaming shared formula range.');
        const text = master.translate(position);
        this.context.expandedCharacters += text.length;
        if (this.context.expandedCharacters > this.limits.totalBytes)
            throw new XlsxLimitError('Expanded streaming shared formulas exceed the totalBytes character budget.');
        return text;
    }
}
async function workbookContext(source, entries, limits, signal) {
    const root = relations(await xmlPart(source, entries, '_rels/.rels', limits.metadataBytes, limits, signal), '');
    const office = root.find(entry => entry.type.endsWith('/officeDocument'));
    if (!office)
        throw new XlsxError('Missing streaming office document relationship.');
    const workbook = await xmlPart(source, entries, office.target, limits.metadataBytes, limits, signal);
    if (workbook.name !== 'workbook')
        throw new XlsxError('Invalid streaming workbook root.');
    const rels = relations(await xmlPart(source, entries, relationPath(office.target), limits.metadataBytes, limits, signal), office.target);
    const strings = rels.find(entry => entry.type.endsWith('/sharedStrings')), styles = rels.find(entry => entry.type.endsWith('/styles'));
    const stringDocument = strings ? await xmlPart(source, entries, strings.target, limits.sharedStringsBytes, limits, signal) : undefined;
    if (stringDocument && stringDocument.name !== 'sst')
        throw new XlsxError('Invalid streaming shared string table.');
    const cells = { expandedCharacters: 0, strings: stringDocument ? children(stringDocument, 'si').map(stringText) : [], dateStyles: styles ? dateStyles(await xmlPart(source, entries, styles.target, limits.metadataBytes, limits, signal)) : [], date1904: ['1', 'true'].includes(child(workbook, 'workbookPr')?.attributes.date1904 ?? '') };
    const sheetNodes = child(workbook, 'sheets');
    if (!sheetNodes)
        throw new XlsxError('Missing streaming worksheets.');
    const sheetNames = new Workbook(), paths = new Set();
    const sheets = children(sheetNodes, 'sheet').map(node => {
        sheetNames.addWorksheet(node.attributes.name);
        const id = Object.entries(node.attributes).find(([key]) => key.includes(':') && key.split(':').at(-1) === 'id')?.[1];
        const relation = rels.find(entry => entry.id === id && entry.type.endsWith('/worksheet'));
        if (!relation)
            throw new XlsxError('Missing streaming worksheet relationship.');
        if (paths.has(relation.target))
            throw new XlsxError('Duplicate streaming worksheet part.');
        paths.add(relation.target);
        return { name: node.attributes.name, path: relation.target };
    });
    if (!sheets.length)
        throw new XlsxError('A streaming workbook needs at least one worksheet.');
    return { sheets, cells };
}
/** Incremental worksheet values. Static parts/shared strings are bounded caches; rows are provisional until complete CRC validation. */
async function* workbookRows(input, options, signal) {
    signal?.throwIfAborted();
    const limits = streamLimits(options), source = randomSource(input), entries = await archiveDirectory(source, limits, signal);
    const context = await workbookContext(source, entries, limits, signal);
    for (const sheet of context.sheets) {
        const entry = entries.get(sheet.path);
        if (!entry)
            throw new XlsxError('Missing streaming worksheet part.');
        const decoder = new TextDecoder('utf-8', { fatal: true }), tokens = new RowTokens(limits.rowBytes), values = new RowInput(sheet.name, context.cells, limits);
        for await (const bytes of entryChunks(source, entry, limits, signal)) {
            for (const row of tokens.feed(decoder.decode(bytes, { stream: true }))) {
                signal?.throwIfAborted();
                yield values.read(row);
            }
        }
        for (const row of tokens.feed(decoder.decode(), true)) {
            signal?.throwIfAborted();
            yield values.read(row);
        }
    }
}
/** Incremental worksheet values; exhaust iteration to certify XML and CRC validation. */
export async function* readWorkbookRows(input, options = {}, signal) {
    try {
        yield* workbookRows(input, options, signal);
    }
    catch (cause) {
        if (signal?.aborted)
            throw signal.reason;
        throw cause instanceof XlsxError ? cause : new XlsxError('Cannot stream workbook.', { cause });
    }
}
