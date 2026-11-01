import { cellAddress, parseAddress, XlsxError } from './model-address.js';
function nameLocation(sheet, address) {
    return `'${sheet.replace(/'/g, "''")}'!${address.replace(/([A-Z]+)([1-9]\d*)/g, '$$$1$$$2')}`;
}
function locationKey(location) {
    const delimiter = location.lastIndexOf('!');
    if (delimiter < 0)
        return location.toLowerCase();
    const sheet = location.slice(0, delimiter).replace(/^'|'$/g, '').replace(/''/g, "'");
    return `${sheet}!${location.slice(delimiter + 1).replace(/\$/g, '')}`.toLowerCase();
}
function sameName(a, b) { return a.toLowerCase() === b.toLowerCase(); }
export class DefinedNames {
    model = [];
    add(location, name) {
        if (!/^[A-Za-z_\\][\w.\\]*$/.test(name) || /^[A-Z]{1,3}[1-9]\d*$/i.test(name))
            throw new XlsxError('Invalid defined name.');
        if (!location)
            throw new XlsxError('Invalid defined name location.');
        let entry = this.model.find(item => sameName(item.name, name) && item.localSheetId === undefined);
        if (!entry)
            this.model.push(entry = { name, ranges: [] });
        if (!entry.ranges.some(range => locationKey(range) === locationKey(location)))
            entry.ranges.push(location);
    }
    remove(location, name) {
        const entry = this.model.find(item => sameName(item.name, name));
        if (!entry)
            return;
        entry.ranges = entry.ranges.filter(range => locationKey(range) !== locationKey(location));
        this.model = this.model.filter(item => item.ranges.length);
    }
    getRanges(name) { return { name, ranges: [...(this.model.find(item => sameName(item.name, name))?.ranges ?? [])] }; }
    getNames(location) { return this.model.filter(item => item.ranges.some(range => locationKey(range) === locationKey(location))).map(item => item.name); }
    addEx(address, name) { this.add(nameLocation(address.sheetName, address.address), name); }
    getNamesEx(address) { return this.getNames(nameLocation(address.sheetName, address.address)); }
    removeEx(address, name) { this.remove(nameLocation(address.sheetName, address.address), name); }
    removeAllNames(address) {
        const location = nameLocation(address.sheetName, address.address);
        for (const name of this.getNames(location))
            this.remove(location, name);
    }
}
const totals = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, var: 110, sum: 109 };
function totalValue(table, column) {
    if (column.totalsRowLabel !== undefined)
        return column.totalsRowLabel;
    if (column.totalsRowFunction === 'custom')
        return { formula: column.totalsRowFormula ?? '', ...(column.totalsRowResult === undefined ? {} : { result: column.totalsRowResult }) };
    const code = totals[column.totalsRowFunction];
    return code ? { formula: `SUBTOTAL(${code},${table.name}[${column.name.replace(/([\[\]#'@])/g, "'$1")}])` } : null;
}
export class Table {
    sheet;
    model;
    previous;
    constructor(sheet, model, commit = true) {
        this.sheet = sheet;
        this.model = model;
        if (commit)
            this.commit();
        else {
            const start = parseAddress(model.ref);
            this.previous = { ...start, rows: model.rows.length + Number(this.headerRow) + Number(this.totalsRow), columns: model.columns.length };
        }
    }
    get name() { return this.model.name; }
    get ref() { return this.model.ref; }
    set ref(value) { this.model.ref = value; }
    get headerRow() { return this.model.headerRow !== false; }
    set headerRow(value) { this.model.headerRow = value; }
    get totalsRow() { return !!this.model.totalsRow; }
    set totalsRow(value) { this.model.totalsRow = value; }
    get style() { return this.model.style; }
    set style(value) { this.model.style = value; }
    getColumn(index) { const column = this.model.columns[index]; if (!column)
        throw new XlsxError('Invalid table column.'); return column; }
    addRow(values, index = this.model.rows.length) { this.checkIndex(index, this.model.rows.length, true); this.model.rows.splice(index, 0, values); }
    removeRows(index, count = 1) { this.checkIndex(index, this.model.rows.length); this.model.rows.splice(index, count); }
    addColumn(column, values = [], index = this.model.columns.length) {
        this.checkIndex(index, this.model.columns.length, true);
        this.model.columns.splice(index, 0, column);
        this.model.rows.forEach((row, i) => row.splice(index, 0, values[i] ?? null));
    }
    removeColumns(index, count = 1) { this.checkIndex(index, this.model.columns.length); this.model.columns.splice(index, count); this.model.rows.forEach(row => row.splice(index, count)); }
    checkIndex(index, length, append = false) { if (!Number.isInteger(index) || index < 0 || index >= length + Number(append))
        throw new XlsxError('Invalid table index.'); }
    validate() {
        if (!/^[A-Za-z_][\w.]*$/.test(this.name) || /^[A-Z]{1,3}[1-9]\d*$/i.test(this.name))
            throw new XlsxError('Invalid table name.');
        if (!this.model.columns.length || new Set(this.model.columns.map(col => col.name.toLowerCase())).size !== this.model.columns.length)
            throw new XlsxError('Invalid table columns.');
        if (this.model.rows.some(row => row.length > this.model.columns.length))
            throw new XlsxError('Table row exceeds column count.');
    }
    commit() {
        this.validate();
        const start = parseAddress(this.ref);
        const rows = this.model.rows.length + Number(this.headerRow) + Number(this.totalsRow);
        cellAddress(start.row + Math.max(rows, 1) - 1, start.column + this.model.columns.length - 1);
        if (this.previous)
            this.clearPrevious();
        const values = [];
        if (this.headerRow)
            values.push(this.model.columns.map(column => column.name));
        values.push(...this.model.rows);
        if (this.totalsRow)
            values.push(this.model.columns.map(column => totalValue(this.model, column)));
        values.forEach((row, index) => row.forEach((value, column) => { this.sheet.getCell(start.row + index, start.column + column).value = value; }));
        this.previous = { ...start, rows, columns: this.model.columns.length };
    }
    clearPrevious() {
        const previous = this.previous;
        for (let row = 0; row < previous.rows; row++)
            for (let column = 0; column < previous.columns; column++)
                this.sheet.getCell(previous.row + row, previous.column + column).value = null;
    }
}
function base64(bytes) { return btoa(Array.from(bytes, byte => String.fromCharCode(byte)).join('')); }
export async function protectionHash(password, options) {
    const spinCount = options.spinCount ?? 100_000;
    if (!Number.isSafeInteger(spinCount) || spinCount < 0 || spinCount > 10_000_000)
        throw new XlsxError('Invalid protection spinCount.');
    const protection = { ...options, sheet: true };
    if (!password)
        return protection;
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const pass = new Uint8Array(password.length * 2);
    for (let i = 0; i < password.length; i++) {
        const code = password.charCodeAt(i);
        pass[i * 2] = code;
        pass[i * 2 + 1] = code >>> 8;
    }
    let data = new Uint8Array(salt.length + pass.length);
    data.set(salt);
    data.set(pass, salt.length);
    let hash = new Uint8Array(await crypto.subtle.digest('SHA-512', data));
    for (let i = 0; i < spinCount; i++) {
        data = new Uint8Array(hash.length + 4);
        data.set(hash);
        new DataView(data.buffer).setUint32(hash.length, i, true);
        hash = new Uint8Array(await crypto.subtle.digest('SHA-512', data));
    }
    return { ...protection, algorithmName: 'SHA-512', saltValue: base64(salt), hashValue: base64(hash), spinCount };
}
