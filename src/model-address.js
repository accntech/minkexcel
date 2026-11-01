const columnLetters = /* @__PURE__ */ new Map();
export function validateRow(row) {
    if (!Number.isInteger(row) || row < 1 || row > 1_048_576)
        throw new XlsxError('Invalid worksheet row.');
}
export function validateColumn(column) {
    if (!Number.isInteger(column) || column < 1 || column > 16_384)
        throw new XlsxError('Invalid worksheet column.');
}
export class XlsxError extends Error {
    _tag = 'XlsxError';
}
export class XlsxLimitError extends XlsxError {
}
export function columnLetter(column) {
    validateColumn(column);
    const cached = columnLetters.get(column);
    if (cached !== undefined)
        return cached;
    let result = '';
    for (let value = column; value > 0; value = Math.floor((value - 1) / 26))
        result = String.fromCharCode(65 + ((value - 1) % 26)) + result;
    columnLetters.set(column, result);
    return result;
}
export function cellAddress(row, column) {
    validateRow(row);
    return columnLetter(column) + row;
}
export function parseAddress(address) {
    const match = /^([A-Z]+)([1-9]\d*)$/.exec(address);
    if (!match)
        throw new XlsxError('Invalid cell address.');
    let column = 0;
    for (let index = 0; index < match[1].length; index++)
        column = column * 26 + match[1].charCodeAt(index) - 64;
    const row = Number(match[2]);
    validateRow(row);
    validateColumn(column);
    return { row, column };
}
