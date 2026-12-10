import { XlsxError } from './model-address.js';

export function isDateFormat(id, format) {
    // Explicit format codes take precedence, including overrides of built-in IDs.
    if (format !== undefined)
        return /[ymdhs]/i.test(format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, ''));
    // Regional built-ins have locale-dependent display codes, but all represent dates/times.
    // https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.numberingformat
    return Number.isInteger(id) && ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58));
}

export function serialDate(serial, date1904) {
    const time = (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) +
        (serial + (!date1904 && serial < 60 ? 1 : 0)) * 86_400_000;
    const date = new Date(Math.round(time));
    if (!Number.isFinite(date.getTime()))
        throw new XlsxError('Invalid date cell.');
    return date;
}
