export function isDateFormat(id, format) {
    // Explicit format codes take precedence, including overrides of built-in IDs.
    if (format !== undefined)
        return /[ymdhs]/i.test(format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, ''));
    // Regional built-ins have locale-dependent display codes, but all represent dates/times.
    // https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.numberingformat
    return Number.isInteger(id) && ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) || (id >= 45 && id <= 47) || (id >= 50 && id <= 58));
}
