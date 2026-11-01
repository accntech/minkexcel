import { expect, test } from 'bun:test';
import { readWorkbook, writeWorkbook } from '../src/index.js';
import { readWorkbookRows } from '../src/stream.js';
import { writeZip } from '../src/zip.js';
import { fixture, unzip } from './helpers.js';

const regionalIds = [27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58];

async function formattedFixture(ids, { date1904 = false, custom = '', serial = 61.5 } = {}) {
    const parts = unzip(await fixture(date1904));
    parts.set('xl/styles.xml', `<styleSheet><numFmts>${custom}</numFmts><cellXfs>${ids.map(id => `<xf numFmtId="${id}"/>`).join('')}</cellXfs></styleSheet>`);
    parts.set('xl/worksheets/sheet1.xml', `<worksheet><sheetData>${ids.map((_, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${i}"><v>${serial}</v></c></row>`).join('')}</sheetData></worksheet>`);
    return writeZip(parts);
}

for (const date1904 of [false, true]) {
    for (const options of [{}, { signal: new AbortController().signal }, { preservePresentation: true }, { preserveTemplate: true }]) {
        test(`imports regional built-in date styles (${date1904 ? 1904 : 1900}, ${Object.keys(options)[0] ?? 'values'})`, async () => {
            const bytes = await formattedFixture(regionalIds, { date1904 });
            const { signal, ...readOptions } = options;
            const sheet = (await readWorkbook(bytes, readOptions, signal)).worksheets[0];
            const expected = new Date(date1904 ? '1904-03-02T12:00:00Z' : '1900-03-01T12:00:00Z');
            for (let i = 0; i < regionalIds.length; i++) {
                expect(sheet.getCell(`A${i + 1}`).value).toEqual(expected);
                if (options.preservePresentation)
                    expect(sheet.getCell(`A${i + 1}`).style.numFmt).toBeUndefined();
            }
        });
    }

    test(`streams regional built-in date styles (${date1904 ? 1904 : 1900})`, async () => {
        const bytes = await formattedFixture(regionalIds, { date1904, serial: 0.5 });
        const expected = new Date(date1904 ? '1904-01-01T12:00:00Z' : '1899-12-31T12:00:00Z');
        let count = 0;
        for await (const row of readWorkbookRows(bytes)) {
            if (row.sheetName !== 'Customers') continue;
            expect(row.values).toEqual([expected]);
            count++;
        }
        expect(count).toBe(regionalIds.length);
    });
}

test('explicit number formats take precedence over built-in date IDs in both readers', async () => {
    const ids = [14, 31, 57, 164, 165];
    const custom = ids.map(id => `<numFmt numFmtId="${id}" formatCode="${id === 165 ? 'yyyy-mm-dd' : '0.00'}"/>`).join('');
    const bytes = await formattedFixture(ids, { custom });
    const expected = [61.5, 61.5, 61.5, 61.5, new Date('1900-03-01T12:00:00Z')];
    const sheet = (await readWorkbook(bytes)).worksheets[0];
    expect(ids.map((_, i) => sheet.getCell(`A${i + 1}`).value)).toEqual(expected);
    const streamed = [];
    for await (const row of readWorkbookRows(bytes))
        if (row.sheetName === 'Customers') streamed.push(row.values[0]);
    expect(streamed).toEqual(expected);
});

test('ordinary numeric and unrecognized built-in IDs remain numbers in both readers', async () => {
    const ids = [0, 1, 9, 26, 37, 49, 59];
    const bytes = await formattedFixture(ids);
    const sheet = (await readWorkbook(bytes)).worksheets[0];
    expect(ids.map((_, i) => sheet.getCell(`A${i + 1}`).value)).toEqual(ids.map(() => 61.5));
    let count = 0;
    for await (const row of readWorkbookRows(bytes)) {
        if (row.sheetName !== 'Customers') continue;
        expect(row.values).toEqual([61.5]);
        count++;
    }
    expect(count).toBe(ids.length);
});

for (const options of [{ preservePresentation: true }, { preserveTemplate: true }]) {
    test(`regional date edits survive export (${Object.keys(options)[0]})`, async () => {
        const book = await readWorkbook(await formattedFixture([31, 57]), options);
        const sheet = book.worksheets[0];
        expect(sheet.getCell('A1').value).toEqual(new Date('1900-03-01T12:00:00Z'));
        const edited = new Date('2026-11-01T18:30:00Z');
        sheet.getCell('A2').value = edited;
        const bytes = await writeWorkbook(book);
        const reread = (await readWorkbook(bytes)).worksheets[0];
        expect(reread.getCell('A1').value).toEqual(new Date('1900-03-01T12:00:00Z'));
        expect(reread.getCell('A2').value).toEqual(edited);
        if (options.preserveTemplate)
            expect(unzip(bytes).get('xl/styles.xml')).toBe(unzip(await formattedFixture([31, 57])).get('xl/styles.xml'));
    });
}
