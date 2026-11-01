import { XlsxError } from './model.js';
import { attributes, relationshipNamespace, xml } from './xml.js';
import { protectionXml, conditionalFormattingXml, conditionalFormattingExtensionsXml } from './feature-rules.js';
import { collectFeatureCells, relationshipsXml } from './feature-common.js';
import { writeFeatureParts } from './feature-package.js';
export { readWorksheetFeatures } from './feature-read.js';
function dateSerial(date, date1904) {
    const days = (date.getTime() - Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 31)) / 86_400_000;
    if (!Number.isFinite(days))
        throw new XlsxError('Invalid validation date.');
    return date1904 || days < 60 ? days : days + 1;
}
function validationXml(ref, validation, date1904) {
    const { formulae, type, ...settings } = validation;
    const formulas = (formulae ?? []).map((value, index) => `<formula${index + 1}>${xml(value instanceof Date ? dateSerial(value, date1904) : value)}</formula${index + 1}>`).join('');
    return `<dataValidation${attributes({ ...settings, type: type === 'any' ? undefined : type, sqref: ref })}>${formulas}</dataValidation>`;
}
function validationsXml(book, entries) {
    if (!entries.length)
        return '';
    return `<dataValidations count="${entries.length}">${entries.map(cell => validationXml(cell.address, cell.dataValidation, !!book.properties.date1904)).join('')}</dataValidations>`;
}
function hyperlinkXml(cells, relationships) {
    const hyperlinks = cells.map(cell => {
        const value = cell.value;
        if (!value || typeof value !== 'object' || !('hyperlink' in value))
            return '';
        if (value.hyperlink.startsWith('#'))
            return `<hyperlink${attributes({ ref: cell.address, location: value.hyperlink.slice(1), display: value.text, tooltip: value.tooltip })}/>`;
        const id = `hyperlink${relationships.length + 1}`;
        relationships.push({ Id: id, Type: `${relationshipNamespace}/hyperlink`, Target: value.hyperlink, TargetMode: 'External' });
        return `<hyperlink${attributes({ ref: cell.address, 'r:id': id, display: value.text, tooltip: value.tooltip })}/>`;
    });
    return hyperlinks.length ? `<hyperlinks>${hyperlinks.join('')}</hyperlinks>` : '';
}
export function writeWorksheetFeatures(book, sheet, index, styles) {
    const cells = collectFeatureCells(sheet);
    const result = { parts: new Map(), contentTypes: [], fragments: { sheetProtection: protectionXml(sheet.sheetProtection), conditionalFormatting: conditionalFormattingXml(sheet, styles), dataValidations: validationsXml(book, cells.validations), hyperlinks: '', drawing: '', legacyDrawing: '', picture: '', tableParts: '', extLst: conditionalFormattingExtensionsXml(sheet) } };
    const relationships = [];
    result.fragments.hyperlinks = hyperlinkXml(cells.hyperlinks, relationships);
    writeFeatureParts(book, sheet, index, styles, result, relationships, cells.notes);
    if (relationships.length)
        result.parts.set(`xl/worksheets/_rels/sheet${index + 1}.xml.rels`, relationshipsXml(relationships));
    return result;
}
