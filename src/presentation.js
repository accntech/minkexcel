import { XlsxError, XlsxLimitError, parseAddress } from './model.js';
import { child } from './xml.js';
import { parseColor } from './styles.js';
const truth = (value) => value === '1' || value === 'true';
function typedAttributes(node, booleans, numbers) {
    const result = { ...node.attributes };
    for (const name of booleans)
        if (node.attributes[name] !== undefined)
            result[name] = truth(node.attributes[name]);
    for (const name of numbers)
        if (node.attributes[name] !== undefined)
            result[name] = Number(node.attributes[name]);
    return result;
}
export function readRowPresentation(row, node, styles) {
    const a = node.attributes;
    if (a.ht !== undefined)
        row.height = Number(a.ht);
    if (a.hidden !== undefined)
        row.hidden = truth(a.hidden);
    if (a.outlineLevel !== undefined)
        row.outlineLevel = Number(a.outlineLevel);
    if (a.s !== undefined)
        row.style = structuredClone(styles[Number(a.s)] ?? {});
}
function readColumn(column, node, styles) {
    const a = node.attributes;
    if (a.width !== undefined)
        column.width = Number(a.width);
    if (a.hidden !== undefined)
        column.hidden = truth(a.hidden);
    if (a.outlineLevel !== undefined)
        column.outlineLevel = Number(a.outlineLevel);
    if (a.style !== undefined)
        column.style = structuredClone(styles[Number(a.style)] ?? {});
}
function readColumns(sheet, document, styles, limits) {
    for (const node of child(document, 'cols')?.children ?? []) {
        const start = Number(node.attributes.min), end = Number(node.attributes.max);
        if (!Number.isInteger(start) || !Number.isInteger(end) || start < 1 || end < start)
            throw new XlsxError('Invalid column range.');
        if (end > limits.columns || end > 16384)
            throw new XlsxLimitError('Column presentation exceeds the columns import limit.');
        for (let index = start; index <= end; index++) {
            readColumn(sheet.getColumn(index), node, styles);
        }
    }
}
function readViews(document) {
    const nodes = child(document, 'sheetViews')?.children;
    if (!nodes)
        return undefined;
    return nodes.map(node => {
        const a = typedAttributes(node, ['showGridLines', 'showRowColHeaders', 'showRuler', 'rightToLeft', 'tabSelected'], ['zoomScale', 'zoomScaleNormal', 'workbookViewId']);
        if (a.view) {
            a.style = a.view;
            delete a.view;
        }
        const pane = child(node, 'pane'), selection = child(node, 'selection');
        if (pane)
            Object.assign(a, typedAttributes(pane, [], ['xSplit', 'ySplit']));
        if (selection?.attributes.activeCell)
            a.activeCell = selection.attributes.activeCell;
        return a;
    });
}
function readPrint(sheet, document) {
    const setup = child(document, 'pageSetup'), print = child(document, 'printOptions'), margins = child(document, 'pageMargins');
    if (setup)
        Object.assign(sheet.pageSetup, typedAttributes(setup, ['blackAndWhite', 'draft', 'useFirstPageNumber'], ['paperSize', 'fitToWidth', 'fitToHeight', 'horizontalDpi', 'verticalDpi', 'scale', 'firstPageNumber', 'copies']));
    if (print) {
        const { gridLines, headings, ...values } = typedAttributes(print, ['horizontalCentered', 'verticalCentered', 'gridLines', 'headings'], []);
        Object.assign(sheet.pageSetup, values);
        if (gridLines !== undefined)
            sheet.pageSetup.showGridLines = gridLines;
        if (headings !== undefined)
            sheet.pageSetup.showRowColHeaders = headings;
    }
    if (margins)
        sheet.pageSetup.margins = Object.fromEntries(Object.entries(margins.attributes).map(([key, value]) => [key, Number(value)]));
    const fit = child(child(document, 'sheetPr') ?? document, 'pageSetUpPr')?.attributes.fitToPage;
    if (fit !== undefined)
        sheet.pageSetup.fitToPage = truth(fit);
    const footer = child(document, 'headerFooter');
    if (footer) {
        Object.assign(sheet.headerFooter, typedAttributes(footer, ['differentFirst', 'differentOddEven', 'alignWithMargins', 'scaleWithDoc'], []));
        for (const node of footer.children)
            Object.assign(sheet.headerFooter, { [node.name]: node.text });
    }
    for (const tag of ['rowBreaks', 'colBreaks'])
        sheet[tag] = (child(document, tag)?.children ?? []).map(node => typedAttributes(node, ['man'], ['id', 'min', 'max']));
}
function readFormatProperties(sheet, format) {
    for (const key of ['defaultRowHeight', 'defaultColWidth', 'outlineLevelRow', 'outlineLevelCol'])
        if (format.attributes[key] !== undefined)
            sheet.properties[key] = Number(format.attributes[key]);
    const descent = Object.entries(format.attributes).find(([name]) => name.split(':').at(-1) === 'dyDescent')?.[1];
    if (descent !== undefined)
        sheet.properties.dyDescent = Number(descent);
}
export function readWorksheetPresentation(sheet, document, styles, limits) {
    readColumns(sheet, document, styles, limits);
    sheet.views = readViews(document);
    const properties = child(document, 'sheetPr'), format = child(document, 'sheetFormatPr');
    const color = properties && parseColor(child(properties, 'tabColor'));
    if (color)
        sheet.properties.tabColor = color;
    const outline = properties && child(properties, 'outlinePr');
    if (outline)
        sheet.properties.outlineProperties = typedAttributes(outline, ['summaryBelow', 'summaryRight'], []);
    if (format)
        readFormatProperties(sheet, format);
    readPrint(sheet, document);
    const filter = child(document, 'autoFilter')?.attributes.ref;
    if (filter) {
        const [from, to = from] = filter.split(':');
        sheet.autoFilter = { from, to };
    }
    const merges = child(document, 'mergeCells')?.children ?? [];
    let maximumRow = sheet.rowCount, maximumColumn = sheet.columnCount;
    for (const merge of merges) {
        const [start, end = start] = merge.attributes.ref.split(':').map(parseAddress);
        maximumRow = Math.max(maximumRow, end.row);
        maximumColumn = Math.max(maximumColumn, end.column);
        if (end.row > limits.rows + 1 || end.column > limits.columns || maximumRow * maximumColumn > limits.cells)
            throw new XlsxLimitError('Merge exceeds presentation import limits.');
    }
    for (const merge of merges)
        sheet.mergeCells(merge.attributes.ref);
}
function nameRanges(text) { return text.split(/,(?=(?:[^']*'[^']*')*[^']*$)/); }
function printName(book, node) {
    const sheet = book.worksheets[Number(node.attributes.localSheetId)];
    if (!sheet)
        return false;
    const ranges = nameRanges(node.text).map(range => range.slice(range.lastIndexOf('!') + 1).replace(/\$/g, ''));
    if (node.attributes.name === '_xlnm.Print_Area') {
        sheet.pageSetup.printArea = [sheet.pageSetup.printArea, ...ranges].filter(Boolean).join('&&');
        return true;
    }
    if (node.attributes.name !== '_xlnm.Print_Titles')
        return false;
    for (const range of ranges) {
        if (/^\d+:\d+$/.test(range))
            sheet.pageSetup.printTitlesRow = range;
        if (/^[A-Z]+:[A-Z]+$/.test(range))
            sheet.pageSetup.printTitlesColumn = range;
    }
    return true;
}
export function readWorkbookPresentation(book, document) {
    book.properties.date1904 = ['1', 'true'].includes(child(document, 'workbookPr')?.attributes.date1904 ?? '');
    book.views = (child(document, 'bookViews')?.children ?? []).map(node => typedAttributes(node, ['minimized', 'showHorizontalScroll', 'showVerticalScroll', 'showSheetTabs'], ['xWindow', 'yWindow', 'windowWidth', 'windowHeight', 'firstSheet', 'activeTab']));
    for (const view of book.views) {
        const raw = view;
        for (const [source, target] of [['xWindow', 'x'], ['yWindow', 'y'], ['windowWidth', 'width'], ['windowHeight', 'height']])
            if (raw[source] !== undefined) {
                raw[target] = raw[source];
                delete raw[source];
            }
    }
    for (const node of child(document, 'definedNames')?.children ?? [])
        if (!printName(book, node))
            book.definedNames.model.push({ name: node.attributes.name, ranges: nameRanges(node.text), ...(node.attributes.localSheetId === undefined ? {} : { localSheetId: Number(node.attributes.localSheetId) }) });
}
