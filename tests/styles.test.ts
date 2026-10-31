import { expect, test } from 'bun:test';
import { StyleTable, readStyleTable, colorXml, parseColor, fontContent, parseFont } from '../src/styles.js';
import { parseXml } from '../src/xml.js';
import type { Style, Font, Alignment, Fill } from '../src/model.js';

function roundtrip(style: Style): Style {
	const table = new StyleTable(); const id = table.id(style); return readStyleTable(parseXml(table.toXml())).styles[id];
}
test('path gradients preserve asymmetric bounds', () => {
	const fill: Fill = { type: 'gradient', gradient: 'path', center: { left: 0.1, right: 0.8, top: 0.2, bottom: 0.9 }, stops: [{ position: 0, color: { argb: 'FF112233' } }, { position: 1, color: { theme: 2, tint: -0.2 } }] };
	expect(roundtrip({ fill }).fill).toEqual(fill);
});
test('path gradients preserve explicitly asymmetric zero bounds', () => {
	const fill: Fill = { type: 'gradient', gradient: 'path', center: { left: 0.4, right: 0, top: 0.3, bottom: 0 }, stops: [{ position: 0, color: { indexed: 2 } }] };
	expect(roundtrip({ fill }).fill).toEqual(fill);
});
test('font flags, values and colors survive their XML codec', () => {
	const font: Font = { name: 'A & B', size: 14, bold: false, italic: true, strike: false, outline: true, shadow: false, condense: true, extend: false, underline: 'doubleAccounting', family: 2, charset: 134, scheme: 'major', vertAlign: 'superscript', color: { theme: 3, tint: 0.5 } };
	expect(parseFont(parseXml(`<font>${fontContent(font)}</font>`))).toEqual(font);
	expect(roundtrip({ font }).font).toEqual(font);
});
for (const underline of [false, 'single', 'double', 'singleAccounting', 'doubleAccounting'] as const) test(`font underline ${underline} survives roundtrip`, () => {
	expect(roundtrip({ font: { underline } }).font?.underline).toEqual(underline);
});
test('font implicit boolean flags and run font names parse correctly', () => {
	expect(parseFont(parseXml('<rPr><b/><i val="false"/><rFont val="Run font"/><u/></rPr>'))).toEqual({ bold: true, italic: false, name: 'Run font', underline: 'single' });
});
for (const rotation of [-90, -45, 0, 45, 90, 'vertical'] as const) test(`alignment flags and rotation ${rotation} survive XML`, () => {
	const alignment: Alignment = { horizontal: 'distributed', vertical: 'middle', wrapText: false, shrinkToFit: true, indent: 2, relativeIndent: -1, readingOrder: 'rtl', textRotation: rotation, justifyLastLine: true };
	expect(roundtrip({ alignment }).alignment).toEqual(alignment);
});
test('borders retain diagonal flags and all supported edge styles', () => {
	const border: Style['border'] = { left: { style: 'double', color: { indexed: 2 } }, right: { style: 'mediumDashDotDot', color: { auto: true } }, top: { style: 'slantDashDot', color: { theme: 4 } }, bottom: { style: 'hair', color: { argb: 'FF000000' } }, diagonal: { style: 'thin', up: true, down: false, color: { theme: 3, tint: -0.1 } } };
	expect(roundtrip({ border }).border).toEqual(border);
});
test('pattern fills, angle gradients, protection and formats survive XML', () => {
	expect(roundtrip({ fill: { type: 'pattern', pattern: 'darkTrellis', fgColor: { argb: 'FF112233' }, bgColor: { indexed: 4 } }, protection: { locked: false, hidden: true }, numFmt: '#,##0.00;[Red]-#,##0.00' })).toMatchObject({ fill: { type: 'pattern', pattern: 'darkTrellis', fgColor: { argb: 'FF112233' }, bgColor: { indexed: 4 } }, protection: { locked: false, hidden: true }, numFmt: '#,##0.00;[Red]-#,##0.00' });
	const fill: Fill = { type: 'gradient', gradient: 'angle', degree: 45, stops: [{ position: 0.25, color: { auto: false } }] }; expect(roundtrip({ fill }).fill).toEqual(fill);
});
test('differential styles retain formats independently and deduplicate', () => {
	const table = new StyleTable(); const first = { font: { bold: true }, numFmt: '0.00' }, second = { alignment: { wrapText: true }, numFmt: '0%' };
	expect(table.dxf(first)).toBe(0); expect(table.dxf(first)).toBe(0); expect(table.dxf(second)).toBe(1);
	expect(readStyleTable(parseXml(table.toXml())).differentialStyles).toEqual([first, second]);
});
for (const color of [{ argb: 'FF112233' }, { theme: 2, tint: -0.1 }, { indexed: 3 }, { auto: true }, { auto: false }]) test(`colors retain ${JSON.stringify(color)}`, () => {
	expect(parseColor(parseXml(colorXml('color', color)))).toEqual(color);
});
test('empty styles use the default record and date styles recognize built-ins', () => {
	const table = new StyleTable(); expect(table.id({})).toBe(0); expect(table.id({ font: { bold: true } })).toBe(table.id({ font: { bold: true } }));
	const parsed = readStyleTable(parseXml('<styleSheet><cellXfs><xf numFmtId="14"/><xf numFmtId="0"/><xf numFmtId="49"/></cellXfs></styleSheet>'));
	expect(parsed.dateStyles).toEqual([true, false, false]); expect(parsed.styles[2].numFmt).toBe('@');
});

for (const style of [
	{ font: { size: NaN } }, { font: { family: Infinity } }, { font: { color: { theme: NaN } } },
	{ alignment: { textRotation: 91 } }, { alignment: { indent: Infinity } }, { alignment: { readingOrder: 3 } },
	{ fill: { type: 'gradient', gradient: 'angle', degree: Infinity, stops: [] } },
	{ fill: { type: 'gradient', gradient: 'path', center: { left: 0, top: 0, right: NaN }, stops: [] } },
	{ fill: { type: 'gradient', gradient: 'angle', degree: 0, stops: [{ position: 2, color: { argb: 'FF000000' } }] } }
] as Style[]) test(`invalid numeric style input rejects ${JSON.stringify(style)}`, () => {
	expect(() => roundtrip(style)).toThrow();
});

test('reading orders retain both named directions and automatic order', () => {
	for (const readingOrder of ['ltr', 'rtl', 0] as const) expect(roundtrip({ alignment: { readingOrder } }).alignment?.readingOrder).toBe(readingOrder);
});

test('diagonal direction flags survive even without a visible line style', () => {
 expect(roundtrip({ border: { diagonal: { up: true, down: false } } }).border).toEqual({ diagonal: { up: true, down: false } });
});
