import { cellAddress, parseAddress, XlsxError } from './model-address.js';
import type { CellValue, Font, Style, Worksheet } from './model.js';

export type DataValidation = {
	type: 'list' | 'whole' | 'decimal' | 'date' | 'textLength' | 'custom' | 'any';
	operator?: 'between' | 'notBetween' | 'equal' | 'notEqual' | 'lessThan' | 'lessThanOrEqual' | 'greaterThan' | 'greaterThanOrEqual';
	formulae?: Array<string | number | Date>; allowBlank?: boolean; showInputMessage?: boolean; showErrorMessage?: boolean;
	errorStyle?: 'stop' | 'warning' | 'information' | string; errorTitle?: string; error?: string; promptTitle?: string; prompt?: string;
};
export type CellNote = { texts: Array<{ text: string; font?: Font }>; margins?: { insetmode?: string; inset?: number[] }; protection?: { locked?: string | boolean; lockText?: string | boolean }; editAs?: string };
export type Protection = { locked?: boolean; hidden?: boolean };
export type SheetProtection = {
	sheet?: boolean; algorithmName?: string; hashValue?: string; saltValue?: string; spinCount?: number; password?: string;
	selectLockedCells?: boolean; selectUnlockedCells?: boolean; formatCells?: boolean; formatColumns?: boolean; formatRows?: boolean;
	insertColumns?: boolean; insertRows?: boolean; insertHyperlinks?: boolean; deleteColumns?: boolean; deleteRows?: boolean;
	sort?: boolean; autoFilter?: boolean; pivotTables?: boolean; objects?: boolean; scenarios?: boolean;
};
export type HeaderFooter = { differentFirst?: boolean; differentOddEven?: boolean; oddHeader?: string; oddFooter?: string; evenHeader?: string; evenFooter?: string; firstHeader?: string; firstFooter?: string; alignWithMargins?: boolean; scaleWithDoc?: boolean };
export type WorksheetView = { state?: 'normal' | 'frozen' | 'split'; xSplit?: number; ySplit?: number; topLeftCell?: string; activeCell?: string; activePane?: string; showGridLines?: boolean; showRowColHeaders?: boolean; showRuler?: boolean; rightToLeft?: boolean; zoomScale?: number; zoomScaleNormal?: number; style?: 'pageBreakPreview' | 'pageLayout'; tabSelected?: boolean; workbookViewId?: number };
export type WorkbookView = { x?: number; y?: number; width?: number; height?: number; firstSheet?: number; activeTab?: number; visibility?: 'visible' | 'hidden' | 'veryHidden'; minimized?: boolean; showHorizontalScroll?: boolean; showVerticalScroll?: boolean; showSheetTabs?: boolean };
export type WorksheetProperties = { tabColor?: import('./model.js').Color; outlineLevelCol?: number; outlineLevelRow?: number; defaultRowHeight?: number; defaultColWidth?: number; dyDescent?: number; outlineProperties?: { summaryBelow?: boolean; summaryRight?: boolean } };
export type ConditionalFormattingRule = {
	type: 'expression' | 'cellIs' | 'top10' | 'aboveAverage' | 'colorScale' | 'iconSet' | 'dataBar' | 'containsText' | 'timePeriod';
	priority?: number; stopIfTrue?: boolean; operator?: string; formulae?: Array<string | number>; style?: Style; rank?: number; percent?: boolean; bottom?: boolean; aboveAverage?: boolean; equalAverage?: boolean; stdDev?: number;
	cfvo?: Array<{ type: string; value?: string | number; gte?: boolean }>; color?: import('./model.js').Color[]; iconSet?: string; reverse?: boolean; showValue?: boolean; text?: string; timePeriod?: string;
	direction?: string; borderColor?: import('./model.js').Color; negativeBorderColor?: import('./model.js').Color; negativeFillColor?: import('./model.js').Color; axisColor?: import('./model.js').Color; custom?: boolean; icons?: Array<{ iconSet: string; iconId: number }>;
	minLength?: number; maxLength?: number; gradient?: boolean; border?: boolean; negativeBarColorSameAsPositive?: boolean; negativeBarBorderColorSameAsPositive?: boolean; axisPosition?: string;
};
export type ConditionalFormatting = { ref: string; rules: ConditionalFormattingRule[] };
export type Image = { extension: 'png' | 'jpeg' | 'gif'; buffer?: Uint8Array | ArrayBuffer; base64?: string };
export type ImageAnchor = { col: number; row: number; nativeCol?: number; nativeRow?: number; nativeColOff?: number; nativeRowOff?: number };
export type ImageRange = string | { tl: ImageAnchor; br?: ImageAnchor; ext?: { width: number; height: number }; editAs?: 'oneCell' | 'absolute' | 'twoCell'; hyperlinks?: { hyperlink: string; tooltip?: string } };
export type WorksheetImage = { imageId: number; range: ImageRange };
export type DefinedName = { name: string; ranges: string[]; localSheetId?: number };
export type TableColumn = { name: string; filterButton?: boolean; totalsRowLabel?: string; totalsRowFunction?: 'none' | 'average' | 'countNums' | 'count' | 'max' | 'min' | 'stdDev' | 'var' | 'sum' | 'custom'; totalsRowFormula?: string; totalsRowResult?: CellValue; style?: Style };
export type TableModel = { name: string; displayName?: string; ref: string; headerRow?: boolean; totalsRow?: boolean; style?: { theme?: string | null; showFirstColumn?: boolean; showLastColumn?: boolean; showRowStripes?: boolean; showColumnStripes?: boolean }; columns: TableColumn[]; rows: CellValue[][] };
export type ColumnDefinition = { header?: string | string[]; key?: string; width?: number; hidden?: boolean; outlineLevel?: number; style?: Style };
export type RowValues = unknown[] | Record<string, unknown>;

function nameLocation(sheet: string, address: string): string {
	return `'${sheet.replace(/'/g, "''")}'!${address.replace(/([A-Z]+)([1-9]\d*)/g, '$$$1$$$2')}`;
}
function locationKey(location: string): string {
	const delimiter = location.lastIndexOf('!');
	if (delimiter < 0) return location.toLowerCase();
	const sheet = location.slice(0, delimiter).replace(/^'|'$/g, '').replace(/''/g, "'");
	return `${sheet}!${location.slice(delimiter + 1).replace(/\$/g, '')}`.toLowerCase();
}
function sameName(a: string, b: string): boolean { return a.toLowerCase() === b.toLowerCase(); }
export class DefinedNames {
	model: DefinedName[] = [];
	add(location: string, name: string): void {
		if (!/^[A-Za-z_\\][\w.\\]*$/.test(name) || /^[A-Z]{1,3}[1-9]\d*$/i.test(name)) throw new XlsxError('Invalid defined name.');
		if (!location) throw new XlsxError('Invalid defined name location.');
		let entry = this.model.find(item => sameName(item.name, name) && item.localSheetId === undefined);
		if (!entry) this.model.push(entry = { name, ranges: [] });
		if (!entry.ranges.some(range => locationKey(range) === locationKey(location))) entry.ranges.push(location);
	}
	remove(location: string, name: string): void {
		const entry = this.model.find(item => sameName(item.name, name)); if (!entry) return;
		entry.ranges = entry.ranges.filter(range => locationKey(range) !== locationKey(location)); this.model = this.model.filter(item => item.ranges.length);
	}
	getRanges(name: string): DefinedName { return { name, ranges: [...(this.model.find(item => sameName(item.name, name))?.ranges ?? [])] }; }
	getNames(location: string): string[] { return this.model.filter(item => item.ranges.some(range => locationKey(range) === locationKey(location))).map(item => item.name); }
	addEx(address: { sheetName: string; address: string }, name: string): void { this.add(nameLocation(address.sheetName, address.address), name); }
	getNamesEx(address: { sheetName: string; address: string }): string[] { return this.getNames(nameLocation(address.sheetName, address.address)); }
	removeEx(address: { sheetName: string; address: string }, name: string): void { this.remove(nameLocation(address.sheetName, address.address), name); }
	removeAllNames(address: { sheetName: string; address: string }): void {
		const location = nameLocation(address.sheetName, address.address); for (const name of this.getNames(location)) this.remove(location, name);
	}
}

const totals = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, var: 110, sum: 109 };
function totalValue(table: TableModel, column: TableColumn): CellValue {
	if (column.totalsRowLabel !== undefined) return column.totalsRowLabel;
	if (column.totalsRowFunction === 'custom') return { formula: column.totalsRowFormula ?? '', ...(column.totalsRowResult === undefined ? {} : { result: column.totalsRowResult }) } as CellValue;
	const code = totals[column.totalsRowFunction as keyof typeof totals];
	return code ? { formula: `SUBTOTAL(${code},${table.name}[${column.name.replace(/([\[\]#'@])/g, "'$1")}])` } : null;
}
export class Table {
	private previous?: { row: number; column: number; rows: number; columns: number };
	constructor(readonly sheet: Worksheet, readonly model: TableModel, commit = true) {
		if (commit) this.commit();
		else { const start = parseAddress(model.ref); this.previous = { ...start, rows: model.rows.length + Number(this.headerRow) + Number(this.totalsRow), columns: model.columns.length }; }
	}
	get name(): string { return this.model.name; }
	get ref(): string { return this.model.ref; } set ref(value: string) { this.model.ref = value; }
	get headerRow(): boolean { return this.model.headerRow !== false; } set headerRow(value: boolean) { this.model.headerRow = value; }
	get totalsRow(): boolean { return !!this.model.totalsRow; } set totalsRow(value: boolean) { this.model.totalsRow = value; }
	get style() { return this.model.style; } set style(value: TableModel['style']) { this.model.style = value; }
	getColumn(index: number): TableColumn { const column = this.model.columns[index]; if (!column) throw new XlsxError('Invalid table column.'); return column; }
	addRow(values: CellValue[], index = this.model.rows.length): void { this.checkIndex(index, this.model.rows.length, true); this.model.rows.splice(index, 0, values); }
	removeRows(index: number, count = 1): void { this.checkIndex(index, this.model.rows.length); this.model.rows.splice(index, count); }
	addColumn(column: TableColumn, values: CellValue[] = [], index = this.model.columns.length): void {
		this.checkIndex(index, this.model.columns.length, true); this.model.columns.splice(index, 0, column); this.model.rows.forEach((row, i) => row.splice(index, 0, values[i] ?? null));
	}
	removeColumns(index: number, count = 1): void { this.checkIndex(index, this.model.columns.length); this.model.columns.splice(index, count); this.model.rows.forEach(row => row.splice(index, count)); }
	private checkIndex(index: number, length: number, append = false): void { if (!Number.isInteger(index) || index < 0 || index >= length + Number(append)) throw new XlsxError('Invalid table index.'); }
	private validate(): void {
		if (!/^[A-Za-z_][\w.]*$/.test(this.name) || /^[A-Z]{1,3}[1-9]\d*$/i.test(this.name)) throw new XlsxError('Invalid table name.');
		if (!this.model.columns.length || new Set(this.model.columns.map(col => col.name.toLowerCase())).size !== this.model.columns.length) throw new XlsxError('Invalid table columns.');
		if (this.model.rows.some(row => row.length > this.model.columns.length)) throw new XlsxError('Table row exceeds column count.');
	}
	commit(): void {
		this.validate(); const start = parseAddress(this.ref); const rows = this.model.rows.length + Number(this.headerRow) + Number(this.totalsRow);
		cellAddress(start.row + Math.max(rows, 1) - 1, start.column + this.model.columns.length - 1);
		if (this.previous) this.clearPrevious();
		const values: CellValue[][] = []; if (this.headerRow) values.push(this.model.columns.map(column => column.name));
		values.push(...this.model.rows); if (this.totalsRow) values.push(this.model.columns.map(column => totalValue(this.model, column)));
		values.forEach((row, index) => row.forEach((value, column) => { this.sheet.getCell(start.row + index, start.column + column).value = value; }));
		this.previous = { ...start, rows, columns: this.model.columns.length };
	}
	private clearPrevious(): void {
		const previous = this.previous!;
		for (let row = 0; row < previous.rows; row++) for (let column = 0; column < previous.columns; column++) this.sheet.getCell(previous.row + row, previous.column + column).value = null;
	}
}

function base64(bytes: Uint8Array): string { return btoa(Array.from(bytes, byte => String.fromCharCode(byte)).join('')); }
export async function protectionHash(password: string, options: SheetProtection): Promise<SheetProtection> {
	const spinCount = options.spinCount ?? 100_000;
	if (!Number.isSafeInteger(spinCount) || spinCount < 0 || spinCount > 10_000_000) throw new XlsxError('Invalid protection spinCount.');
	const protection: SheetProtection = { ...options, sheet: true };
	if (!password) return protection;
	const salt = crypto.getRandomValues(new Uint8Array(16)); const pass = new Uint8Array(password.length * 2);
	for (let i = 0; i < password.length; i++) { const code = password.charCodeAt(i); pass[i * 2] = code; pass[i * 2 + 1] = code >>> 8; }
	let data = new Uint8Array(salt.length + pass.length); data.set(salt); data.set(pass, salt.length);
	let hash = new Uint8Array(await crypto.subtle.digest('SHA-512', data));
	for (let i = 0; i < spinCount; i++) { data = new Uint8Array(hash.length + 4); data.set(hash); new DataView(data.buffer).setUint32(hash.length, i, true); hash = new Uint8Array(await crypto.subtle.digest('SHA-512', data)); }
	return { ...protection, algorithmName: 'SHA-512', saltValue: base64(salt), hashValue: base64(hash), spinCount };
}
