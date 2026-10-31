import { cellAddress, parseAddress, validateRow, validateColumn, columnLetter, XlsxError, type Address } from './model-address.js';
export { cellAddress, parseAddress, XlsxError, XlsxLimitError } from './model-address.js';
import { checkStructure, shiftedMerges, validateSplice, moveRows, moveColumns, cloneRow, unmergeMembers } from './structure.js';
import { DefinedNames, Table, protectionHash, type DataValidation, type CellNote, type Protection, type SheetProtection, type HeaderFooter, type WorksheetView, type WorkbookView, type WorksheetProperties, type ConditionalFormatting, type Image, type ImageRange, type WorksheetImage, type TableModel, type ColumnDefinition, type RowValues } from './model-features.js';
import { sharedFormula } from './formula.js';
export * from './model-features.js';

export type FormulaResult = string | number | boolean | { error: string };
export type FormulaValue = { formula: string; result?: FormulaResult; shareType?: 'shared' | 'array'; ref?: string };
export type CellValue = string | number | boolean | Date | null | FormulaValue | { sharedFormula: string; result?: FormulaResult } | { error: string } | { richText: Array<{ text: string; font?: Font }> } | { text: string; hyperlink: string; tooltip?: string };
export type Color = { argb?: string; theme?: number; indexed?: number; tint?: number; auto?: boolean };
export type Font = { name?: string; size?: number; bold?: boolean; italic?: boolean; color?: Color; underline?: boolean | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting'; strike?: boolean; outline?: boolean; shadow?: boolean; vertAlign?: 'superscript' | 'subscript'; family?: number; charset?: number; scheme?: 'minor' | 'major' | 'none'; condense?: boolean; extend?: boolean };
export type Alignment = { horizontal?: 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed'; vertical?: 'top' | 'middle' | 'bottom' | 'justify' | 'distributed'; wrapText?: boolean; shrinkToFit?: boolean; indent?: number; readingOrder?: 'rtl' | 'ltr' | number; textRotation?: number | 'vertical'; justifyLastLine?: boolean; relativeIndent?: number };
export type Fill = { type: 'pattern'; pattern: string; fgColor?: Color; bgColor?: Color } | { type: 'gradient'; gradient: 'angle' | 'path'; degree?: number; center?: { left: number; top: number; right?: number; bottom?: number }; stops: Array<{ position: number; color: Color }> };
export type Border = { style?: 'thin' | 'dotted' | 'dashDot' | 'hair' | 'dashDotDot' | 'slantDashDot' | 'mediumDashed' | 'mediumDashDotDot' | 'mediumDashDot' | 'medium' | 'double' | 'thick' | 'dashed'; color?: Color };
export type Borders = { top?: Border; left?: Border; bottom?: Border; right?: Border; diagonal?: Border & { up?: boolean; down?: boolean } };
export type Style = { font?: Font; alignment?: Alignment; fill?: Fill; numFmt?: string; border?: Borders; protection?: Protection };
export type PageSetup = { orientation?: 'portrait' | 'landscape'; paperSize?: number; fitToPage?: boolean; fitToWidth?: number; fitToHeight?: number; horizontalCentered?: boolean; verticalCentered?: boolean; printTitlesRow?: string; printTitlesColumn?: string; printArea?: string; horizontalDpi?: number; verticalDpi?: number; pageOrder?: 'downThenOver' | 'overThenDown'; blackAndWhite?: boolean; draft?: boolean; cellComments?: 'atEnd' | 'asDisplayed' | 'None'; errors?: 'dash' | 'blank' | 'NA' | 'displayed'; scale?: number; showRowColHeaders?: boolean; showGridLines?: boolean; firstPageNumber?: number; useFirstPageNumber?: boolean; copies?: number; margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number } };
export type WorksheetOptions = { views?: WorksheetView[]; pageSetup?: PageSetup; headerFooter?: HeaderFooter; properties?: WorksheetProperties; state?: 'visible' | 'hidden' | 'veryHidden' };

function validateWorksheetName(name: string): void {
	if (!name || name.length > 31 || /[\\/*?:\[\]]/.test(name) || name.startsWith("'") || name.endsWith("'")) throw new XlsxError('Invalid or duplicate worksheet name.');
}

function supportedValue(value: unknown): boolean {
	if (value === null || value instanceof Date || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return true;
	if (typeof value !== 'object' || Array.isArray(value)) return false;
	return 'formula' in value || 'sharedFormula' in value || 'error' in value || 'richText' in value || 'hyperlink' in value;
}
function formulaFillValue(value: FormulaValue, first: boolean, range: string, shareType: 'shared' | 'array'): CellValue {
	if (shareType !== 'array') return value;
	return first ? { ...value, shareType, ref: range } : value.result ?? null;
}

function formulaResult(results: FormulaResult[] | FormulaResult[][] | ((row: number, column: number) => FormulaResult) | undefined, row: number, column: number, start: Address, width: number): FormulaResult | undefined {
	if (typeof results === 'function') return results(row, column);
	if (!results) return undefined;
	return Array.isArray(results[0]) ? (results as FormulaResult[][])[row - start.row]?.[column - start.column] : (results as FormulaResult[])[(row - start.row) * width + column - start.column];
}

class Styled {
	style: Style = {};
	get fill(): Fill | undefined { return this.style.fill; }
	set fill(value: Fill | undefined) { this.style.fill = value; }
	get protection(): Protection { return (this.style.protection ??= {}); }
	set protection(value: Protection) { this.style.protection = value; }
	get border(): Borders {
		return (this.style.border ??= {});
	}
	set border(value: Borders) {
		this.style.border = value;
	}
	get font(): Font {
		return (this.style.font ??= {});
	}
	set font(value: Font) {
		this.style.font = value;
	}
	get alignment(): Alignment {
		return (this.style.alignment ??= {});
	}
	set alignment(value: Alignment) {
		this.style.alignment = value;
	}
	get numFmt(): string {
		return this.style.numFmt ?? 'General';
	}
	set numFmt(value: string) {
		this.style.numFmt = value;
	}
}

export class Column extends Styled {
	width?: number;
	key?: string;
	header?: string | string[];
	hidden = false;
	outlineLevel = 0;
	get collapsed(): boolean { return this.outlineLevel > 0 && this.outlineLevel >= (this.sheet?.properties.outlineLevelCol ?? 0); }
	constructor(public number: number, readonly sheet?: Worksheet) {
		super();
		columnLetter(number);
	}
	get letter() {
		return columnLetter(this.number);
	}
	eachCell(callback: (cell: Cell, row: number) => void): void;
	eachCell(options: { includeEmpty?: boolean }, callback: (cell: Cell, row: number) => void): void;
	eachCell(
		options: { includeEmpty?: boolean } | ((cell: Cell, row: number) => void),
		callback?: (cell: Cell, row: number) => void
	): void {
		if (!this.sheet) throw new XlsxError('Column iteration requires an owning worksheet.');
		const visit = typeof options === 'function' ? options : callback!;
		if (typeof options !== 'function' && options.includeEmpty) {
			const last = this.sheet.rowCount;
			for (let row = 1; row <= last; row++) visit(this.sheet.getCell(row, this.number), row);
		} else {
			for (const [number, row] of [...this.sheet.rows].sort(([a], [b]) => a - b)) {
				const cell = row.cells.get(this.number);
				if (cell && cell.value !== null) visit(cell, number);
			}
		}
	}
}

export class Cell extends Styled {
	private content: CellValue = null;
	master?: Cell;
	dataValidation?: DataValidation;
	note?: string | CellNote;
	override get protection(): Protection { return (this.style.protection ??= { ...this.resolvedStyle.protection }); }
	override set protection(value: Protection) { this.style.protection = value; }
	get hyperlink(): string | undefined { const value = this.value; return value && typeof value === 'object' && 'hyperlink' in value ? value.hyperlink : undefined; }
	private get fullAddress() { return { sheetName: this.row.sheet.name, address: this.address }; }
	get names(): string[] { return this.row.sheet.workbook?.definedNames.getNamesEx(this.fullAddress) ?? []; }
	set names(names: string[]) { this.row.sheet.workbook?.definedNames.removeAllNames(this.fullAddress); for (const name of names) this.addName(name); }
	get name(): string | undefined { return this.names[0]; }
	set name(name: string | undefined) { this.names = name === undefined ? [] : [name]; }
	addName(name: string): void { if (!this.row.sheet.workbook) throw new XlsxError('Named cells require an owning workbook.'); this.row.sheet.workbook.definedNames.addEx(this.fullAddress, name); }
	removeName(name: string): void { this.row.sheet.workbook?.definedNames.removeEx(this.fullAddress, name); }
	removeAllNames(): void { this.row.sheet.workbook?.definedNames.removeAllNames(this.fullAddress); }
	constructor(
		readonly row: Row,
		public column: number
	) {
		super();
	}
	get address() {
		return cellAddress(this.row.number, this.column);
	}
	get value(): CellValue {
		return this.master ? this.master.value : this.content;
	}
	set value(value: CellValue) {
		if (this.master) this.master.value = value;
		else this.content = value;
	}
	get text(): string {
		const value = this.value;
		if (value === null) return '';
		if (typeof value !== 'object' || value instanceof Date) return String(value);
		if ('richText' in value) return value.richText.map(run => run.text).join('');
		if ('hyperlink' in value) return value.text;
		if ('error' in value) return value.error;
		return typeof value.result === 'object' ? value.result.error : String(value.result ?? '');
	}
	get resolvedStyle(): Style {
		return {
			...this.row.sheet.getColumn(this.column).style,
			...this.row.style,
			...this.master?.style,
			...this.style
		};
	}
	override get border(): Borders {
		return (this.style.border ??= structuredClone(this.resolvedStyle.border ?? {}));
	}
	override set border(value: Borders) {
		this.style.border = value;
	}
	override get font(): Font {
		return (this.style.font ??= { ...this.resolvedStyle.font });
	}
	override set font(value: Font) {
		this.style.font = value;
	}
	override get alignment(): Alignment {
		return (this.style.alignment ??= { ...this.resolvedStyle.alignment });
	}
	override set alignment(value: Alignment) {
		this.style.alignment = value;
	}
	override get numFmt() {
		return this.resolvedStyle.numFmt ?? 'General';
	}
	override set numFmt(value: string) {
		this.style.numFmt = value;
	}
	override get fill(): Fill | undefined { return this.resolvedStyle.fill; }
	override set fill(value: Fill | undefined) { this.style.fill = value; }
}

export class Row extends Styled {
	readonly cells = new Map<number, Cell>();
	height?: number;
	hidden = false;
	outlineLevel = 0;
	get collapsed(): boolean { return this.outlineLevel > 0 && this.outlineLevel >= (this.sheet.properties.outlineLevelRow ?? 0); }
	addPageBreak(): void { if (!this.sheet.rowBreaks.some(item => item.id === this.number)) this.sheet.rowBreaks.push({ id: this.number, max: 16_383, man: true }); }
	constructor(
		readonly sheet: Worksheet,
		public number: number
	) {
		super();
		validateRow(number);
	}
	get cellCount(): number {
		return Math.max(0, ...this.cells.keys());
	}
	getCell(column: number | string): Cell {
		if (typeof column === 'string') column = this.sheet.getColumn(column).number;
		validateColumn(column);
		let cell = this.cells.get(column);
		if (!cell) {
			cell = new Cell(this, column);
			this.cells.set(column, cell);
		}
		return cell;
	}
	set values(values: RowValues) {
		if (Array.isArray(values)) { this.replaceArrayValues(values); return; }
		const entries = [...this.sheet.columnDefinitions].filter(([, column]) => column.key !== undefined && Object.hasOwn(values, column.key!)).map(([number, column]) => [number, values[column.key!]] as const);
		for (const [, value] of entries) if (value !== undefined && !supportedValue(value)) throw new XlsxError('Unsupported cell value.');
		this.cells.clear();
		for (const [number, value] of entries) if (value !== undefined && value !== null) this.getCell(number).value = value as CellValue;
	}
	private replaceArrayValues(values: unknown[]): void {
		// Snapshot getters once, without allocating a tuple for every cell.
		const snapshot = values.slice();
		for (const value of snapshot) if (value !== undefined && !supportedValue(value)) throw new XlsxError('Unsupported cell value.');
		this.cells.clear();
		for (let index = 0; index < snapshot.length; index++) {
			const value = snapshot[index];
			if (value !== undefined && value !== null) this.getCell(index + 1).value = value as CellValue;
		}
	}
	get values(): CellValue[] {
		const values: CellValue[] = [];
		for (const [column, cell] of this.cells)
			if (cell.value !== null) values[column] = cell.value;
		return values;
	}
	get actualCellCount(): number { let count = 0; for (const cell of this.cells.values()) if (cell.value !== null) count++; return count; }
	eachCell(callback: (cell: Cell, column: number) => void): void;
	eachCell(options: { includeEmpty?: boolean }, callback: (cell: Cell, column: number) => void): void;
	eachCell(options: { includeEmpty?: boolean } | ((cell: Cell, column: number) => void), callback?: (cell: Cell, column: number) => void): void {
		const visit = typeof options === 'function' ? options : callback!;
		if (typeof options !== 'function' && options.includeEmpty) {
			const last = this.cellCount; for (let column = 1; column <= last; column++) visit(this.getCell(column), column); return;
		}
		for (const [column, cell] of [...this.cells].sort(([a], [b]) => a - b)) if (cell.value !== null) visit(cell, column);
	}
}

export class Worksheet {
	private sheetName = '';
	get name(): string { return this.sheetName; }
	set name(name: string) {
		validateWorksheetName(name);
		if (this.workbook?.worksheets.some(sheet => sheet !== this && sheet.name.toLowerCase() === name.toLowerCase())) throw new XlsxError('Invalid or duplicate worksheet name.');
		if (this.sheetName && this.sheetName !== name) checkStructure(this);
		this.sheetName = name;
	}
	private lastRow = 0;
	readonly rows = new Map<number, Row>();
	readonly columnDefinitions = new Map<number, Column>();
	readonly merges: string[] = [];
	views?: WorksheetOptions['views'];
	pageSetup: PageSetup;
	headerFooter: HeaderFooter = {};
	properties: WorksheetProperties;
	state: 'visible' | 'hidden' | 'veryHidden';
	readonly tables = new Map<string, Table>();
	conditionalFormattings: ConditionalFormatting[] = [];
	images: WorksheetImage[] = [];
	backgroundImageId?: number;
	sheetProtection?: SheetProtection;
	rowBreaks: Array<{ id: number; min?: number; max?: number; man?: boolean }> = [];
	colBreaks: Array<{ id: number; min?: number; max?: number; man?: boolean }> = [];
	autoFilter?: { from: string | Address; to: string | Address };
	constructor(
		name: string,
		options: WorksheetOptions = {},
		readonly workbook?: Workbook,
		public id: number = 0
	) {
		this.name = name;
		this.views = options.views;
		this.pageSetup = options.pageSetup ?? {};
		this.headerFooter = options.headerFooter ?? {};
		this.properties = options.properties ?? {};
		this.state = options.state ?? 'visible';
	}
	get rowCount(): number {
		return this.lastRow;
	}
	get actualRowCount(): number {
		let count = 0;
		for (const row of this.rows.values())
			if ([...row.cells.values()].some((cell) => cell.value !== null)) count++;
		return count;
	}
	get columnCount(): number {
		let count = 0;
		for (const row of this.rows.values())
			count = Math.max(count, row.cellCount);
		return count;
	}
	getRow(number: number): Row {
		validateRow(number);
		let row = this.rows.get(number);
		if (!row) {
			row = new Row(this, number);
			this.rows.set(number, row);
			this.lastRow = Math.max(this.lastRow, number);
		}
		return row;
	}
	addRow(values: RowValues): Row {
		const row = this.getRow(this.rowCount + 1);
		row.values = values;
		return row;
	}
	getCell(address: string): Cell;
	getCell(row: number, column: number): Cell;
	getCell(address: string | number, column?: number): Cell {
		const position =
			typeof address === 'string'
				? parseAddress(address)
				: { row: address, column: column! };
		return this.getRow(position.row).getCell(position.column);
	}
	getColumn(number: number | string): Column {
		if (typeof number === 'string') {
			const keyed = [...this.columnDefinitions.values()].find(column => column.key === number);
			if (keyed) return keyed;
			number = parseAddress(number + '1').column;
		}
		let column = this.columnDefinitions.get(number);
		if (!column) {
			column = new Column(number, this);
			this.columnDefinitions.set(number, column);
		}
		return column;
	}
	get columns(): Column[] { return [...this.columnDefinitions.values()].sort((a, b) => a.number - b.number); }
	set columns(columns: ColumnDefinition[]) {
		this.columnDefinitions.clear();
		columns.forEach((definition, index) => {
			const column = this.getColumn(index + 1); Object.assign(column, definition);
			if (definition.header !== undefined) {
				const headers = Array.isArray(definition.header) ? definition.header : [definition.header];
				headers.forEach((header, row) => { this.getCell(row + 1, index + 1).value = header; });
			}
		});
	}
	eachRow(callback: (row: Row, number: number) => void): void;
	eachRow(options: { includeEmpty?: boolean }, callback: (row: Row, number: number) => void): void;
	eachRow(options: { includeEmpty?: boolean } | ((row: Row, number: number) => void), callback?: (row: Row, number: number) => void): void {
		const visit = typeof options === 'function' ? options : callback!;
		if (typeof options !== 'function' && options.includeEmpty) {
			const last = this.rowCount; for (let row = 1; row <= last; row++) visit(this.getRow(row), row); return;
		}
		for (const [number, row] of [...this.rows].sort(([a], [b]) => a - b)) if (row.values.length > 0) visit(row, number);
	}
	addRows(rows: RowValues[]): Row[] { return rows.map(values => this.addRow(values)); }
	get actualColumnCount(): number { const columns = new Set<number>(); for (const row of this.rows.values()) for (const [column, cell] of row.cells) if (cell.value !== null) columns.add(column); return columns.size; }
	insertRow(position: number, values: RowValues): Row { this.spliceRows(position, 0, values); return this.getRow(position); }
	insertRows(position: number, values: RowValues[]): Row[] { this.spliceRows(position, 0, ...values); return values.map((_, index) => this.getRow(position + index)); }
	spliceRows(start: number, count: number, ...inserts: RowValues[]): void {
		validateSplice(start, count, 1_048_576); checkStructure(this);
		const merges = shiftedMerges(this, 'row', start, count, inserts.length);
		const prepared = inserts.map((values, index) => { const row = new Row(this, start + index); row.values = values; return row; });
		this.lastRow = moveRows(this, start, count, inserts.length);
		this.merges.splice(0, this.merges.length, ...merges);
		for (const row of prepared) { this.rows.set(row.number, row); this.lastRow = Math.max(this.lastRow, row.number); }
	}
	spliceColumns(start: number, count: number, ...inserts: unknown[][]): void {
		validateSplice(start, count, 16_384); checkStructure(this);
		const merges = shiftedMerges(this, 'column', start, count, inserts.length);
		for (const column of inserts) { if (column.length) validateRow(column.length); for (const value of column) if (value !== undefined && !supportedValue(value)) throw new XlsxError('Unsupported cell value.'); }
		moveColumns(this, start, count, inserts.length); this.merges.splice(0, this.merges.length, ...merges);
		inserts.forEach((column, index) => column.forEach((value, row) => { if (value !== undefined) this.getCell(row + 1, start + index).value = value as CellValue; }));
	}
	duplicateRow(number: number, count: number, insert = false): void {
		if (!Number.isInteger(count) || count < 0) throw new XlsxError('Invalid duplicate count.');
		checkStructure(this); const source = this.getRow(number);
		this.spliceRows(number + 1, insert ? 0 : count, ...Array.from({ length: count }, () => []));
		for (let index = 1; index <= count; index++) cloneRow(source, this.getRow(number + index));
	}
	unMergeCells(range: string): void {
		const [first, last = first] = range.split(':').map(parseAddress);
		for (let index = this.merges.length - 1; index >= 0; index--) {
			const [a, b] = this.merges[index].split(':').map(parseAddress);
			if (a.row > last.row || b.row < first.row || a.column > last.column || b.column < first.column) continue;
			unmergeMembers(this, a, b);
			this.merges.splice(index, 1);
		}
	}
	addConditionalFormatting(format: ConditionalFormatting): void { this.conditionalFormattings.push(format); }
	removeConditionalFormatting(index?: number): void { if (index === undefined) this.conditionalFormattings = []; else this.conditionalFormattings.splice(index, 1); }
	addTable(model: TableModel): Table {
		const sheets = this.workbook?.worksheets ?? [this];
		if (sheets.some(sheet => [...sheet.tables.keys()].some(name => name.toLowerCase() === model.name.toLowerCase()))) throw new XlsxError('Duplicate table name.');
		const table = new Table(this, model); this.tables.set(model.name, table); return table;
	}
	getTable(name: string): Table | undefined { return this.tables.get(name); }
	getTables(): Table[] { return [...this.tables.values()]; }
	removeTable(name: string): void { this.tables.delete(name); }
	addImage(imageId: number, range: ImageRange): void { this.checkImage(imageId); this.images.push({ imageId, range }); }
	getImages(): WorksheetImage[] { return this.images; }
	addBackgroundImage(imageId: number): void { this.checkImage(imageId); this.backgroundImageId = imageId; }
	getBackgroundImageId(): number | undefined { return this.backgroundImageId; }
	private checkImage(imageId: number): void { if (!this.workbook?.getImage(imageId)) throw new XlsxError('Unknown workbook image.'); }
	async protect(password: string, options: SheetProtection = {}): Promise<void> { this.sheetProtection = await protectionHash(password, options); }
	unprotect(): void { this.sheetProtection = undefined; }
	fillFormula(range: string, formula: string, results?: FormulaResult[] | FormulaResult[][] | ((row: number, column: number) => FormulaResult), shareType: 'shared' | 'array' = 'shared'): void {
		const [start, end = start] = range.split(':').map(parseAddress); const translate = sharedFormula(formula, start);
		if (start.row > end.row || start.column > end.column) throw new XlsxError('Invalid formula range.');
		const width = end.column - start.column + 1;
		for (let row = start.row; row <= end.row; row++) for (let column = start.column; column <= end.column; column++) {
			const result = formulaResult(results, row, column, start, width);
			const cache = result === undefined ? {} : { result };
			const value: FormulaValue = { formula: translate({ row, column }), ...cache };
			this.getCell(row, column).value = formulaFillValue(value, row === start.row && column === start.column, range, shareType);
		}
	}
	mergeCells(range: string): void;
	mergeCells(top: number, left: number, bottom: number, right: number): void;
	mergeCells(
		range: string | number,
		left?: number,
		bottom?: number,
		right?: number
	): void {
		const [start, end] =
			typeof range === 'string'
				? range.split(':').map(parseAddress)
				: [
						{ row: range, column: left! },
						{ row: bottom!, column: right! }
					];
		if (!end || start.row > end.row || start.column > end.column)
			throw new XlsxError('Invalid merge range.');
		const master = this.getCell(start.row, start.column);
		for (let row = start.row; row <= end.row; row++)
			for (let column = start.column; column <= end.column; column++) {
				const cell = this.getCell(row, column);
				if (
					cell.master ||
					(cell === master &&
						this.merges.some((merge) => merge.startsWith(master.address + ':')))
				)
					throw new XlsxError('Overlapping merge ranges.');
				if (cell !== master) cell.master = master;
			}
		this.merges.push(`${master.address}:${cellAddress(end.row, end.column)}`);
	}
}

export class Workbook {
	readonly worksheets: Worksheet[] = [];
	private nextSheetId = 1;
	readonly definedNames = new DefinedNames();
	media: Image[] = [];
	theme?: string;
	properties: { date1904?: boolean } = {};
	views: WorkbookView[] = [];
	lastPrinted?: Date;
	title?: string;
	subject?: string;
	description?: string;
	keywords?: string;
	category?: string;
	company?: string;
	manager?: string;
	addImage(image: Image): number {
		if (!['png', 'jpeg', 'gif'].includes(image.extension) || (!image.buffer && !image.base64)) throw new XlsxError('Invalid workbook image.');
		this.media.push(image); return this.media.length - 1;
	}
	getImage(id: number): Image | undefined { return this.media[id]; }
	getWorksheetById(id: number): Worksheet | undefined { return this.worksheets.find(sheet => sheet.id === id); }
	removeWorksheet(id: number): void { const index = this.worksheets.findIndex(sheet => sheet.id === id); if (index >= 0) { checkStructure(this.worksheets[index]); this.worksheets.splice(index, 1); } }
	eachSheet(callback: (sheet: Worksheet, id: number) => void): void { this.worksheets.forEach(sheet => callback(sheet, sheet.id)); }
	creator = 'MinkExcel';
	lastModifiedBy?: string;
	created = new Date();
	modified = this.created;
	calcProperties = { fullCalcOnLoad: true };
	addWorksheet(name: string, options?: WorksheetOptions): Worksheet {
		if (
			!name ||
			name.length > 31 ||
			/[\\/*?:\[\]]/.test(name) ||
			name.startsWith("'") ||
			name.endsWith("'") ||
			this.worksheets.some(
				(sheet) => sheet.name.toLowerCase() === name.toLowerCase()
			)
		)
			throw new XlsxError('Invalid or duplicate worksheet name.');
		for (const sheet of this.worksheets) this.nextSheetId = Math.max(this.nextSheetId, sheet.id + 1);
		const sheet = new Worksheet(name, options, this, this.nextSheetId++);
		this.worksheets.push(sheet);
		return sheet;
	}
	getWorksheet(name: string | number): Worksheet | undefined {
		return typeof name === 'number'
			? Number.isInteger(name) && name > 0 ? this.worksheets[name - 1] : undefined
			: this.worksheets.find((sheet) => sheet.name === name);
	}
}
