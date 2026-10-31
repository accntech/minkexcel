import { Table, XlsxError, XlsxLimitError, parseAddress, type Workbook, type Worksheet, type Style, type DataValidation, type TableColumn, type TableModel, type ImageAnchor, type ImageRange, type CellNote } from './model.js';
import { child, children, decodeExcelText, stringText, type XmlNode } from './xml.js';
import { parseFont } from './styles.js';
import { relationshipPath, relationshipId } from './feature-common.js';
import { readConditionalFormatting, readProtection } from './feature-rules.js';

export type FeatureReadContext = {
	hasPart(path: string): boolean;
	readXml(path: string): Promise<XmlNode>;
	readBytes(path: string): Promise<Uint8Array>;
	resolveTarget(owner: string, target: string): string;
	differentialStyles: Style[];
	limits?: { rows: number; columns: number; cells: number };
};
type Relationship = { id: string; type: string; target: string; external: boolean };
type Range = { start: ReturnType<typeof parseAddress>; end: ReturnType<typeof parseAddress> };
const imageIds = /* @__PURE__ */ new WeakMap<Workbook, Map<string, number>>();
class FeatureReader {
	private consumed = 0;
	private relationships: Relationship[] = [];
	constructor(private book: Workbook, private sheet: Worksheet, private owner: string, private context: FeatureReadContext) {}
	private range(ref: string): Range {
		const limits = this.context.limits ?? { rows: 10_000, columns: 100, cells: 100_000 };
		const tokens = ref.replace(/\$/g, '').split(':');
		if (tokens.length > 2) throw new XlsxError('Invalid feature range.');
		const start = parseAddress(tokens[0]), end = parseAddress(tokens[1] ?? tokens[0]);
		if (start.row > end.row || start.column > end.column) throw new XlsxError('Invalid feature range.');
		this.consumed += (end.row - start.row + 1) * (end.column - start.column + 1);
		if (end.row - 1 > limits.rows || end.column > limits.columns || this.consumed > limits.cells) throw new XlsxLimitError('Worksheet feature range exceeds the import limit.');
		return { start, end };
	}
	private eachCell(ref: string, visit: (cell: ReturnType<Worksheet['getCell']>) => void): void {
		for (const part of ref.trim().split(/\s+/)) {
			const { start, end } = this.range(part);
			for (let row = start.row; row <= end.row; row++) for (let column = start.column; column <= end.column; column++) visit(this.sheet.getCell(row, column));
		}
	}
	private async loadRelationships(owner: string): Promise<Relationship[]> {
		const path = relationshipPath(owner);
		if (!this.context.hasPart(path)) return [];
		const root = await this.context.readXml(path);
		if (root.name !== 'Relationships') throw new XlsxError('Invalid feature relationships.');
		return children(root, 'Relationship').map(node => ({ id: node.attributes.Id, type: node.attributes.Type, external: node.attributes.TargetMode === 'External', target: node.attributes.Target }));
	}
	private relation(node: XmlNode, kind: string): Relationship {
		const result = this.relationships.find(entry => entry.id === relationshipId(node) && entry.type.endsWith('/' + kind));
		if (!result) throw new XlsxError(`Missing ${kind} relationship.`);
		return result;
	}
	private target(relation: Relationship, owner = this.owner): string {
		if (relation.external) throw new XlsxError('External worksheet feature parts are unsupported.');
		return this.context.resolveTarget(owner, relation.target);
	}
	private readValidations(document: XmlNode): void {
		for (const node of child(document, 'dataValidations')?.children ?? []) {
			if (node.name !== 'dataValidation') continue;
			const validation = validationModel(node, !!this.book.properties.date1904);
			this.eachCell(node.attributes.sqref, cell => { cell.dataValidation = structuredClone(validation); });
		}
	}
	private readHyperlinks(document: XmlNode): void {
		for (const node of child(document, 'hyperlinks')?.children ?? []) {
			const a = node.attributes;
			const hyperlink = a.location !== undefined ? '#' + a.location : this.relation(node, 'hyperlink').target;
			this.eachCell(a.ref, cell => { cell.value = { text: a.display ?? cell.text, hyperlink, ...(a.tooltip === undefined ? {} : { tooltip: a.tooltip }) }; });
		}
	}
	private async readNotes(): Promise<void> {
		for (const relation of this.relationships.filter(value => value.type.endsWith('/comments'))) {
			const root = await this.context.readXml(this.target(relation));
			for (const comment of child(root, 'commentList')?.children ?? []) {
				const text = child(comment, 'text');
				if (!text) continue;
				const runs = children(text, 'r').map(run => ({ text: decodeExcelText(child(run, 't')?.text ?? ''), ...(child(run, 'rPr') ? { font: parseFont(child(run, 'rPr')!) } : {}) }));
				const note: string | CellNote = runs.length ? { texts: runs } : stringText(text);
				this.eachCell(comment.attributes.ref, cell => { cell.note = note; });
			}
		}
		for (const relation of this.relationships.filter(value => value.type.endsWith('/vmlDrawing'))) await this.readNoteLayout(await this.context.readXml(this.target(relation)));
	}
	private readNoteLayout(root: XmlNode): void {
		for (const shape of children(root, 'shape')) {
			const data = child(shape, 'ClientData');
			if (data?.attributes.ObjectType !== 'Note') continue;
			const row = Number(child(data, 'Row')?.text) + 1, column = Number(child(data, 'Column')?.text) + 1;
			const cell = this.sheet.rows.get(row)?.cells.get(column);
			if (!cell || cell.note === undefined) continue;
			const note: CellNote = typeof cell.note === 'string' ? { texts: [{ text: cell.note }] } : cell.note;
			applyNoteLayout(note, shape, data);
			cell.note = note;
		}
	}
	private tableColumn(node: XmlNode): TableColumn {
		const result: TableColumn = { name: node.attributes.name };
		for (const key of ['totalsRowLabel', 'totalsRowFunction'] as const) if (node.attributes[key] !== undefined) Object.assign(result, { [key]: node.attributes[key] });
		const formula = child(node, 'totalsRowFormula');
		if (formula) result.totalsRowFormula = formula.text;
		const style = node.attributes.dataDxfId ?? node.attributes.dxfId;
		if (style !== undefined) result.style = structuredClone(this.context.differentialStyles[Number(style)] ?? {});
		return result;
	}
	private async readTable(node: XmlNode): Promise<void> {
		const root = await this.context.readXml(this.target(this.relation(node, 'table')));
		const { start, end } = this.range(root.attributes.ref), headerRow = root.attributes.headerRowCount !== '0', totalsRow = Number(root.attributes.totalsRowCount ?? 0) > 0;
		const columns = (child(root, 'tableColumns')?.children ?? []).map(value => this.tableColumn(value));
		if (!columns.length || columns.length !== end.column - start.column + 1) throw new XlsxError('Invalid table column range.');
		readTableFilters(root, columns);
		const rows: TableModel['rows'] = [];
		for (let row = start.row + Number(headerRow); row <= end.row - Number(totalsRow); row++) rows.push(columns.map((_, index) => this.sheet.getCell(row, start.column + index).value));
		const model: TableModel = { name: root.attributes.name, displayName: root.attributes.displayName, ref: root.attributes.ref.split(':')[0], headerRow, totalsRow, columns, rows };
		model.style = tableStyle(root);
		if (this.sheet.tables.has(model.name)) throw new XlsxError('Duplicate table name.');
		this.sheet.tables.set(model.name, new Table(this.sheet, model, false));
	}
	private async imageId(path: string): Promise<number> {
		let ids = imageIds.get(this.book);
		if (!ids) imageIds.set(this.book, ids = new Map());
		const existing = ids.get(path);
		if (existing !== undefined) return existing;
		const extension = path.split('.').at(-1)?.toLowerCase().replace('jpg', 'jpeg');
		if (extension !== 'png' && extension !== 'jpeg' && extension !== 'gif') throw new XlsxError('Unsupported image format.');
		const id = this.book.addImage({ extension, buffer: await this.context.readBytes(path) });
		ids.set(path, id);
		return id;
	}
	private anchor(node: XmlNode): ImageAnchor {
		const nativeCol = Number(child(node, 'col')?.text), nativeRow = Number(child(node, 'row')?.text);
		const nativeColOff = Number(child(node, 'colOff')?.text ?? 0), nativeRowOff = Number(child(node, 'rowOff')?.text ?? 0);
		if (![nativeCol, nativeRow, nativeColOff, nativeRowOff].every(value => Number.isFinite(value) && value >= 0)) throw new XlsxError('Invalid image anchor.');
		const width = this.sheet.columnDefinitions.get(nativeCol + 1)?.width;
		const height = this.sheet.rows.get(nativeRow + 1)?.height;
		return { col: nativeCol + nativeColOff / (width === undefined ? 640000 : width * 10000), row: nativeRow + nativeRowOff / (height === undefined ? 180000 : height * 10000), nativeCol, nativeRow, nativeColOff, nativeRowOff };
	}
	private async readDrawing(node: XmlNode): Promise<void> {
		const path = this.target(this.relation(node, 'drawing'));
		const root = await this.context.readXml(path), relations = await this.loadRelationships(path);
		for (const anchor of root.children) await this.readDrawingAnchor(anchor, relations, path);
	}
	private async readDrawingAnchor(anchor: XmlNode, relations: Relationship[], path: string): Promise<void> {
		const picture = child(anchor, 'pic'), from = child(anchor, 'from');
		if (!picture || !from) return;
		const fill = child(picture, 'blipFill');
		const embed = Object.entries((fill && child(fill, 'blip'))?.attributes ?? {}).find(([key]) => key.endsWith(':embed'))?.[1];
		const relation = relations.find(value => value.id === embed && value.type.endsWith('/image'));
		if (!relation) throw new XlsxError('Missing drawing image relationship.');
		const range = this.drawingRange(anchor, from);
		readImageLink(picture, relations, range);
		this.sheet.images.push({ imageId: await this.imageId(this.target(relation, path)), range });
	}
	private drawingRange(anchor: XmlNode, from: XmlNode): Exclude<ImageRange, string> {
		const range: Exclude<ImageRange, string> = { tl: this.anchor(from) };
		const to = child(anchor, 'to'), ext = child(anchor, 'ext');
		if (to) range.br = this.anchor(to);
		if (ext) range.ext = { width: Number(ext.attributes.cx) / 9525, height: Number(ext.attributes.cy) / 9525 };
		if (anchor.attributes.editAs !== undefined) range.editAs = anchor.attributes.editAs as typeof range.editAs;
		return range;
	}

	async read(document: XmlNode): Promise<void> {
		this.relationships = await this.loadRelationships(this.owner);
		this.sheet.sheetProtection = readProtection(child(document, 'sheetProtection'));
		this.sheet.conditionalFormattings = readConditionalFormatting(document, this.context.differentialStyles);
		this.readValidations(document);
		this.readHyperlinks(document);
		await this.readNotes();
		for (const table of child(document, 'tableParts')?.children ?? []) await this.readTable(table);
		const picture = child(document, 'picture');
		if (picture) this.sheet.backgroundImageId = await this.imageId(this.target(this.relation(picture, 'image')));
		for (const drawing of children(document, 'drawing')) await this.readDrawing(drawing);
	}
}
export async function readWorksheetFeatures(book: Workbook, sheet: Worksheet, document: XmlNode, owner: string, context: FeatureReadContext): Promise<void> {
	await new FeatureReader(book, sheet, owner, context).read(document);
}

function validationModel(node: XmlNode, date1904: boolean): DataValidation {
 const a = node.attributes, validation = {type:a.type ?? 'any'} as DataValidation;
 for (const key of ['operator','errorStyle','errorTitle','error','promptTitle','prompt'] as const) if (a[key] !== undefined) Object.assign(validation,{[key]:a[key]});
 for (const key of ['allowBlank','showInputMessage','showErrorMessage'] as const) if (a[key] !== undefined) validation[key] = ['1','true'].includes(a[key]);
 const formulas = [child(node,'formula1'),child(node,'formula2')].filter((value): value is XmlNode => value !== undefined);
 if (formulas.length) validation.formulae = formulas.map(value => validationFormula(value.text,validation.type,date1904));
 return validation;
}
function validationFormula(text:string,type:DataValidation['type'],date1904:boolean):string|number|Date {
 if (type === 'list' || type === 'custom' || text.trim() === '' || !Number.isFinite(Number(text))) return text;
 const serial = Number(text);
 if (type !== 'date') return serial;
 const epoch = date1904 ? Date.UTC(1904,0,1) : Date.UTC(1899,11,31);
 const adjusted = !date1904 && serial >= 60 ? serial - 1 : serial;
 const date = new Date(Math.round(epoch + adjusted * 86_400_000));
 if (!Number.isFinite(date.getTime())) throw new XlsxError('Invalid validation date.');
 return date;
}

function applyNoteLayout(note:CellNote,shape:XmlNode,data:XmlNode):void {
 const inset=child(shape,'textbox')?.attributes.inset;
 const mode=Object.entries(shape.attributes).find(([key])=>key.endsWith(':insetmode'))?.[1];
 if (inset || mode) note.margins=noteMargins(inset,mode);
 const locked=child(data,'Locked')?.text, lockText=child(data,'LockText')?.text;
 if (locked !== undefined || lockText !== undefined) note.protection={locked,lockText};
 note.editAs=child(data,'MoveWithCells')?'absolute':child(data,'SizeWithCells')?'oneCells':'twoCells';
}
function noteMargins(inset?:string,mode?:string):NonNullable<CellNote['margins']> {
 const margins:NonNullable<CellNote['margins']>={};
 if(mode) margins.insetmode=mode;
 if(inset) margins.inset=inset.split(',').map(value=>parseFloat(value)/10);
 return margins;
}
function readTableFilters(root:XmlNode,columns:TableColumn[]):void {
 for(const filter of child(root,'autoFilter')?.children??[]) {
  const column=columns[Number(filter.attributes.colId)];
  if(column) column.filterButton=filter.attributes.hiddenButton !== '1' && filter.attributes.showButton !== '0';
 }
}
function tableStyle(root:XmlNode):TableModel['style'] {
 const node=child(root,'tableStyleInfo');
 if(!node)return undefined;
 const style:NonNullable<TableModel['style']>={theme:node.attributes.name??null};
 for(const key of ['showFirstColumn','showLastColumn','showRowStripes','showColumnStripes'] as const) if(node.attributes[key]!==undefined)style[key]=['1','true'].includes(node.attributes[key]);
 return style;
}
function readImageLink(picture:XmlNode,relations:Relationship[],range:Exclude<ImageRange,string>):void {
 const properties=child(picture,'nvPicPr');
 const nonVisual=properties && child(properties,'cNvPr');
 const link=nonVisual && child(nonVisual,'hlinkClick');
 if(!link)return;
 const hyperlink=relations.find(value=>value.id===relationshipId(link)&&value.type.endsWith('/hyperlink'));
 if(hyperlink)range.hyperlinks={hyperlink:hyperlink.target,...(link.attributes.tooltip===undefined?{}:{tooltip:link.attributes.tooltip})};
}
