import { validateSheetId, validateSheetState } from './workbook-state.js';
import { defaultTheme, validateTheme } from './theme.js';
import { StyleTable, fontContent, colorXml } from './styles.js';
import { sharedFormula } from './formula.js';
import { writeWorksheetFeatures } from './features.js';
import { writeZip } from './zip.js';
import { checkpoint } from './async.js';
import { templateArchive } from './template.js';
import {
	Workbook,
	Worksheet,
	Cell,
	XlsxError,
	cellAddress,
	type Style, type CellValue
} from './model.js';
import {
	attributes,
	declaration,
	excelText,
	relationshipNamespace,
	spreadsheetNamespace,
	xml
} from './xml.js';

function numeric(value: number): string {
	if (!Number.isFinite(value))
		throw new XlsxError('Cell numbers must be finite.');
	return String(value);
}
function dateSerial(date: Date, date1904 = false): number {
	if (date1904) return (date.getTime() - Date.UTC(1904, 0, 1)) / 86_400_000;
	const value = (date.getTime() - Date.UTC(1899, 11, 31)) / 86_400_000;
	return value >= 60 ? value + 1 : value;
}

class StringTable {
	readonly values: string[] = [];
	private indices = new Map<string, number>();
	id(value: string): number {
		let index = this.indices.get(value);
		if (index === undefined) {
			index = this.values.length;
			this.values.push(value);
			this.indices.set(value, index);
		}
		return index;
	}
	toXml() {
		return `${declaration}<sst xmlns="${spreadsheetNamespace}" uniqueCount="${this.values.length}">${this.values.map((value) => `<si><t xml:space="preserve">${excelText(value)}</t></si>`).join('')}</sst>`;
	}
}

function formulaCache(result: { formula: string; result?: string | number | boolean | { error: string } }['result']): { type?: string; content: string } {
	if (result === undefined) return { content: '' };
	if (typeof result === 'number') return { content: `<v>${numeric(result)}</v>` };
	if (typeof result === 'boolean') return { type: 'b', content: `<v>${Number(result)}</v>` };
	if (typeof result === 'string') return { type: 'str', content: `<v>${excelText(result)}</v>` };
	return { type: 'e', content: `<v>${xml(result.error)}</v>` };
}

function resolvedValue(cell: Cell): CellValue {
	let value = cell.master ? null : cell.value;
	if (value && typeof value === 'object' && 'sharedFormula' in value) {
		const master = cell.row.sheet.getCell(value.sharedFormula);
		if (!master.value || typeof master.value !== 'object' || !('formula' in master.value)) throw new XlsxError('Missing shared formula master.');
		value = { formula: sharedFormula(master.value.formula, {row:master.row.number,column:master.column})({row:cell.row.number,column:cell.column}), result:value.result };
	}
	return value;
}
function cellXml(cell: Cell, styles: StyleTable, strings: StringTable, date1904: boolean): string {
	const value = resolvedValue(cell);
	const style = cell.resolvedStyle;
	let id = styles.id(
		value instanceof Date && !style.numFmt
			? { ...style, numFmt: 'mm-dd-yy' }
			: style
	);
	if (value === null && cell.note !== undefined && !id) id = styles.id({alignment:{}});
	const attrs = ` r="${xml(cell.address)}"${id ? ` s="${id}"` : ''}`;
	if (value === null) return `<c${attrs}/>`;
	if (typeof value === 'string')
		return `<c${attrs} t="s"><v>${strings.id(value)}</v></c>`;
	if (value instanceof Date)
		return `<c${attrs}><v>${numeric(dateSerial(value,date1904))}</v></c>`;
	if (typeof value === 'number')
		return `<c${attrs}><v>${numeric(value)}</v></c>`;
	if (typeof value === 'boolean')
		return `<c${attrs} t="b"><v>${Number(value)}</v></c>`;
	return objectCellXml(value,attrs,strings);
}

function objectCellXml(value: Exclude<CellValue,string|number|boolean|Date|null>, attrs: string, strings: StringTable): string {
	if ('sharedFormula' in value) throw new XlsxError('Unresolved shared formula.');
	if ('richText' in value) return `<c${attrs} t="inlineStr"><is>${value.richText.map(run => `<r>${run.font ? `<rPr>${fontContent(run.font).replace(/<name /g,'<rFont ')}</rPr>` : ''}<t xml:space="preserve">${excelText(run.text)}</t></r>`).join('')}</is></c>`;
	if ('hyperlink' in value) return `<c${attrs} t="s"><v>${strings.id(value.text)}</v></c>`;
	if ('error' in value)
		return `<c${attrs} t="e"><v>${xml(value.error)}</v></c>`;
	const cached = formulaCache(value.result);
	return `<c${attrs}${attributes({ t: cached.type })}><f${attributes({t:value.shareType === 'array' ? 'array' : undefined,ref:value.shareType === 'array' ? value.ref : undefined})}>${xml(value.formula)}</f>${cached.content}</c>`;
}

function worksheetXml(
	sheet: Worksheet,
	styles: StyleTable,
	strings: StringTable,
	date1904: boolean,
	features: ReturnType<typeof writeWorksheetFeatures>['fragments']
): string {
	const setup = sheet.pageSetup;
	const rows = [...sheet.rows.values()].sort((a, b) => a.number - b.number);
	const columns = [...sheet.columnDefinitions.values()].sort(
		(a, b) => a.number - b.number
	);
	const data = rows
		.map((row) => {
			const styleId = styles.id(row.style);
			return `<row${attributes({ r: row.number, ht: row.height, customHeight: row.height !== undefined ? true : undefined, s: styleId || undefined, customFormat: styleId ? true : undefined, hidden:row.hidden || undefined, outlineLevel:row.outlineLevel || undefined, collapsed:row.collapsed || undefined })}>${[
				...row.cells.values()
			]
				.sort((a, b) => a.column - b.column)
				.map((cell) => cellXml(cell, styles, strings,date1904))
				.join('')}</row>`;
		})
		.join('');
	const columnXml = columns
		.map((column) => {
			const styleId = styles.id(column.style);
			return `<col${attributes({ min: column.number, max: column.number, width: column.width, customWidth: column.width !== undefined ? true : undefined, style: styleId || undefined, hidden:column.hidden || undefined, outlineLevel:column.outlineLevel || undefined, collapsed:column.collapsed || undefined })}/>`;
		})
		.join('');
	const views = sheet.views?.map(viewXml).join('');
	const address = (position: string | { row: number; column: number }) =>
		typeof position === 'string'
			? position
			: cellAddress(position.row, position.column);
	const properties = sheet.properties;
	const extensions = properties.dyDescent === undefined ? '' : ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac"';
	const sheetPr = `<sheetPr>${properties.tabColor ? colorXml('tabColor',properties.tabColor) : ''}${properties.outlineProperties ? `<outlinePr${attributes(properties.outlineProperties)}/>` : ''}${setup.fitToPage ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>`;
	const printKeys = ['horizontalCentered','verticalCentered','showGridLines','showRowColHeaders'] as const;
	const printOptions = Object.fromEntries(printKeys.map(key=>[key === 'showGridLines' ? 'gridLines' : key === 'showRowColHeaders' ? 'headings' : key,setup[key]]));
	const { margins, printArea, printTitlesRow, printTitlesColumn, fitToPage, ...page } = setup;
	for (const key of printKeys) delete page[key];
	const breaks = (tag:string,values: Worksheet['rowBreaks']) => values.length ? `<${tag} count="${values.length}" manualBreakCount="${values.length}">${values.map(entry=>`<brk${attributes({max:tag === 'rowBreaks' ? 16383 : 1048575,man:true,...entry})}/>`).join('')}</${tag}>` : '';
	return `${declaration}<worksheet xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}"${extensions}>${sheetPr}<dimension ref="A1:${cellAddress(Math.max(sheet.rowCount,1),Math.max(sheet.columnCount,1))}"/>${views ? `<sheetViews>${views}</sheetViews>` : ''}<sheetFormatPr${attributes({defaultRowHeight:properties.defaultRowHeight ?? 15,defaultColWidth:properties.defaultColWidth,outlineLevelRow:properties.outlineLevelRow,outlineLevelCol:properties.outlineLevelCol,'x14ac:dyDescent':properties.dyDescent})}/>${columnXml ? `<cols>${columnXml}</cols>` : ''}<sheetData>${data}</sheetData>${features.sheetProtection}${sheet.autoFilter ? `<autoFilter ref="${xml(address(sheet.autoFilter.from)+':'+address(sheet.autoFilter.to))}"/>` : ''}${sheet.merges.length ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map(range=>`<mergeCell ref="${xml(range)}"/>`).join('')}</mergeCells>` : ''}${features.conditionalFormatting}${features.dataValidations}${features.hyperlinks}${Object.values(printOptions).some(value=>value!==undefined) ? `<printOptions${attributes(printOptions)}/>` : ''}<pageMargins${attributes(margins ?? {left:0.7,right:0.7,top:0.75,bottom:0.75,header:0.3,footer:0.3})}/><pageSetup${attributes(page)}/>${Object.keys(sheet.headerFooter).length ? headerFooterXml(sheet.headerFooter) : ''}${breaks('rowBreaks',sheet.rowBreaks)}${breaks('colBreaks',sheet.colBreaks)}${features.drawing}${features.legacyDrawing}${features.picture}${features.tableParts}${features.extLst}</worksheet>`;
}

function headerFooterXml(value: Worksheet['headerFooter']): string {
	const { differentFirst, differentOddEven, alignWithMargins, scaleWithDoc, ...content } = value;
	return `<headerFooter${attributes({differentFirst,differentOddEven,alignWithMargins,scaleWithDoc})}>${Object.entries(content).map(([tag,text])=>`<${tag}>${xml(text)}</${tag}>`).join('')}</headerFooter>`;
}
function paneName(view: NonNullable<Worksheet['views']>[number]): string {
	if (view.activePane) return view.activePane;
	if (!view.xSplit) return 'bottomLeft';
	return view.ySplit ? 'bottomRight' : 'topRight';
}
function paneXml(view: NonNullable<Worksheet['views']>[number], topLeft: string, active: string): string {
	if (view.state !== 'frozen' && view.state !== 'split') return '';
	return `<pane${attributes({state:view.state,xSplit:view.xSplit,ySplit:view.ySplit,topLeftCell:view.state === 'frozen' ? topLeft : view.topLeftCell,activePane:active})}/>`;
}
function viewXml(view: NonNullable<Worksheet['views']>[number]): string {
	const { state, xSplit, ySplit, topLeftCell, activeCell, activePane, style, ...options } = view;
	const pane = state === 'frozen' || state === 'split';
	const frozenOrigin = state === 'frozen' ? cellAddress((ySplit ?? 0)+1,(xSplit ?? 0)+1) : 'A1';
	const topLeft = topLeftCell ?? frozenOrigin, active = paneName(view);
	const selection = activeCell || pane ? `<selection${attributes({pane:pane ? active : undefined,activeCell:activeCell ?? topLeft,sqref:activeCell ?? topLeft})}/>` : '';
	return `<sheetView${attributes({workbookViewId:0,...options,view:style})}>${paneXml(view,topLeft,active)}${selection}</sheetView>`;
}

function relationships(
	entries: Array<{ Id: string; Type: string; Target: string }>
): string {
	return `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map((entry) => `<Relationship${attributes(entry)}/>`).join('')}</Relationships>`;
}

function definedNames(book: Workbook): string {
	const names: string[] = [];
	for (const [index, sheet] of book.worksheets.entries()) {
		const prefix = `'${sheet.name.replace(/'/g, "''")}'!`;
		if (sheet.pageSetup.printArea) {
			const areas = sheet.pageSetup.printArea.split('&&').map(area=>prefix+area.replace(/([A-Z]+)(\d+)/g,'$$$1$$$2'));
			for (const area of areas) names.push(`<definedName name="_xlnm.Print_Area" localSheetId="${index}">${xml(area)}</definedName>`);
		}
		const titles: string[] = [];
		if (sheet.pageSetup.printTitlesRow) titles.push(prefix+sheet.pageSetup.printTitlesRow.split(':').map(row=>'$'+row).join(':'));
		if (sheet.pageSetup.printTitlesColumn) titles.push(prefix+sheet.pageSetup.printTitlesColumn.split(':').map(col=>'$'+col).join(':'));
		if (titles.length) names.push(`<definedName name="_xlnm.Print_Titles" localSheetId="${index}">${xml(titles.join(','))}</definedName>`);
	}
	for (const entry of book.definedNames.model) names.push(`<definedName${attributes({name:entry.name,localSheetId:entry.localSheetId})}>${xml(entry.ranges.join(','))}</definedName>`);
	return names.length ? `<definedNames>${names.join('')}</definedNames>` : '';
}
function workbookDocument(book: Workbook): string {
	const sheets = book.worksheets.map((sheet, index) =>
		`<sheet name="${xml(sheet.name)}" sheetId="${sheet.id}"${attributes({state:sheet.state === 'visible' ? undefined : sheet.state})} r:id="rId${index + 1}"/>`).join('');
	return `${declaration}<workbook xmlns="${spreadsheetNamespace}" xmlns:r="${relationshipNamespace}">${book.properties.date1904 ? '<workbookPr date1904="1"/>' : ''}<bookViews>${book.views.length ? book.views.map(({x,y,width,height,...view})=>`<workbookView${attributes({xWindow:x,yWindow:y,windowWidth:width,windowHeight:height,...view})}/>`).join('') : '<workbookView/>'}</bookViews><sheets>${sheets}</sheets>${definedNames(book)}<calcPr calcId="171027" fullCalcOnLoad="${Number(book.calcProperties.fullCalcOnLoad)}"/></workbook>`;
}
function workbookRelationships(book: Workbook): string {
	return relationships([
		...book.worksheets.map((_, index) => ({
			Id: `rId${index + 1}`, Type: `${relationshipNamespace}/worksheet`, Target: `worksheets/sheet${index + 1}.xml`
		})),
		{ Id: 'styles', Type: `${relationshipNamespace}/styles`, Target: 'styles.xml' },
		{ Id: 'strings', Type: `${relationshipNamespace}/sharedStrings`, Target: 'sharedStrings.xml' },
			{ Id: 'theme', Type: `${relationshipNamespace}/theme`, Target:'theme/theme1.xml' }
	]);
}
function rootRelationships(): string {
	return relationships([
		{ Id: 'workbook', Type: `${relationshipNamespace}/officeDocument`, Target: 'xl/workbook.xml' },
		{
			Id: 'core', Type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
			Target: 'docProps/core.xml'
		},
		{ Id: 'app', Type: `${relationshipNamespace}/extended-properties`, Target: 'docProps/app.xml' }
	]);
}
function coreProperties(book: Workbook): string {
	return `${declaration}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>${xml(book.creator)}</dc:creator><cp:lastModifiedBy>${xml(book.lastModifiedBy ?? book.creator)}</cp:lastModifiedBy>${book.lastPrinted ? `<cp:lastPrinted>${book.lastPrinted.toISOString()}</cp:lastPrinted>` : ''}${(['title','subject','description','keywords','category'] as const).filter(key=>book[key] !== undefined).map(key=>`<${['title','subject','description'].includes(key) ? 'dc' : 'cp'}:${key}>${xml(book[key]!)}</${['title','subject','description'].includes(key) ? 'dc' : 'cp'}:${key}>`).join('')}<dcterms:created xsi:type="dcterms:W3CDTF">${book.created.toISOString()}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${book.modified.toISOString()}</dcterms:modified></cp:coreProperties>`;
}
function contentTypes(book: Workbook, extra: Array<{PartName:string;ContentType:string}>): string {
	const overrides = [...extra,
		{ PartName: '/xl/workbook.xml', ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml' },
		{ PartName: '/xl/sharedStrings.xml', ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml' },
		{ PartName: '/xl/styles.xml', ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml' },
		{ PartName: '/docProps/core.xml', ContentType: 'application/vnd.openxmlformats-package.core-properties+xml' },
		{ PartName: '/docProps/app.xml', ContentType: 'application/vnd.openxmlformats-officedocument.extended-properties+xml' },
		...book.worksheets.map((_, index) => ({
			PartName: `/xl/worksheets/sheet${index + 1}.xml`,
			ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
		}))
	];
	return `${declaration}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...new Map(overrides.map(entry=>[entry.PartName,entry])).values()].map((entry) => `<Override${attributes(entry)}/>`).join('')}</Types>`;
}
function workbookArchive(book: Workbook): Map<string, string | Uint8Array> {
	if (!book.worksheets.length) throw new XlsxError('A workbook needs at least one worksheet.');
	const ids = new Set<number>();
	for (const sheet of book.worksheets) { const id = validateSheetId(sheet.id); if (ids.has(id)) throw new XlsxError('Duplicate worksheet id.'); ids.add(id); validateSheetState(sheet.state); }
	const zip = new Map<string, string | Uint8Array>();
	const content: Array<{PartName:string;ContentType:string}> = [{PartName:'/xl/theme/theme1.xml',ContentType:'application/vnd.openxmlformats-officedocument.theme+xml'}];
	zip.set('xl/theme/theme1.xml',book.theme === undefined ? defaultTheme : validateTheme(book.theme));
	const styles = new StyleTable();
	const strings = new StringTable();
	for (const [index, sheet] of book.worksheets.entries()) {
		const features = writeWorksheetFeatures(book,sheet,index,{dxf:(style)=>styles.dxf(style)});
		for (const [path,part] of features.parts) zip.set(path,part);
		content.push(...features.contentTypes);
		zip.set(`xl/worksheets/sheet${index+1}.xml`,worksheetXml(sheet,styles,strings,!!book.properties.date1904,features.fragments));
	}
	zip.set('xl/styles.xml', styles.toXml());
	zip.set('xl/sharedStrings.xml', strings.toXml());
	zip.set('xl/workbook.xml', workbookDocument(book));
	zip.set('xl/_rels/workbook.xml.rels', workbookRelationships(book));
	zip.set('_rels/.rels', rootRelationships());
	zip.set('docProps/core.xml', coreProperties(book));
	zip.set('docProps/app.xml', `${declaration}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>MinkExcel</Application>${book.company !== undefined ? `<Company>${xml(book.company)}</Company>` : ''}${book.manager !== undefined ? `<Manager>${xml(book.manager)}</Manager>` : ''}</Properties>`);
	zip.set('[Content_Types].xml', contentTypes(book,content));
	return zip;
}

export async function writeWorkbook(
	book: Workbook,
	signal?: AbortSignal
): Promise<Uint8Array> {
	await checkpoint(signal);
	try {
		return await writeZip(templateArchive(book) ?? workbookArchive(book), signal);
	} catch (cause) {
		if (signal?.aborted) throw signal.reason;
		throw cause instanceof XlsxError
			? cause
			: new XlsxError('Cannot write workbook.', { cause });
	}
}
