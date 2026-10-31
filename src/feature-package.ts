import { cellAddress, parseAddress, XlsxError, type Workbook, type Worksheet, type TableModel, type Image, type ImageAnchor, type ImageRange, type Cell, type CellNote } from './model.js';
import { attributes, declaration, excelText, relationshipNamespace, spreadsheetNamespace, xml } from './xml.js';
import { fontContent } from './styles.js';
import { relationshipsXml, type FeaturePackage, type FeatureRelationship, type FeatureStyles } from './feature-common.js';

function addPart(result: FeaturePackage, path: string, content: string | Uint8Array, contentType: string): void {
	result.parts.set(path, content);
	if (!result.contentTypes.some(entry => entry.PartName === '/' + path)) result.contentTypes.push({ PartName: '/' + path, ContentType: contentType });
}
function sheetRelationship(relationships: FeatureRelationship[], kind: string, target: string): string {
	const id = `${kind}${relationships.length + 1}`;
	relationships.push({ Id: id, Type: `${relationshipNamespace}/${kind}`, Target: target });
	return id;
}
function tableXml(model: TableModel, id: number, styles: FeatureStyles): string {
	const start = parseAddress(model.ref), hasHeader = model.headerRow !== false;
	const endRow = start.row + model.rows.length + Number(hasHeader) + Number(!!model.totalsRow) - 1;
	const end = cellAddress(Math.max(start.row, endRow), start.column + model.columns.length - 1);
	const filterEnd = cellAddress(Math.max(start.row, endRow - Number(!!model.totalsRow)), start.column + model.columns.length - 1);
	const filterColumns = model.columns.map((column, index) => column.filterButton === false ? `<filterColumn colId="${index}" hiddenButton="1"/>` : '').join('');
	const columns = model.columns.map((column, index) => `<tableColumn${attributes({ id: index + 1, name: column.name, totalsRowLabel: column.totalsRowLabel, totalsRowFunction: column.totalsRowFunction, dataDxfId: column.style ? styles.dxf(column.style) : undefined })}>${column.totalsRowFormula === undefined ? '' : `<totalsRowFormula>${xml(column.totalsRowFormula)}</totalsRowFormula>`}</tableColumn>`).join('');
	const style = model.style ?? { theme: 'TableStyleMedium2', showRowStripes: true };
	return `${declaration}<table xmlns="${spreadsheetNamespace}"${attributes({ id, name: model.name, displayName: model.displayName ?? model.name, ref: `${model.ref}:${end}`, headerRowCount: Number(hasHeader), totalsRowCount: Number(!!model.totalsRow), totalsRowShown: !!model.totalsRow })}>${hasHeader ? `<autoFilter ref="${model.ref}:${filterEnd}">${filterColumns}</autoFilter>` : ''}<tableColumns count="${model.columns.length}">${columns}</tableColumns><tableStyleInfo${attributes({ name: style.theme ?? undefined, showFirstColumn: style.showFirstColumn, showLastColumn: style.showLastColumn, showRowStripes: style.showRowStripes, showColumnStripes: style.showColumnStripes })}/></table>`;
}
function writeTables(book: Workbook, sheet: Worksheet, index: number, styles: FeatureStyles, result: FeaturePackage, relationships: FeatureRelationship[]): void {
	let id = 1 + book.worksheets.slice(0, index).reduce((sum, worksheet) => sum + worksheet.tables.size, 0);
	const references: string[] = [];
	for (const table of sheet.tables.values()) {
		addPart(result, `xl/tables/table${id}.xml`, tableXml(table.model, id, styles), 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml');
		references.push(`<tablePart r:id="${sheetRelationship(relationships, 'table', `../tables/table${id}.xml`)}"/>`);
		id++;
	}
	if (references.length) result.fragments.tableParts = `<tableParts count="${references.length}">${references.join('')}</tableParts>`;
}
function noteModel(cell: Cell): CellNote {
	return typeof cell.note === 'string' ? { texts: [{ text: cell.note }] } : cell.note!;
}
function noteXml(cell: Cell): string {
	const texts = noteModel(cell).texts.map(run => `<r>${run.font ? `<rPr>${fontContent(run.font).replace(/<name /g, '<rFont ')}</rPr>` : ''}<t xml:space="preserve">${excelText(run.text)}</t></r>`).join('');
	return `<comment ref="${cell.address}" authorId="0"><text>${texts}</text></comment>`;
}
function noteVml(cell: Cell, index: number): string {
	const note = noteModel(cell), col = cell.column - 1, row = cell.row.number - 1;
	const inset = note.margins?.inset?.map(value => `${value * 10}mm`).join(',');
	const position = note.editAs ?? 'absolute';
	const move = position === 'absolute' ? '<x:MoveWithCells/>' : '';
	const size = position === 'absolute' || position === 'oneCells' ? '<x:SizeWithCells/>' : '';
	const bool = (value: boolean | string | undefined) => value === false || value === 'False' || value === 'false' ? 'False' : 'True';
	return `<v:shape id="_x0000_s${1025 + index}" type="#_x0000_t202" style="position:absolute;visibility:hidden;width:144pt;height:79pt" fillcolor="#ffffe1" o:insetmode="${xml(note.margins?.insetmode ?? 'auto')}"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox${attributes({ inset })}><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note">${move}${size}<x:Anchor>${col + 1}, 15, ${row}, 2, ${col + 3}, 15, ${row + 4}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column><x:Locked>${bool(note.protection?.locked)}</x:Locked><x:LockText>${bool(note.protection?.lockText)}</x:LockText></x:ClientData></v:shape>`;
}
function writeNotes(notes: Cell[], index: number, result: FeaturePackage, relationships: FeatureRelationship[]): void {
	if (!notes.length) return;
	const id = index + 1;
	addPart(result, `xl/comments${id}.xml`, `${declaration}<comments xmlns="${spreadsheetNamespace}"><authors><author>MinkExcel</author></authors><commentList>${notes.map(noteXml).join('')}</commentList></comments>`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml');
	const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${notes.map(noteVml).join('')}</xml>`;
	addPart(result, `xl/drawings/vmlDrawing${id}.vml`, vml, 'application/vnd.openxmlformats-officedocument.vmlDrawing');
	sheetRelationship(relationships, 'comments', `../comments${id}.xml`);
	result.fragments.legacyDrawing = `<legacyDrawing r:id="${sheetRelationship(relationships, 'vmlDrawing', `../drawings/vmlDrawing${id}.vml`)}"/>`;
}
function imageBytes(image: Image): Uint8Array {
	if (image.buffer) return image.buffer instanceof Uint8Array ? image.buffer : new Uint8Array(image.buffer);
	if (!image.base64) throw new XlsxError('Image needs a buffer or base64 data.');
	const raw = atob(image.base64.replace(/^data:[^,]+,/, ''));
	return Uint8Array.from(raw, value => value.charCodeAt(0));
}
function mediaPart(book: Workbook, id: number, result: FeaturePackage): string {
	const image = book.media[id];
	if (!image || !['png', 'jpeg', 'gif'].includes(image.extension)) throw new XlsxError('Invalid image id or format.');
	const name = `image${id + 1}.${image.extension}`;
	addPart(result, `xl/media/${name}`, imageBytes(image), `image/${image.extension}`);
	return name;
}
function normalizedRange(range: ImageRange): Exclude<ImageRange, string> {
	if (typeof range !== 'string') return range;
	const [start, end] = range.split(':').map(parseAddress);
	if (!end) throw new XlsxError('Image range requires two corners.');
	return { tl: { col: start.column - 1, row: start.row - 1 }, br: { col: end.column, row: end.row }, editAs: 'oneCell' };
}
function anchorXml(name: string, anchor: ImageAnchor, sheet: Worksheet): string {
	const col = anchor.nativeCol ?? Math.floor(anchor.col), row = anchor.nativeRow ?? Math.floor(anchor.row);
	if (![col, row, anchor.col, anchor.row].every(Number.isFinite) || col < 0 || row < 0) throw new XlsxError('Invalid image anchor.');
	const width = sheet.columnDefinitions.get(col + 1)?.width;
	const height = sheet.rows.get(row + 1)?.height;
	const colOff = anchor.nativeColOff ?? Math.floor((anchor.col - col) * (width === undefined ? 640000 : width * 10000));
	const rowOff = anchor.nativeRowOff ?? Math.floor((anchor.row - row) * (height === undefined ? 180000 : height * 10000));
	return `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>${colOff}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${rowOff}</xdr:rowOff></xdr:${name}>`;
}
function pictureXml(id: number, relation: string, linkId?: string, tooltip?: string): string {
	const link = linkId ? `<a:hlinkClick${attributes({ 'r:id': linkId, tooltip })}/>` : '';
	return `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id}">${link}</xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relation}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
}
function drawingAnchor(book: Workbook, sheet: Worksheet, image: Worksheet['images'][number], index: number, result: FeaturePackage, relationships: FeatureRelationship[]): string {
	const range = normalizedRange(image.range), id = `image${index + 1}`;
	relationships.push({ Id: id, Type: `${relationshipNamespace}/image`, Target: `../media/${mediaPart(book, image.imageId, result)}` });
	let linkId: string | undefined;
	if (range.hyperlinks) { linkId = `hyperlink${index + 1}`; relationships.push({ Id: linkId, Type: `${relationshipNamespace}/hyperlink`, Target: range.hyperlinks.hyperlink, TargetMode: 'External' }); }
	const from = anchorXml('from', range.tl, sheet), picture = pictureXml(index + 1, id, linkId, range.hyperlinks?.tooltip);
	if (range.br) return `<xdr:twoCellAnchor${attributes({ editAs: range.editAs ?? 'oneCell' })}>${from}${anchorXml('to', range.br, sheet)}${picture}<xdr:clientData/></xdr:twoCellAnchor>`;
	if (!range.ext || ![range.ext.width, range.ext.height].every(value => Number.isFinite(value) && value > 0)) throw new XlsxError('Image needs a bottom-right anchor or positive pixel dimensions.');
	return `<xdr:oneCellAnchor>${from}<xdr:ext cx="${Math.round(range.ext.width * 9525)}" cy="${Math.round(range.ext.height * 9525)}"/>${picture}<xdr:clientData/></xdr:oneCellAnchor>`;
}
function writeImages(book: Workbook, sheet: Worksheet, index: number, result: FeaturePackage, relationships: FeatureRelationship[]): void {
	const id = index + 1;
	if (sheet.backgroundImageId !== undefined) result.fragments.picture = `<picture r:id="${sheetRelationship(relationships, 'image', `../media/${mediaPart(book, sheet.backgroundImageId, result)}`)}"/>`;
	if (!sheet.images.length) return;
	const imageRelationships: FeatureRelationship[] = [];
	const content = sheet.images.map((image, position) => drawingAnchor(book, sheet, image, position, result, imageRelationships)).join('');
	const drawing = `${declaration}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${relationshipNamespace}">${content}</xdr:wsDr>`;
	addPart(result, `xl/drawings/drawing${id}.xml`, drawing, 'application/vnd.openxmlformats-officedocument.drawing+xml');
	result.parts.set(`xl/drawings/_rels/drawing${id}.xml.rels`, relationshipsXml(imageRelationships));
	result.fragments.drawing = `<drawing r:id="${sheetRelationship(relationships, 'drawing', `../drawings/drawing${id}.xml`)}"/>`;
}
export function writeFeatureParts(book: Workbook, sheet: Worksheet, index: number, styles: FeatureStyles, result: FeaturePackage, relationships: FeatureRelationship[], notes: Cell[]): void {
	writeTables(book, sheet, index, styles, result, relationships);
	writeNotes(notes, index, result, relationships);
	writeImages(book, sheet, index, result, relationships);
}
