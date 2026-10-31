import { XlsxError } from './model-address.js';
import type { Style, Font, Color, Fill, Borders, Alignment } from './model.js';
import { attributes, child, children, declaration, spreadsheetNamespace, xml, type XmlNode } from './xml.js';

export function colorXml(tag: string, color?: Color): string {
	if (!color) return '';
	for (const key of ['theme','indexed','tint'] as const) finite(color[key], 'color ' + key);
	const { argb, ...rest } = color;
	return `<${tag}${attributes({ rgb: argb, ...rest })}/>`;
}
export function parseColor(node?: XmlNode): Color | undefined {
	if (!node) return undefined;
	const a = node.attributes, result: Color = {};
	if (a.rgb !== undefined) result.argb = a.rgb;
	for (const key of ['theme', 'indexed', 'tint'] as const) if (a[key] !== undefined) result[key] = Number(a[key]);
	if (a.auto !== undefined) result.auto = a.auto === '1' || a.auto === 'true';
	return result;
}
export function fontContent(font: Partial<Font>): string {
	for (const key of ['size','family','charset'] as const) finite(font[key], 'font ' + key);
	const flags = (['bold', 'italic', 'strike', 'outline', 'shadow','condense','extend'] as const)
		.map((key, index) => font[key] === undefined ? '' : `<${['b','i','strike','outline','shadow','condense','extend'][index]}${font[key] ? '' : ' val="0"'}/>`).join('');
	const values = (['name', 'size', 'family', 'charset', 'scheme', 'vertAlign'] as const)
		.map(key => font[key] === undefined ? '' : `<${key === 'size' ? 'sz' : key} val="${xml(font[key])}"/>`).join('');
	const underline = font.underline === undefined ? '' : `<u val="${font.underline === true ? 'single' : font.underline === false ? 'none' : xml(font.underline)}"/>`;
	return flags + values + underline + colorXml('color', font.color);
}
function fontXml(font: Partial<Font>): string { return `<font>${fontContent(font)}</font>`; }
export function parseFont(node: XmlNode): Font {
	const font: Font = {};
	for (const [tag, key] of [['b','bold'],['i','italic'],['strike','strike'],['outline','outline'],['shadow','shadow'],['condense','condense'],['extend','extend']] as const) {
		const value = child(node, tag);
		if (value) font[key] = value.attributes.val !== '0' && value.attributes.val !== 'false';
	}
	for (const [tag, key] of [['name','name'],['rFont','name'],['scheme','scheme'],['vertAlign','vertAlign']] as const) {
		const value = child(node, tag)?.attributes.val;
		if (value !== undefined) Object.assign(font, { [key]: value });
	}
	for (const [tag, key] of [['sz','size'],['family','family'],['charset','charset']] as const) {
		const value = child(node, tag)?.attributes.val;
		if (value !== undefined) font[key] = Number(value);
	}
	const underline = child(node, 'u');
	if (underline) font.underline = underline.attributes.val === 'none' ? false : (underline.attributes.val ?? 'single') as Font['underline'];
	const color = parseColor(child(node, 'color'));
	if (color) font.color = color;
	return font;
}
function finite(value: number | undefined, label: string): void {
	if (value !== undefined && !Number.isFinite(value)) throw new XlsxError('Invalid ' + label + '.');
}
function unitInterval(value: number | undefined, label: string): void {
	finite(value, label);
	if (value !== undefined && (value < 0 || value > 1)) throw new XlsxError('Invalid ' + label + '.');
}
function gradientAttributes(fill: Extract<Fill, { type: 'gradient' }>) {
	finite(fill.degree, 'gradient angle');
	if (fill.gradient !== 'path') return { degree: fill.degree ?? 0 };
	for (const key of ['left','right','top','bottom'] as const) unitInterval(fill.center?.[key], 'gradient bound');
	return { type: 'path', left: fill.center?.left, right: fill.center?.right ?? fill.center?.left, top: fill.center?.top, bottom: fill.center?.bottom ?? fill.center?.top };
}
function gradientStop(stop: { position: number; color: Color }): string {
	unitInterval(stop.position, 'gradient stop');
	return `<stop position="${xml(stop.position)}">${colorXml('color',stop.color)}</stop>`;
}
function gradientCenter(node: XmlNode) {
	const result = { left: Number(node.attributes.left ?? 0), top: Number(node.attributes.top ?? 0) } as { left: number; top: number; right?: number; bottom?: number };
	if (node.attributes.right !== undefined) result.right = Number(node.attributes.right);
	if (node.attributes.bottom !== undefined) result.bottom = Number(node.attributes.bottom);
	return result;
}

function fillXml(fill: Fill): string {
	if (fill.type === 'pattern') return `<fill><patternFill${attributes({patternType:fill.pattern})}>${colorXml('fgColor',fill.fgColor)}${colorXml('bgColor',fill.bgColor)}</patternFill></fill>`;
	const gradient = gradientAttributes(fill);
	return `<fill><gradientFill${attributes(gradient)}>${fill.stops.map(stop => gradientStop(stop)).join('')}</gradientFill></fill>`;
}
function parseFill(node: XmlNode): Fill | undefined {
	const pattern = child(node,'patternFill');
	if (pattern) return {type:'pattern',pattern:pattern.attributes.patternType ?? 'none',...optionalColor('fgColor',pattern),...optionalColor('bgColor',pattern)} as Fill;
	const gradient = child(node,'gradientFill');
	if (!gradient) return undefined;
	const base = gradient.attributes.type === 'path' ? {gradient:'path' as const,center:gradientCenter(gradient)} : {gradient:'angle' as const,degree:Number(gradient.attributes.degree ?? 0)};
	return {type:'gradient',...base,stops:children(gradient,'stop').map(stop=>({position:Number(stop.attributes.position),color:parseColor(child(stop,'color')) ?? {}}))};
}
function optionalColor(key: string, node: XmlNode): Record<string,Color> {
	const value = parseColor(child(node,key));
	return value ? {[key]:value} : {};
}
function borderXml(border: Borders): string {
	const diagonal = border.diagonal;
	const content = (['left','right','top','bottom','diagonal'] as const).map(side => {
		const edge = border[side];
		return `<${side}${attributes({style:edge?.style})}>${colorXml('color',edge?.color)}</${side}>`;
	}).join('');
	return `<border${attributes({diagonalUp:diagonal?.up,diagonalDown:diagonal?.down})}>${content}</border>`;
}
function parseEdge(node?: XmlNode): NonNullable<Borders['top']> | undefined {
	if (!node) return undefined;
	const color = parseColor(child(node,'color'));
	const style = node.attributes.style as NonNullable<Borders['top']>['style'];
	if (!style && !color) return undefined;
	return { ...(style ? {style} : {}), ...(color ? {color} : {}) };
}
function parseBorder(node: XmlNode): Borders {
	const result: Borders = {};
	for (const side of ['left','right','top','bottom','diagonal'] as const) {
		const edge = parseEdge(child(node,side));
		if (edge) result[side] = edge;
	}
	if (node.attributes.diagonalUp !== undefined || node.attributes.diagonalDown !== undefined) {
		const diagonal = (result.diagonal ??= {});
		if (node.attributes.diagonalUp !== undefined) diagonal.up = bool(node.attributes.diagonalUp);
		if (node.attributes.diagonalDown !== undefined) diagonal.down = bool(node.attributes.diagonalDown);
	}
	return result;
}
function bool(value: string): boolean { return value === '1' || value === 'true'; }
function validateAlignment(alignment: Alignment): void {
	for (const key of ['indent','relativeIndent'] as const) finite(alignment[key], 'alignment ' + key);
	if (typeof alignment.textRotation === 'number') {
		finite(alignment.textRotation, 'text rotation');
		if (alignment.textRotation < -90 || alignment.textRotation > 90) throw new XlsxError('Invalid text rotation.');
	}
	if (typeof alignment.readingOrder === 'number' && ![0,1,2].includes(alignment.readingOrder)) throw new XlsxError('Invalid reading order.');
}

function alignmentXml(alignment?: Alignment): string {
	if (!alignment) return '';
	validateAlignment(alignment);
	const textRotation = alignment.textRotation === 'vertical' ? 255 : typeof alignment.textRotation === 'number' && alignment.textRotation < 0 ? 90-alignment.textRotation : alignment.textRotation;
	const readingOrder = alignment.readingOrder === 'rtl' ? 2 : alignment.readingOrder === 'ltr' ? 1 : alignment.readingOrder;
	return `<alignment${attributes({...alignment,vertical:alignment.vertical === 'middle' ? 'center' : alignment.vertical,textRotation,readingOrder})}/>`;
}
function parseRotation(value: number): NonNullable<Alignment['textRotation']> {
	if (value === 255) return 'vertical';
	return value > 90 ? 90 - value : value;
}
function parseReadingOrder(value: number): NonNullable<Alignment['readingOrder']> {
	if (value === 2) return 'rtl';
	if (value === 1) return 'ltr';
	return value;
}

function parseAlignment(node: XmlNode): Alignment {
	const result: Record<string,string|number|boolean> = {...node.attributes};
	for (const key of ['wrapText','shrinkToFit','justifyLastLine']) if (node.attributes[key] !== undefined) result[key] = bool(node.attributes[key]);
	for (const key of ['indent','relativeIndent','readingOrder','textRotation']) if (node.attributes[key] !== undefined) result[key] = Number(node.attributes[key]);
	if (result.vertical === 'center') result.vertical = 'middle';
	if (typeof result.textRotation === 'number') result.textRotation = parseRotation(result.textRotation);
	if (typeof result.readingOrder === 'number') result.readingOrder = parseReadingOrder(result.readingOrder);
	return result as Alignment;
}
function protectionXml(protection?: Style['protection']): string { return protection ? `<protection${attributes(protection)}/>` : ''; }
function parseProtection(node: XmlNode): NonNullable<Style['protection']> {
	const result: NonNullable<Style['protection']> = {};
	for (const key of ['locked','hidden'] as const) if (node.attributes[key] !== undefined) result[key] = bool(node.attributes[key]);
	return result;
}

const builtins = new Map<number,string>([[0,'General'],[1,'0'],[2,'0.00'],[3,'#,##0'],[4,'#,##0.00'],[9,'0%'],[10,'0.00%'],[11,'0.00E+00'],[12,'# ?/?'],[13,'# ??/??'],[14,'mm-dd-yy'],[15,'d-mmm-yy'],[16,'d-mmm'],[17,'mmm-yy'],[18,'h:mm AM/PM'],[19,'h:mm:ss AM/PM'],[20,'h:mm'],[21,'h:mm:ss'],[22,'m/d/yy "h:mm"'],[37,'#,##0 ;(#,##0)'],[38,'#,##0 ;[Red](#,##0)'],[39,'#,##0.00;(#,##0.00)'],[40,'#,##0.00;[Red](#,##0.00)'],[45,'mm:ss'],[46,'[h]:mm:ss'],[47,'mmss.0'],[48,'##0.0E+0'],[49,'@']]);
function isDateFormat(format: string): boolean { return /[ymdhs]/i.test(format.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi,'')); }
function differentialXml(style: Style): string {
	return `<dxf>${style.font ? fontXml(style.font) : ''}${style.fill ? fillXml(style.fill) : ''}${style.border ? borderXml(style.border) : ''}${style.numFmt ? `<numFmt numFmtId="164" formatCode="${xml(style.numFmt)}"/>` : ''}${alignmentXml(style.alignment)}${protectionXml(style.protection)}</dxf>`;
}

function hasStyleComponents(style: Style): boolean {
	return !!(style.font || style.fill || style.border || style.alignment || style.protection);
}

export class StyleTable {
	private fonts = [fontXml({name:'Calibri',size:11})];
	private fills = ['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>'];
	private borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
	private formats: string[] = [];
	private records = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
	private differentials: string[] = [];
	private indexes = new Map<string[],Map<string,number>>();
	private numberFormatIds = new Map<string,number>();
	private register(entries: string[], text: string): number {
		let index = this.indexes.get(entries);
		if (!index) { index = new Map(entries.map((entry,i)=>[entry,i])); this.indexes.set(entries,index); }
		const found = index.get(text);
		if (found !== undefined) return found;
		const id = entries.length; entries.push(text); index.set(text,id); return id;
	}
	dxf(style: Style): number { return this.register(this.differentials,differentialXml(style)); }
	id(style: Style): number {
		const keys = Object.keys(style);
		if (!keys.length) return 0;
		if (keys.length !== 1 || keys[0] !== 'numFmt' || typeof style.numFmt !== 'string' || hasStyleComponents(style)) return this.styleId(style);
		const format = style.numFmt, existing = this.numberFormatIds.get(format);
		if (existing !== undefined) return existing;
		const id = this.styleId({numFmt:format});
		this.numberFormatIds.set(format,id);
		return id;
	}
	private styleId(style: Style): number {
		const fontId = style.font ? this.register(this.fonts,fontXml(style.font)) : 0;
		const fillId = style.fill ? this.register(this.fills,fillXml(style.fill)) : 0;
		const borderId = style.border ? this.register(this.borders,borderXml(style.border)) : 0;
		const numFmtId = style.numFmt && style.numFmt !== 'General' ? 164 + this.register(this.formats,style.numFmt) : 0;
		const attrs = {numFmtId,fontId,fillId,borderId,xfId:0,applyFont:!!fontId || undefined,applyFill:!!fillId || undefined,applyBorder:!!borderId || undefined,applyNumberFormat:!!numFmtId || undefined,applyAlignment:style.alignment ? true : undefined,applyProtection:style.protection ? true : undefined};
		return this.register(this.records,`<xf${attributes(attrs)}>${alignmentXml(style.alignment)}${protectionXml(style.protection)}</xf>`);
	}
	toXml(): string {
		const collection = (name:string,entries:string[]) => `<${name} count="${entries.length}">${entries.join('')}</${name}>`;
		return `${declaration}<styleSheet xmlns="${spreadsheetNamespace}">${collection('numFmts',this.formats.map((format,i)=>`<numFmt numFmtId="${i+164}" formatCode="${xml(format)}"/>`))}${collection('fonts',this.fonts)}${collection('fills',this.fills)}${collection('borders',this.borders)}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${collection('cellXfs',this.records)}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${collection('dxfs',this.differentials)}</styleSheet>`;
	}
}
function parseDifferential(node: XmlNode): Style {
	const result: Style = {};
	const font = child(node,'font'), fill = child(node,'fill'), border = child(node,'border'), alignment = child(node,'alignment'), protection = child(node,'protection');
	if (font) result.font = parseFont(font);
	if (fill) result.fill = parseFill(fill);
	if (border) result.border = parseBorder(border);
	if (alignment) result.alignment = parseAlignment(alignment);
	if (protection) result.protection = parseProtection(protection);
	const format = child(node,'numFmt')?.attributes.formatCode;
	if (format) result.numFmt = format;
	return result;
}
export function readStyleTable(root: XmlNode): {styles:Style[];differentialStyles:Style[];dateStyles:boolean[]} {
	const formats = new Map(builtins);
	for (const node of child(root,'numFmts')?.children ?? []) formats.set(Number(node.attributes.numFmtId),node.attributes.formatCode);
	const fonts = (child(root,'fonts')?.children ?? []).map(parseFont);
	const fills = (child(root,'fills')?.children ?? []).map(parseFill);
	const borders = (child(root,'borders')?.children ?? []).map(parseBorder);
	const records = child(root,'cellXfs')?.children ?? [];
	const styles = records.map(node => {
		const result: Style = {}, a = node.attributes;
		if (fonts[Number(a.fontId)]) result.font = fonts[Number(a.fontId)];
		if (Number(a.fillId) && fills[Number(a.fillId)]) result.fill = fills[Number(a.fillId)];
		const border = borders[Number(a.borderId)];
		if (border && Object.keys(border).length) result.border = border;
		if (Number(a.numFmtId) && formats.has(Number(a.numFmtId))) result.numFmt = formats.get(Number(a.numFmtId));
		const alignment = child(node,'alignment'), protection = child(node,'protection');
		if (alignment) result.alignment = parseAlignment(alignment);
		if (protection) result.protection = parseProtection(protection);
		return result;
	});
	return {styles,differentialStyles:(child(root,'dxfs')?.children ?? []).map(parseDifferential),dateStyles:records.map(node=>isDateFormat(formats.get(Number(node.attributes.numFmtId)) ?? ''))};
}
