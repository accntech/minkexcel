import type { Worksheet, Style, Cell } from './model.js';
import { attributes, declaration, type XmlNode } from './xml.js';

export type FeatureFragments = {
	sheetProtection: string; conditionalFormatting: string; dataValidations: string; hyperlinks: string;
	drawing: string; legacyDrawing: string; picture: string; tableParts: string; extLst: string;
};
export type FeaturePackage = {
	parts: Map<string, string | Uint8Array>;
	contentTypes: Array<{ PartName: string; ContentType: string }>;
	fragments: FeatureFragments;
};
export type FeatureStyles = { dxf(style: Style): number };
export type FeatureRelationship = { Id: string; Type: string; Target: string; TargetMode?: 'External' };
export function relationshipsXml(entries: FeatureRelationship[]): string {
	return `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(entry => `<Relationship${attributes(entry)}/>`).join('')}</Relationships>`;
}
export function relationshipPath(owner: string): string {
	const slash = owner.lastIndexOf('/');
	return owner.slice(0, slash + 1) + '_rels/' + owner.slice(slash + 1) + '.rels';
}
export function relationshipId(node: XmlNode): string | undefined {
	return Object.entries(node.attributes).find(([name]) => name.includes(':') && name.split(':').at(-1) === 'id')?.[1];
}
export function collectFeatureCells(sheet: Worksheet): {validations:Cell[];hyperlinks:Cell[];notes:Cell[]} {
	const result: {validations:Cell[];hyperlinks:Cell[];notes:Cell[]} = {validations:[],hyperlinks:[],notes:[]};
	for (const row of sheet.rows.values()) for (const cell of row.cells.values()) {
		if (cell.dataValidation !== undefined) result.validations.push(cell);
		if (cell.note !== undefined) result.notes.push(cell);
		const value = cell.value;
		if (value && typeof value === 'object' && 'hyperlink' in value) result.hyperlinks.push(cell);
	}
	return result;
}
