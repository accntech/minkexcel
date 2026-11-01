import { attributes, declaration } from './xml.js';
export function relationshipsXml(entries) {
    return `${declaration}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(entry => `<Relationship${attributes(entry)}/>`).join('')}</Relationships>`;
}
export function relationshipPath(owner) {
    const slash = owner.lastIndexOf('/');
    return owner.slice(0, slash + 1) + '_rels/' + owner.slice(slash + 1) + '.rels';
}
export function relationshipId(node) {
    return Object.entries(node.attributes).find(([name]) => name.includes(':') && name.split(':').at(-1) === 'id')?.[1];
}
export function collectFeatureCells(sheet) {
    const result = { validations: [], hyperlinks: [], notes: [] };
    for (const row of sheet.rows.values())
        for (const cell of row.cells.values()) {
            if (cell.dataValidation !== undefined)
                result.validations.push(cell);
            if (cell.note !== undefined)
                result.notes.push(cell);
            const value = cell.value;
            if (value && typeof value === 'object' && 'hyperlink' in value)
                result.hyperlinks.push(cell);
        }
    return result;
}
