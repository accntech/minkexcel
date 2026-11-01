import { XlsxError } from './model.js';
import { attributes, child, children, xml } from './xml.js';
import { colorXml, parseColor } from './styles.js';
const permissions = ['selectLockedCells', 'selectUnlockedCells', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables', 'objects', 'scenarios'];
export function protectionXml(protection) {
    if (!protection)
        return '';
    const values = {};
    for (const key of ['sheet', 'algorithmName', 'hashValue', 'saltValue', 'spinCount', 'password'])
        values[key] = protection[key];
    for (const key of permissions)
        if (protection[key] !== undefined)
            values[key] = !protection[key];
    return `<sheetProtection${attributes(values)}/>`;
}
export function readProtection(node) {
    if (!node)
        return undefined;
    const result = {};
    for (const key of ['algorithmName', 'hashValue', 'saltValue', 'password'])
        if (node.attributes[key] !== undefined)
            result[key] = node.attributes[key];
    if (node.attributes.sheet !== undefined)
        result.sheet = ['1', 'true'].includes(node.attributes.sheet);
    if (node.attributes.spinCount !== undefined)
        result.spinCount = Number(node.attributes.spinCount);
    for (const key of permissions)
        if (node.attributes[key] !== undefined)
            result[key] = !['1', 'true'].includes(node.attributes[key]);
    return result;
}
function textFormula(rule, ref) {
    const value = `"${(rule.text ?? '').replace(/"/g, '""')}"`, cell = ref.split(/[: ]/)[0];
    const formulas = {
        containsText: `NOT(ISERROR(SEARCH(${value},${cell})))`, notContainsText: `ISERROR(SEARCH(${value},${cell}))`,
        beginsWith: `LEFT(${cell},LEN(${value}))=${value}`, endsWith: `RIGHT(${cell},LEN(${value}))=${value}`,
        containsBlanks: `LEN(TRIM(${cell}))=0`, notContainsBlanks: `LEN(TRIM(${cell}))>0`, containsErrors: `ISERROR(${cell})`, notContainsErrors: `NOT(ISERROR(${cell}))`
    };
    return formulas[rule.operator ?? 'containsText'];
}
function timeFormula(rule, ref) {
    const cell = ref.split(/[: ]/)[0];
    const formulas = {
        today: `FLOOR(${cell},1)=TODAY()`, yesterday: `FLOOR(${cell},1)=TODAY()-1`, tomorrow: `FLOOR(${cell},1)=TODAY()+1`,
        last7Days: `AND(TODAY()-FLOOR(${cell},1)<=6,FLOOR(${cell},1)<=TODAY())`,
        thisWeek: `AND(TODAY()-ROUNDDOWN(${cell},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${cell},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
        lastWeek: `AND(TODAY()-ROUNDDOWN(${cell},0)>=WEEKDAY(TODAY()),TODAY()-ROUNDDOWN(${cell},0)<WEEKDAY(TODAY())+7)`,
        nextWeek: `AND(ROUNDDOWN(${cell},0)-TODAY()>7-WEEKDAY(TODAY()),ROUNDDOWN(${cell},0)-TODAY()<15-WEEKDAY(TODAY()))`
    };
    if (formulas[rule.timePeriod ?? ''])
        return formulas[rule.timePeriod];
    const monthOffset = { lastMonth: -1, thisMonth: 0, nextMonth: 1 }[rule.timePeriod ?? ''];
    return monthOffset === undefined ? undefined : `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),${monthOffset})),YEAR(${cell})=YEAR(EDATE(TODAY(),${monthOffset})))`;
}
function thresholds(rule) {
    if (rule.cfvo)
        return rule.cfvo;
    if (rule.type === 'iconSet') {
        const count = Number((rule.iconSet ?? '3TrafficLights1')[0]);
        return Array.from({ length: count }, (_, index) => ({ type: 'percent', value: index * 100 / count }));
    }
    return [{ type: 'min' }, { type: 'max' }];
}
function thresholdXml(rule) {
    return thresholds(rule).map(value => `<cfvo${attributes({ type: value.type, val: value.value, gte: value.gte })}/>`).join('');
}
function ruleBody(rule, ref) {
    if (rule.type === 'colorScale')
        return `<colorScale>${thresholdXml(rule)}${(rule.color ?? []).map(value => colorXml('color', value)).join('')}</colorScale>`;
    if (rule.type === 'iconSet' && (rule.custom || rule.icons || ['3Stars', '3Triangles', '5Boxes'].includes(rule.iconSet ?? '')))
        throw new XlsxError('Extended conditional formatting icon sets are unsupported.');
    if (rule.type === 'iconSet')
        return `<iconSet${attributes({ iconSet: rule.iconSet ?? '3TrafficLights1', showValue: rule.showValue, reverse: rule.reverse })}>${thresholdXml(rule)}</iconSet>`;
    if (rule.type === 'dataBar')
        return `<dataBar${attributes({ showValue: rule.showValue, minLength: rule.minLength, maxLength: rule.maxLength })}>${thresholdXml(rule)}${colorXml('color', rule.color?.[0] ?? { argb: 'FF638EC6' })}</dataBar>`;
    const formulae = rule.formulae ?? (rule.type === 'containsText' ? [textFormula(rule, ref)] : rule.type === 'timePeriod' ? [timeFormula(rule, ref)] : []);
    return formulae.filter(value => value !== undefined).map(value => `<formula>${xml(value)}</formula>`).join('');
}
function ruleXml(rule, ref, priority, styles) {
    const type = rule.type === 'containsText' ? rule.operator ?? 'containsText' : rule.type;
    return `<cfRule${attributes({ type, priority: rule.priority ?? priority, dxfId: rule.style ? styles.dxf(rule.style) : undefined, stopIfTrue: rule.stopIfTrue,
        operator: rule.type === 'cellIs' || type === 'containsText' ? rule.operator : undefined, text: rule.text, timePeriod: rule.timePeriod,
        rank: rule.type === 'top10' ? rule.rank ?? 10 : undefined, percent: rule.percent, bottom: rule.bottom, aboveAverage: rule.aboveAverage, equalAverage: rule.equalAverage, stdDev: rule.stdDev })}>${ruleBody(rule, ref)}${rule.type === 'dataBar' ? extensionReference(priority) : ''}</cfRule>`;
}
export function conditionalFormattingXml(sheet, styles) {
    let priority = 0;
    return sheet.conditionalFormattings.map(group => `<conditionalFormatting sqref="${xml(group.ref)}">${group.rules.map(rule => ruleXml(rule, group.ref, ++priority, styles)).join('')}</conditionalFormatting>`).join('');
}
export function readConditionalFormatting(document, differentialStyles) {
    const groups = children(document, 'conditionalFormatting').map(group => ({ ref: group.attributes.sqref, rules: children(group, 'cfRule').map(node => readRule(node, differentialStyles)) }));
    mergeExtensions(document, groups);
    return groups;
}
function readRule(node, differentialStyles) {
    const a = node.attributes;
    const rule = { type: a.type, priority: Number(a.priority) };
    if (a.dxfId !== undefined)
        rule.style = structuredClone(differentialStyles[Number(a.dxfId)] ?? {});
    for (const key of ['operator', 'text', 'timePeriod'])
        if (a[key] !== undefined)
            rule[key] = a[key];
    for (const key of ['rank', 'stdDev'])
        if (a[key] !== undefined)
            rule[key] = Number(a[key]);
    for (const key of ['stopIfTrue', 'percent', 'bottom', 'aboveAverage', 'equalAverage'])
        if (a[key] !== undefined)
            rule[key] = ['1', 'true'].includes(a[key]);
    const textTypes = ['containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks', 'notContainsBlanks', 'containsErrors', 'notContainsErrors'];
    if (textTypes.includes(a.type)) {
        rule.type = 'containsText';
        rule.operator = a.type;
    }
    const formulae = children(node, 'formula').map(value => value.text);
    if (formulae.length)
        rule.formulae = formulae;
    const values = child(node, 'dataBar') ?? child(node, 'colorScale') ?? child(node, 'iconSet');
    if (values)
        readRuleValues(rule, values);
    return rule;
}
function readRuleValues(rule, node) {
    rule.cfvo = children(node, 'cfvo').map(value => ({ type: value.attributes.type, ...(value.attributes.val === undefined ? {} : { value: value.attributes.type === 'formula' ? value.attributes.val : Number(value.attributes.val) }), ...(value.attributes.gte === undefined ? {} : { gte: ['1', 'true'].includes(value.attributes.gte) }) }));
    const colors = children(node, 'color').map(value => parseColor(value));
    if (colors.length)
        rule.color = colors;
    for (const key of ['showValue', 'reverse'])
        if (node.attributes[key] !== undefined)
            rule[key] = ['1', 'true'].includes(node.attributes[key]);
    for (const key of ['minLength', 'maxLength'])
        if (node.attributes[key] !== undefined)
            rule[key] = Number(node.attributes[key]);
    if (node.attributes.iconSet !== undefined)
        rule.iconSet = node.attributes.iconSet;
}
const x14Namespace = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
function extensionId(position) { return `{00000000-0000-4000-8000-${position.toString(16).padStart(12, '0')}}`; }
function extensionReference(position) {
    return `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${x14Namespace}"><x14:id>${extensionId(position)}</x14:id></ext></extLst>`;
}
const barBooleans = ['border', 'gradient', 'negativeBarColorSameAsPositive', 'negativeBarBorderColorSameAsPositive'];
const barColors = ['borderColor', 'negativeBorderColor', 'negativeFillColor', 'axisColor'];
function extendedBarXml(rule, position) {
    const settings = { minLength: rule.minLength ?? 0, maxLength: rule.maxLength ?? 100, axisPosition: rule.axisPosition, direction: rule.direction };
    for (const key of barBooleans)
        settings[key] = rule[key];
    const values = thresholds(rule).map(value => `<x14:cfvo${attributes({ type: value.type, gte: value.gte })}>${value.value === undefined ? '' : `<xm:f>${xml(value.value)}</xm:f>`}</x14:cfvo>`).join('');
    return `<x14:cfRule type="dataBar" id="${extensionId(position)}"><x14:dataBar${attributes(settings)}>${values}${barColors.map(key => rule[key] ? colorXml('x14:' + key, rule[key]) : '').join('')}</x14:dataBar></x14:cfRule>`;
}
export function conditionalFormattingExtensionsXml(sheet) {
    let position = 0;
    const groups = sheet.conditionalFormattings.flatMap(group => {
        const rules = group.rules.map(rule => { position++; return rule.type === 'dataBar' ? extendedBarXml(rule, position) : ''; }).join('');
        return rules ? [`<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${rules}<xm:sqref>${xml(group.ref)}</xm:sqref></x14:conditionalFormatting>`] : [];
    });
    return groups.length ? `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${x14Namespace}"><x14:conditionalFormattings>${groups.join('')}</x14:conditionalFormattings></ext></extLst>` : '';
}
function linkedRules(document, groups) {
    const result = new Map();
    children(document, 'conditionalFormatting').forEach((group, gi) => children(group, 'cfRule').forEach((rule, ri) => {
        const list = child(rule, 'extLst');
        for (const ext of list?.children ?? []) {
            const id = child(ext, 'id');
            if (id)
                result.set(id.text, groups[gi].rules[ri]);
        }
    }));
    return result;
}
function mergeExtendedBar(rule, bar) {
    for (const key of barBooleans)
        if (bar.attributes[key] !== undefined)
            rule[key] = ['1', 'true'].includes(bar.attributes[key]);
    for (const key of ['direction', 'axisPosition'])
        if (bar.attributes[key] !== undefined)
            rule[key] = bar.attributes[key];
    for (const key of ['minLength', 'maxLength'])
        if (bar.attributes[key] !== undefined)
            rule[key] = Number(bar.attributes[key]);
    for (const key of barColors) {
        const color = child(bar, key);
        if (color)
            rule[key] = parseColor(color);
    }
    const values = children(bar, 'cfvo');
    if (values.length)
        rule.cfvo = values.map(value => {
            const formula = child(value, 'f')?.text;
            return { type: value.attributes.type, ...(formula === undefined ? {} : { value: value.attributes.type === 'formula' ? formula : Number(formula) }), ...(value.attributes.gte === undefined ? {} : { gte: ['1', 'true'].includes(value.attributes.gte) }) };
        });
}
function mergeExtensionGroup(group, linked) {
    for (const node of children(group, 'cfRule')) {
        if (node.attributes.type === 'iconSet')
            throw new XlsxError('Extended conditional formatting icon sets are unsupported.');
        const rule = linked.get(node.attributes.id), bar = child(node, 'dataBar');
        if (rule && bar)
            mergeExtendedBar(rule, bar);
    }
}
function mergeExtensions(document, groups) {
    const linked = linkedRules(document, groups);
    for (const ext of child(document, 'extLst')?.children ?? []) {
        for (const group of child(ext, 'conditionalFormattings')?.children ?? [])
            mergeExtensionGroup(group, linked);
    }
}
