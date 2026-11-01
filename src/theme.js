import { XlsxError } from './model-address.js';
import { parseXml, declaration } from './xml.js';
// Standard Office theme colors and fonts; custom imported themes replace this document.
const colors = [['dk1', '000000'], ['lt1', 'FFFFFF'], ['dk2', '1F497D'], ['lt2', 'EEECE1'], ['accent1', '4F81BD'], ['accent2', 'C0504D'], ['accent3', '9BBB59'], ['accent4', '8064A2'], ['accent5', '4BACC6'], ['accent6', 'F79646'], ['hlink', '0000FF'], ['folHlink', '800080']];
const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const font = (tag, typeface) => `<a:${tag}><a:latin typeface="${typeface}"/><a:ea typeface=""/><a:cs typeface=""/></a:${tag}>`;
export const defaultTheme = `${declaration}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office">${colors.map(([tag, value]) => `<a:${tag}><a:srgbClr val="${value}"/></a:${tag}>`).join('')}</a:clrScheme><a:fontScheme name="Office">${font('majorFont', 'Cambria')}${font('minorFont', 'Calibri')}</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${`<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr">${fill}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`.repeat(3)}</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
export function validateTheme(source) {
    const node = parseXml(source);
    if (node.name !== 'theme')
        throw new XlsxError('Invalid workbook theme.');
    return source;
}
