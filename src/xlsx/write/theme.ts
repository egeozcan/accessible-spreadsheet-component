/** The theme written into files: Office's colours, but for the fourth accent, which is our tables' purple. */
import { THEME, THEME_NAMES } from '../colors.js';
import { NS } from './package.js';

const solid = (tint = '') => `<a:solidFill><a:schemeClr val="phClr">${tint}</a:schemeClr></a:solidFill>`;
const line = (w: number) => `<a:ln w="${w}">${solid()}<a:prstDash val="solid"/></a:ln>`;
const font = (name: string, face: string) => `<a:${name}><a:latin typeface="${face}"/><a:ea typeface=""/><a:cs typeface=""/></a:${name}>`;

export function themeXml(): string {
  const colors = THEME_NAMES.map(([name, index]) => `<a:${name}><a:srgbClr val="${THEME[index].toUpperCase()}"/></a:${name}>`).join('');
  const effect = '<a:effectStyle><a:effectLst/></a:effectStyle>';
  return (
    `<a:theme xmlns:a="${NS.a}" name="Office"><a:themeElements><a:clrScheme name="Office">${colors}</a:clrScheme>` +
    `<a:fontScheme name="Office">${font('majorFont', 'Calibri Light')}${font('minorFont', 'Calibri')}</a:fontScheme>` +
    `<a:fmtScheme name="Office"><a:fillStyleLst>${solid().repeat(3)}</a:fillStyleLst><a:lnStyleLst>${line(6350)}${line(12700)}${line(19050)}</a:lnStyleLst>` +
    `<a:effectStyleLst>${effect.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${solid().repeat(3)}</a:bgFillStyleLst></a:fmtScheme>` +
    '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
  );
}
