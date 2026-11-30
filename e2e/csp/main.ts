/**
 * The page `csp.spec.ts` serves, built with `vite build`, under
 * `style-src 'self'`: it shows everything that sets inline styles (column
 * widths, frozen panes, virtual-scroll spacers, conditional-format bars,
 * meters and icons, sheet tabs, toolbar color indicators, the rule manager).
 */
import './page.css';
import '../../src/index.js';
import type { GridData, Y11nSpreadsheet } from '../../src/index.js';

const sheet = document.querySelector('y11n-spreadsheet') as Y11nSpreadsheet;
const data: GridData = new Map();
for (let r = 0; r < 12; r++) {
  const value = String((r * 7) % 23);
  data.set(`${r}:0`, { rawValue: value, displayValue: value, type: 'number' });
  data.set(`${r}:1`, { rawValue: value, displayValue: value, type: 'number' });
  data.set(`${r}:2`, { rawValue: value, displayValue: value, type: 'number' });
}
data.set('0:3', { rawValue: 'Colored', displayValue: 'Colored', type: 'text', format: { textColor: '#c00000', backgroundColor: '#ffff00' } });

const range = (col: number) => ({ start: { row: 0, col }, end: { row: 11, col } });
sheet.setColumnWidth(1, 140);
sheet.addConditionalFormat({ range: range(0), condition: { type: 'dataBar' } });
sheet.addConditionalFormat({
  range: range(1),
  condition: { type: 'colorScale', min: { type: 'min', color: '#f8696b' }, max: { type: 'max', color: '#63be7b' } },
});
sheet.addConditionalFormat({ range: range(2), condition: { type: 'iconSet', icons: 'arrows3' } });
sheet.setData(data);
sheet.freezePanes(1, 1);
sheet.addSheet('Second');
sheet.goTo('D1');
