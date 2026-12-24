/** How a sheet is shown: frozen panes. Zoom, hidden gridlines and the like have no counterpart. */
import type { SheetPart } from './reading.js';
import { parseCell } from './reading.js';
import type { SheetWriting } from './writing.js';
import { boolAttr, child, element, indexAttr } from './xml.js';
import { colToLetter } from '../types.js';

export const VIEW: SheetPart = {
  elements: ['sheetViews'],
  read(node, sheet) {
    const view = child(node, 'sheetView');
    if (!view) return;
    const { attrs } = view;
    const pane = child(view, 'pane');
    const frozen = pane && (pane.attrs.state === 'frozen' || pane.attrs.state === 'frozenSplit');
    const zoom = indexAttr(attrs.zoomScale) ?? 100;
    if ((pane && !frozen) || zoom !== 100 || (attrs.view ?? 'normal') !== 'normal' || !boolAttr(attrs.showGridLines, true) || boolAttr(attrs.rightToLeft) || boolAttr(attrs.showFormulas) || !boolAttr(attrs.showZeros, true) || !boolAttr(attrs.showRowColHeaders, true)) {
      sheet.add('view-options');
    }
    if (!frozen) return;
    // How many are frozen, from the first one that is scrolled to
    const top = parseCell(attrs.topLeftCell) ?? { row: 0, col: 0 };
    const rows = (indexAttr(pane.attrs.ySplit) ?? 0) + (Number(pane.attrs.ySplit) > 0 ? top.row : 0);
    const cols = (indexAttr(pane.attrs.xSplit) ?? 0) + (Number(pane.attrs.xSplit) > 0 ? top.col : 0);
    const { limits } = sheet.book;
    if (rows > 0 && rows < limits.rows) sheet.out.frozenRows = rows;
    if (cols > 0 && cols < limits.cols) sheet.out.frozenCols = cols;
    sheet.uses(rows - 1, cols - 1);
  },
};

export function writeView(target: SheetWriting, active: boolean): void {
  const { frozenRows = 0, frozenCols = 0 } = target.sheet;
  let pane = '';
  if (frozenRows > 0 || frozenCols > 0) {
    const activePane = frozenRows > 0 ? (frozenCols > 0 ? 'bottomRight' : 'bottomLeft') : 'topRight';
    pane = element('pane', { xSplit: frozenCols || undefined, ySplit: frozenRows || undefined, topLeftCell: `${colToLetter(frozenCols)}${frozenRows + 1}`, activePane, state: 'frozen' }) + element('selection', { pane: activePane });
  }
  target.element('sheetViews', element('sheetViews', {}, element('sheetView', { tabSelected: active || undefined, workbookViewId: 0 }, pane)));
}
