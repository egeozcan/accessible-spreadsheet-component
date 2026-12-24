/** Writes how a sheet is shown: frozen panes. */
import { colToLetter } from '../../types.js';
import { element } from '../xml.js';
import type { SheetWriting } from './sheet.js';

export function writeView(target: SheetWriting, active: boolean): void {
  const { frozenRows = 0, frozenCols = 0 } = target.sheet;
  let pane = '';
  if (frozenRows > 0 || frozenCols > 0) {
    const activePane = frozenRows > 0 ? (frozenCols > 0 ? 'bottomRight' : 'bottomLeft') : 'topRight';
    pane = element('pane', { xSplit: frozenCols || undefined, ySplit: frozenRows || undefined, topLeftCell: `${colToLetter(frozenCols)}${frozenRows + 1}`, activePane, state: 'frozen' }) + element('selection', { pane: activePane });
  }
  target.element('sheetViews', element('sheetViews', {}, element('sheetView', { tabSelected: active || undefined, workbookViewId: 0 }, pane)));
}
