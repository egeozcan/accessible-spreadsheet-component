/** Formatting cells through the Format cells dialog, and a format in words. The commands themselves are the grid's (`format-commands.ts`). */
import { html } from 'lit';
import type { FormatSampleCell, FormatTab } from '../../components/y11n-format-dialog.js';
import { describeFormat } from '../../formats/describe.js';
import type { SelectionFormat, SelectionFormatChange } from '../../formats/merge.js';
import { type CellCoord, cellKey } from '../../types.js';
import type { GridExtension, MenuPart, ObjectsHost } from '../objects-host.js';

/** What it needs of the grid's formatting. */
export interface CellFormatHost {
  /** Whether a selected cell can be formatted */
  readonly allowed: boolean;
  /** Says why not */
  refuse(): void;
  readonly sheetProtected: boolean;
  selection(): SelectionFormat;
  /** How many cells it was for, and how many were left out (which is said); null when it was refused */
  change(change: SelectionFormatChange): { count: number; locked: number } | null;
  sample(cell: CellCoord): FormatSampleCell;
  /** The codes of the workbook's custom number formats */
  codes(): string[];
}

export class FormatExtension implements GridExtension {
  constructor(
    private readonly _host: ObjectsHost,
    private readonly _format: CellFormatHost
  ) {}

  menu(): MenuPart {
    const { l10n } = this._host;
    const entry = { id: 'format-cells', label: l10n.t(l10n.strings.menu.formatCells), run: () => void this.openDialog() };
    const description = this._host.readOnly ? undefined : l10n.t(l10n.strings.menu.cellsLocked);
    return { group: 'format', entries: [this._format.allowed ? entry : { ...entry, disabled: true, description }] };
  }

  describe({ row, col }: CellCoord): string[] {
    const { l10n, view, selection } = this._host;
    const format = view.sheet(selection.sheet)?.cell(cellKey(row, col))?.format;
    const phrases = describeFormat(format, l10n);
    return phrases.length > 0 ? phrases : [l10n.t(l10n.strings.format.saidNone)];
  }

  openDialog(tab: FormatTab = 'number'): Promise<boolean> {
    if (!this._format.allowed) {
      this._format.refuse();
      return Promise.resolve(false);
    }
    const selection = this._format.selection();
    const cell = this._format.sample(this._host.selection.active);
    const codes = this._format.codes();
    const save = ({ detail }: CustomEvent<SelectionFormatChange>) => {
      const done = this._format.change(detail);
      this._host.closeDialog();
      const { l10n } = this._host;
      if (done?.locked === 0) this._host.announce(l10n.t(l10n.strings.format.applied, { count: done.count }));
    };
    return this._host.openDialog({
      about: this._host.hold(this._host.selection.range),
      selector: 'y11n-format-dialog',
      load: () => import('../../components/y11n-format-dialog.js'),
      render: () => html`<y11n-format-dialog
        .l10n=${this._host.l10n}
        .tab=${tab}
        .selection=${selection}
        .cell=${cell}
        .codes=${codes}
        .sheetProtected=${this._format.sheetProtected}
        @format-save=${save}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-format-dialog>`,
    });
  }
}
