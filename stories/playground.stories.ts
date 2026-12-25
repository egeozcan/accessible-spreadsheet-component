import { html, nothing } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import type { Meta, StoryObj } from '@storybook/web-components-vite';
import 'y11n-spreadsheet';

interface PlaygroundArgs {
  rows: number;
  cols: number;
  readOnly: boolean;
  frozenRows: number;
  frozenCols: number;
  sheetTabs: boolean;
  hideStatusBar: boolean;
  rawInput: boolean;
  autoFitRows: boolean;
  overflowNumbers: 'fit' | 'clip';
  cellMenu: 'all' | 'objects';
  gridLabel: string;
  toolbar: boolean;
  toolbarItems: string;
}

const meta: Meta<PlaygroundArgs> = {
  title: 'Examples/Playground',
  parameters: {
    controls: { disable: false, expanded: true },
    docs: {
      // The snippet is the markup as rendered, without the frame around it
      source: {
        excludeDecorators: true,
        transform: (code: string) => code.replace(/=""/g, ''),
      },
    },
  },
  argTypes: {
    rows: { control: { type: 'number', min: 1, max: 5000 }, description: 'Number of rows. Attribute: `rows`' },
    cols: { control: { type: 'number', min: 1, max: 200 }, description: 'Number of columns. Attribute: `cols`' },
    readOnly: { control: 'boolean', description: 'Turns off editing. Attribute: `read-only`' },
    frozenRows: {
      control: { type: 'number', min: 0, max: 10 },
      description: 'Rows at the top that stay in view while scrolling. Attribute: `frozen-rows`',
    },
    frozenCols: {
      control: { type: 'number', min: 0, max: 10 },
      description: 'Columns at the left that stay in view while scrolling. Attribute: `frozen-cols`',
    },
    sheetTabs: {
      control: 'boolean',
      description: 'Shows the sheet tabs even with one sheet, so users can add more. Attribute: `sheet-tabs`',
    },
    hideStatusBar: { control: 'boolean', description: 'Hides the status bar under the grid. Attribute: `hide-status-bar`' },
    rawInput: {
      control: 'boolean',
      description: 'Stores typed values as typed, without recognising `15%`, `$1,200` or dates. Attribute: `raw-input`',
    },
    autoFitRows: {
      control: 'boolean',
      description: 'Rows grow with wrapped and large text. Attribute: `auto-fit-rows="false"` turns it off',
    },
    overflowNumbers: {
      control: 'inline-radio',
      options: ['fit', 'clip'],
      description: 'Numbers that do not fit their column are rounded or become `####` (`fit`), or are cut off (`clip`). Attribute: `overflow-numbers`',
    },
    cellMenu: {
      control: 'inline-radio',
      options: ['all', 'objects'],
      description: 'Which cells have a menu of commands: all, or those of tables and pivot tables. Attribute: `cell-menu`',
    },
    gridLabel: { control: 'text', description: 'Accessible name of the grid. Attribute: `grid-label`' },
    toolbar: {
      control: 'boolean',
      description: 'Adds a `<y11n-toolbar>`, a separate element that its `for` attribute points at the grid',
    },
    toolbarItems: {
      control: 'text',
      description:
        'The toolbar\'s controls: names of items and groups, `|` for a separator; empty for all of them. Attribute: `items` (of the toolbar)',
    },
  },
};

export default meta;

/**
 * Every setting that can be written as an HTML attribute, and the optional
 * toolbar. Change them in the **Controls** panel; the **Code** panel shows
 * the markup for the current values.
 */
export const Playground: StoryObj<PlaygroundArgs> = {
  args: {
    rows: 50,
    cols: 12,
    readOnly: false,
    frozenRows: 0,
    frozenCols: 0,
    sheetTabs: false,
    hideStatusBar: false,
    rawInput: false,
    autoFitRows: true,
    overflowNumbers: 'fit',
    cellMenu: 'all',
    gridLabel: 'Spreadsheet',
    toolbar: true,
    toolbarItems: 'history font alignment number | sortAscending sortDescending filter | freeze find',
  },
  render: (args) => html`
    ${args.toolbar
      ? html`<y11n-toolbar
          for="sheet"
          items=${ifDefined(args.toolbarItems.trim() || undefined)}
        ></y11n-toolbar>`
      : nothing}
    <y11n-spreadsheet
      id=${ifDefined(args.toolbar ? 'sheet' : undefined)}
      rows=${args.rows}
      cols=${args.cols}
      ?read-only=${args.readOnly}
      frozen-rows=${ifDefined(args.frozenRows || undefined)}
      frozen-cols=${ifDefined(args.frozenCols || undefined)}
      ?sheet-tabs=${args.sheetTabs}
      ?hide-status-bar=${args.hideStatusBar}
      ?raw-input=${args.rawInput}
      auto-fit-rows=${ifDefined(args.autoFitRows ? undefined : 'false')}
      overflow-numbers=${ifDefined(args.overflowNumbers === 'fit' ? undefined : args.overflowNumbers)}
      cell-menu=${ifDefined(args.cellMenu === 'all' ? undefined : args.cellMenu)}
      grid-label=${ifDefined(args.gridLabel === 'Spreadsheet' ? undefined : args.gridLabel)}
    ></y11n-spreadsheet>
  `,
};
