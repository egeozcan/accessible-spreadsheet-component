// @vitest-environment jsdom
/**
 * Convergence while the grids are in the middle of something: two or three of
 * them, some in collaborative mode and some that apply everything at once, or
 * now the one and now the other,
 * with edits open in the editor and the formula bar, pastes and fills applied
 * over several frames, cut cells waiting, dialogs open, reloads, refusals,
 * changes made by code and by listeners, and every kind of object on a sheet.
 * At the end every grid stores the same workbook, the server's log replayed;
 * nothing the server says commits what someone is typing; the active cell is
 * always one that is shown, and the focus stays in the grid; and what is asked
 * for or written in a dialog reaches the cells it was opened for, or is said
 * to be lost.
 *
 * `FC_SEED` / `FC_RUNS` reproduce or widen a run, `FC_REPLAY` runs one
 * history (JSON), `FC_SHRINK` looks for a smaller one, `FC_DUMP` names a file
 * for the workbooks and the log of the last one.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import fc from 'fast-check';
import type { Workbook } from '../../engine/workbook.js';
import { type CellCoord, type SelectionRange, coordToRef, parseKey } from '../../types.js';
import type { Y11nFormulaBar } from '../../components/y11n-formula-bar.js';
import type { Y11nSpreadsheet } from '../../y11n-spreadsheet.js';
import { applyOperations } from '../apply.js';
import type { Transaction } from '../operations.js';
import type { SessionSnapshot } from '../session.js';
import { type Client, type World, focusProblems, shared, world } from './harness.js';

declare const process: { env: Record<string, string | undefined> };

const at = (row: number, col: number): CellCoord => ({ row, col });
const area = (row: number, col: number, rows: number, cols: number): SelectionRange => ({ start: at(row, col), end: at(row + rows - 1, col + cols - 1) });

const INITIAL: Workbook = {
  format: 'y11n-workbook',
  version: 3,
  sheets: [
    {
      id: 'm',
      name: 'Main',
      rows: 14,
      cols: 6,
      cells: {
        '0:0': { rawValue: 'Item' },
        '0:1': { rawValue: 'Qty' },
        '1:0': { rawValue: 'Pen', format: { borders: { top: { style: 'thin' } } } },
        '1:1': { rawValue: '12' },
        '2:0': { rawValue: 'Ink' },
        '2:1': { rawValue: '30' },
        '3:0': { rawValue: 'Cap' },
        '3:1': { rawValue: '7' },
        '4:1': { rawValue: '=SUM(B2:B4)' },
        '5:2': { rawValue: '=B2*2', format: { bold: true } },
        '7:0': { rawValue: 'City' },
        '7:1': { rawValue: 'Sold' },
        '8:0': { rawValue: 'Bursa' },
        '8:1': { rawValue: '4' },
        '9:0': { rawValue: 'Izmir' },
        '9:1': { rawValue: '=Towns[@City]&"!"' },
        '6:3': { rawValue: '=SUM(Towns[Sold])' },
      },
      tables: [{ id: 't', name: 'Towns', range: area(7, 0, 3, 2), totalsRow: false, style: { name: 'blue', bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false } }],
      comments: [{ id: 'n1', cell: at(2, 0), author: { name: 'Ann' }, text: 'Hi', at: '2026-01-05T14:30:00Z' }],
      conditionalFormats: [{ id: 'cf', range: area(1, 1, 3, 1), condition: { type: 'formula', formula: '=B2>$B$5' }, format: { bold: true } }],
    },
    { id: 'o', name: 'Other', rows: 8, cols: 3, cells: { '0:0': { rawValue: '=Main!B3+1' }, '1:0': { rawValue: 'x' } } },
  ],
  names: [{ name: 'Total', refersTo: '=$B$5', sheet: 'm' }],
};

type Internals = {
  _selection: { moveTo(row: number, col: number, extend?: boolean): void };
  _isEditing: boolean;
  _editValue: string;
  _handleSheetAdd(): void;
  _handleSheetRename(e: CustomEvent<{ id: number; name: string }>): void;
  _handleSheetDelete?(e: CustomEvent<{ id: number }>): void;
  _fillSelection(direction: 'down' | 'right'): void;
  _activeSheetId: number;
  _dialogs: { isOpen: boolean };
  _modeAnnouncement: string;
  _remoteAnnouncement: string;
  _remotePending: string[];
  _comments: { _drafts: Map<string, string> };
};
const inner = (g: Y11nSpreadsheet) => g as unknown as Internals;

type Made = 'text' | 'format' | 'borders' | 'width' | 'height' | 'hide' | 'unhide' | 'sizes' | 'freeze' | 'rule' | 'unrule' | 'name' | 'unname' | 'meta';
type Object_ = 'chart' | 'unchart' | 'sparklines' | 'merge' | 'unmerge' | 'validate' | 'unvalidate' | 'comment' | 'reply' | 'uncomment' | 'slicer' | 'choose' | 'unslice' | 'scenario' | 'pivot' | 'table' | 'untable' | 'retable' | 'totals';
type Structure = 'insertRows' | 'deleteRows' | 'insertColumns' | 'deleteColumns' | 'sort' | 'addSheet' | 'renameSheet' | 'removeSheet';
type Doing = 'open' | 'openBar' | 'more' | 'enter' | 'escape' | 'pick' | 'paste' | 'fill' | 'cut' | 'copy' | 'pasteCells' | 'undo' | 'redo' | 'listen' | 'shout' | 'show' | 'ask' | 'write' | 'answer' | 'dismiss';
type Saying = 'deliver' | 'process' | 'deny' | 'stale' | 'resync' | 'frame' | 'fetched' | 'reload' | 'older' | 'mode';
interface Step {
  t: Made | Object_ | Structure | Doing | Saying;
  c: number;
  row: number;
  col: number;
  n: number;
  /** Structure changes: made by code, at once */
  code: boolean;
}

const steps = (weight: number, ...t: Step['t'][]) => ({
  weight,
  arbitrary: fc.record({ t: fc.constantFrom(...t), c: fc.nat(2), row: fc.nat(10), col: fc.nat(3), n: fc.nat(3), code: fc.boolean() }),
});
const step: fc.Arbitrary<Step> = fc.oneof(
  steps(6, 'text', 'text', 'text', 'format', 'borders', 'width', 'height', 'hide', 'unhide', 'sizes', 'freeze', 'rule', 'unrule', 'name', 'unname', 'meta'),
  steps(6, 'chart', 'unchart', 'sparklines', 'merge', 'unmerge', 'validate', 'unvalidate', 'comment', 'reply', 'uncomment', 'slicer', 'choose', 'unslice', 'scenario', 'pivot', 'table', 'untable', 'retable', 'totals'),
  steps(5, 'insertRows', 'insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'sort', 'sort', 'addSheet', 'renameSheet', 'removeSheet'),
  steps(8, 'open', 'open', 'openBar', 'more', 'enter', 'escape', 'pick', 'paste', 'paste', 'fill', 'cut', 'copy', 'pasteCells', 'undo', 'undo', 'undo', 'redo', 'listen', 'shout', 'show'),
  steps(8, 'ask', 'ask', 'write', 'write', 'answer', 'dismiss'),
  steps(12, 'deliver', 'deliver', 'deliver', 'process', 'process', 'frame'),
  steps(2, 'deny', 'stale', 'resync', 'fetched', 'fetched', 'reload', 'older', 'mode')
);

const setup = fc.record({ clients: fc.integer({ min: 2, max: 3 }), collaborative: fc.tuple(fc.boolean(), fc.boolean(), fc.boolean()) });

let clip = '';
let frames: FrameRequestCallback[] = [];
const frame = () => frames.splice(0).forEach((f) => f(0));

function select(g: Y11nSpreadsheet, r1: number, c1: number, r2 = r1, c2 = c1): void {
  inner(g)._selection.moveTo(r1, c1);
  inner(g)._selection.moveTo(r2, c2, true);
  g.requestUpdate();
}

const bar = (g: Y11nSpreadsheet) => g.shadowRoot!.querySelector<Y11nFormulaBar>('y11n-formula-bar')!;
const field = (g: Y11nSpreadsheet) => bar(g).shadowRoot!.querySelector<HTMLTextAreaElement>('.formula-input')!;
const editor = (g: Y11nSpreadsheet) => g.shadowRoot!.querySelector<HTMLTextAreaElement>('#editor')!;
const key = (on: Element, name: string) => on.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, composed: true }));
function put(on: HTMLTextAreaElement, text: string): void {
  on.value = text;
  on.dispatchEvent(new Event('input', { bubbles: true }));
}

/** Every grid is on a page of its own really: one gets the focus without taking it from the field another is typed into. */
let acting: Y11nSpreadsheet | null = null;
const notFromOthers = (e: Event) => {
  const to = (e as FocusEvent).relatedTarget;
  if (acting && (!e.composedPath().includes(acting) || (to && to !== acting))) e.stopImmediatePropagation();
};
function turnTo(g: Y11nSpreadsheet): void {
  acting = g;
  // What a dialog opened here gives the focus back to is on this page
  let focused = document.activeElement as HTMLElement | null;
  if (focused !== g) {
    while (focused?.shadowRoot?.activeElement) focused = focused.shadowRoot.activeElement as HTMLElement;
    focused?.blur();
  }
  if (typing(g) !== null) (inner(g)._isEditing ? editor(g) : field(g)).focus();
  // Its user is on the cells, or in what is open
  else if (!inner(g)._dialogs.isOpen) g.focus();
  else g.shadowRoot!.querySelector<AnyDialog>(Object.values(DIALOGS).join())?.focusInitial();
  hadFocus = g.shadowRoot!.activeElement !== null;
}
/** Whether the focus was in the grid of whoever acts, before they do */
let hadFocus = false;

/** What is being typed in a grid, or null. */
const typing = (g: Y11nSpreadsheet) => (inner(g)._isEditing ? inner(g)._editValue : bar(g).draft);

/** Snapshots made earlier in this history */
let older = new Map<Client, SessionSnapshot>();

/** What was committed in this history */
let committed: string[] = [];

/**
 * What was opened for a cell. The cell gets a text of its own, by which it is
 * found again wherever it goes; not while there are copies of it, and not
 * once cells were cut, which something open doesn't go along with.
 */
interface Asked {
  client: Client;
  about: 'comment' | 'validation' | 'chart';
  sheet: string;
  mark: string;
  /** What was written for it and not sent */
  text: string;
}
let asked: Asked[] = [];
let hasCut = false;
/** Rules and charts stay where they are when rows are sorted, unlike comments */
let hasSorted = false;
/** Said to be lost, by grid */
let lostDrafts = new Set<Client>();

const DIALOGS = { comment: 'y11n-comment-card', validation: 'y11n-validation-dialog', chart: 'y11n-chart-dialog' } as const;
type AnyDialog = HTMLElement & { _set(changes: object): void; focusInitial(): void; updateComplete: Promise<unknown> };
const dialog = (g: Y11nSpreadsheet, about: Asked['about']) => g.shadowRoot!.querySelector<AnyDialog>(DIALOGS[about]);
const openFor = (client: Client) => [...asked].reverse().find((a) => a.client === client && dialog(client.grid, a.about));

/** Where the cell something was opened for is now; null when that can't be told. */
function markedCell({ client: { grid }, about, sheet, mark }: Asked): CellCoord | null {
  const name = grid.getSheetInfo().find((s) => s.id === sheet)?.name;
  if (hasCut || (hasSorted && about !== 'comment') || name === undefined) return null;
  const found = [...grid.getSheetData(name)].filter(([, cell]) => cell.rawValue.toLowerCase() === mark);
  return found.length === 1 ? parseKey(found[0][0]) : null;
}

const shownText = (g: Y11nSpreadsheet) => [inner(g)._modeAnnouncement, inner(g)._remoteAnnouncement, ...inner(g)._remotePending].join(' ');

async function ask(client: Client, { row, col, n, code }: Step, id: () => string): Promise<void> {
  const g = client.grid;
  if (row >= g.rows || col >= g.cols) return;
  const about = (['comment', 'comment', 'validation', 'chart'] as const)[n];
  const mark = `m${id()}`;
  g.fromCSV(mark, { start: at(row, col) });
  select(g, row, col);
  asked.push({ client, about, sheet: g.getSheetInfo().find((s) => s.name === g.activeSheet)!.id, mark, text: '' });
  void (about === 'comment' ? g.openComments() : about === 'validation' ? g.openValidationDialog() : g.openChartDialog());
  // Otherwise the next step comes while it is loaded
  for (let i = 0; !code && i < 100 && !dialog(g, about); i++) await new Promise((done) => setTimeout(done));
}

/** Write into what is open, or save it. */
async function answer(client: Client | undefined, s: Step, id: () => string): Promise<void> {
  const open = client && openFor(client);
  if (!open) return;
  const g = client.grid;
  turnTo(g);
  // Going there from the formula bar commits its text, during a paste once that ends
  if (typing(g) !== null) committed.push(typing(g)!);
  const el = dialog(g, open.about)!;
  await el.updateComplete;
  if (s.t === 'dismiss') {
    el.dispatchEvent(new CustomEvent('dialog-close'));
    // It gives the focus back once it is drawn: before it is another's turn
    return void (await new Promise((done) => setTimeout(done)));
  }
  const where = markedCell(open);
  const root = el.shadowRoot!;
  if (open.about === 'comment') {
    const text = root.querySelector<HTMLTextAreaElement>('#comment-text');
    if (!text) return;
    if (s.t === 'write') {
      put(text, (open.text = id()));
      return;
    }
    if (open.text === '' || text.value !== open.text) return;
    root.querySelector<HTMLElement>('#comment-send')!.click();
    const sent = g.getComments(g.activeSheet).find((c) => c.text === open.text);
    if (sent && where) expect(sent.cell, 'the cell of a comment').toEqual(where);
    if (sent) open.text = '';
    return;
  }
  if (s.t === 'write') {
    // About the cell itself: it says later where the dialog thinks that is
    if (!where) return;
    const ref = coordToRef(where);
    open.text = 'written';
    return el._set(open.about === 'validation' ? { type: 'custom', formula1: `=${ref}<>""` } : { source: `${ref}:${ref}` });
  }
  if (open.text === '') return;
  const made = () => (open.about === 'validation' ? g.getValidations() : g.getCharts());
  const known = new Set(made().map((o) => o.id));
  root.querySelector('form')?.requestSubmit();
  const now = made().find((o) => !known.has(o.id));
  if (!now || !where) return;
  const ref = coordToRef(where);
  if ('ranges' in now) expect([now.ranges[0].start, now.formula1], 'the cells of a rule').toEqual([where, `=${ref}<>""`]);
  else expect(now.source, 'the source of a chart').toBe(`=${ref}:${ref}`);
}

const TEXTS = ['1', 'Net', '=A2&"!"', '=SUM(Towns[Sold])', '=Other!A2', '=Main!B2', '', '=Total+1'];

async function act(w: World, s: Step, id: () => string): Promise<void> {
  const client = w.clients[s.c % w.clients.length];
  const g = client.grid;
  const { row, col, n } = s;
  turnTo(g);
  switch (s.t) {
    case 'process':
      return void w.sequencer.process(n + 1);
    case 'deliver':
      return void client.connection.deliver(n + 1);
    case 'frame':
      return frame();
    case 'deny':
    case 'stale':
      return w.sequencer.rejectNext(s.t === 'deny' ? 'DENIED' : 'STALE_BASE', client.connection.connectionId);
    case 'resync':
      return w.sequencer.requestResync(client.connection.connectionId);
    case 'fetched':
      return client.fetches.splice(0, 1).forEach((handOver) => handOver());
    case 'older':
      return void older.set(client, w.sequencer.snapshot());
    case 'reload':
      // Of the page's own accord, perhaps with one made a while ago
      return client.session.resync((s.code && older.get(client)) || w.sequencer.snapshot());
    case 'mode':
      // What waits is made at once when it is turned off
      return void (g.collaborative = !g.collaborative);
    case 'shout':
      // A page that writes what is typed in capitals, reloads included
      return g.addEventListener('data-change', () => {
        for (const [k, cell] of [...g.getSheetData(g.activeSheet)]) {
          const { row: r, col: c } = parseKey(k);
          if (/^k\d+z$/.test(cell.rawValue)) g.fromCSV(cell.rawValue.toUpperCase(), { start: at(r, c) });
        }
      });
    case 'undo':
    case 'redo':
      // Several in a row, before the server says anything
      for (let i = 0; i <= n; i++) g[s.t]();
      return;
    case 'show':
      return void g.activateSheet(g.sheets[n % g.sheets.length]);
    case 'escape':
      return void (typing(g) !== null && key(inner(g)._isEditing ? editor(g) : field(g), 'Escape'));
    case 'enter':
      // One in the formula bar during a paste waits for its end
      if (typing(g) !== null) committed.push(typing(g)!);
      return void (typing(g) !== null && key(inner(g)._isEditing ? editor(g) : field(g), 'Enter'));
    case 'more':
      return void (typing(g) !== null && put(inner(g)._isEditing ? editor(g) : field(g), typing(g) + 'x'));
    case 'pick':
      if (!inner(g)._isEditing) return;
      put(editor(g), '=');
      return void key(editor(g), n % 2 ? 'ArrowUp' : 'ArrowDown');
    case 'listen': {
      // A page that answers one event with a change of its own
      const type = ['selection-change', 'data-change', 'recalculate', 'structure-change'][n];
      return g.addEventListener(type, () => void (row < g.rows && col < g.cols && g.setCellFormat(`${row}:${col}`, { bold: true })), { once: true });
    }
    case 'write':
    case 'answer':
    case 'dismiss':
      return answer(w.clients.slice(s.c).find(openFor) ?? w.clients.find(openFor), s, id);
    case 'addSheet':
      return s.code ? void g.addSheet() : inner(g)._handleSheetAdd();
  }
  // Opening something ends an edit
  if (s.t === 'ask' && !inner(g)._dialogs.isOpen && typing(g) !== null) {
    committed.push(typing(g)!);
    key(inner(g)._isEditing ? editor(g) : field(g), 'Enter');
  }
  // Someone who types does nothing else; code goes on, and a row or column change by code commits the edit
  if (typing(g) !== null && s.t !== 'text' && s.t !== 'format' && !(s.code && /Rows|Columns|sort/.test(s.t))) return;
  // Nor does someone in a dialog
  if (inner(g)._dialogs.isOpen && !s.code && s.t !== 'text' && s.t !== 'format') return;
  if (row >= g.rows || col >= g.cols) return;
  if (s.t === 'ask') return ask(client, s, id);
  if (s.t === 'cut') hasCut = true;
  if (s.t === 'sort') hasSorted = true;
  const range = area(row, col, Math.min(n + 1, g.rows - row), Math.min(2, g.cols - col));
  const some = <T>(list: readonly T[]): T | undefined => list[n % (list.length || 1)];
  const table = g.getTables()[0];
  switch (s.t) {
    case 'text':
      return g.fromCSV(TEXTS[(row + n) % TEXTS.length] || '""', { start: at(row, col), delimiter: '\t' });
    case 'open':
      select(g, row, col);
      await g.updateComplete;
      key(g.shadowRoot!.querySelector('.ls-grid')!, 'F2');
      await g.updateComplete;
      return void (inner(g)._isEditing && put(editor(g), n === 0 ? `=B${row + 1}&"${id()}"` : id()));
    case 'openBar':
      select(g, row, col);
      await g.updateComplete;
      field(g).focus();
      return put(field(g), id());
    case 'format':
      return g.setRangeFormat(range, { italic: n > 1, bold: n === 1 });
    case 'borders':
      select(g, row, col, range.end.row, range.end.col);
      return void g.setSelectionBorders((['all', 'none', 'outline', 'bottom'] as const)[n]);
    case 'width':
      return g.setColumnWidths({ [col]: [60, 120, null, 90][n] });
    case 'height':
      return void g.setRowHeight(row, [40, 60, null, 30][n]);
    case 'hide':
      return void (n % 2 ? g.hideRows(row, 1) : g.hideColumns(col, 1));
    case 'unhide':
      return void (n % 2 ? g.unhideRows(row, 1) : g.unhideColumns(col, 1));
    case 'sizes':
      return void g.setDefaultSizes({ rowHeight: [30, 44, null, 50][n] });
    case 'freeze':
      return g.freezePanes(n, col);
    case 'rule':
      return void g.addConditionalFormat({ range, condition: { type: 'formula', formula: `=${n % 2 ? 'Total' : 'A1'}>1` }, format: { italic: true } });
    case 'unrule':
      return g.clearConditionalFormats(range);
    case 'name':
      return g.defineName(['Total', 'Rate', 'Half', 'Total'][n], `=$B$${row + 1}`, g.activeSheet);
    case 'unname':
      return void g.removeName(['Total', 'Rate', 'Half', 'Total'][n]);
    case 'meta':
      return g.setSheetMeta(g.activeSheet, n ? { n } : null);
    case 'chart':
      return void g.addChart({ source: `$A$${row + 1}:$B$${row + 2}` });
    case 'unchart': {
      const chart = some(g.getCharts());
      return void (chart && (s.code ? g.removeChart(chart.id) : g.updateChart(chart.id, { title: `T${n}` })));
    }
    case 'sparklines':
      return void (s.code ? g.addSparklines({ range: area(row, col, 1, 1), source: `A${row + 1}:B${row + 1}` }) : g.removeSparklines(range));
    case 'merge':
      return void g.mergeCells(range, s.code ? 'center' : 'across');
    case 'unmerge':
      return void g.unmergeCells(range);
    case 'validate':
      return void g.addValidation({ ranges: [range], type: 'whole', operator: 'greaterThan', formula1: '=B2', alert: { style: 'information' } } as never);
    case 'unvalidate':
      return void g.clearValidation(range);
    case 'comment':
      return void g.addComment(at(row, col), id(), { author: { name: client.name } });
    case 'reply':
    case 'uncomment': {
      const comment = some(g.getComments());
      return void (comment && (s.t === 'uncomment' ? g.removeComment(comment.id) : s.code ? g.resolveComment(comment.id) : g.replyToComment(comment.id, id(), { author: { name: client.name } })));
    }
    case 'slicer':
      return void (table && g.addSlicer({ table: table.id, field: table.columns[0], cell: at(row, 4) }));
    case 'choose':
    case 'unslice': {
      const slicer = some(g.getSlicers());
      return void (slicer && (s.t === 'unslice' ? g.removeSlicer(slicer.id) : g.setSlicerSelection(slicer.id, n ? ['Bursa'] : null)));
    }
    case 'scenario': {
      const scenario = some(g.getScenarios());
      return void (scenario && !s.code ? g.removeScenario(scenario.id) : g.addScenario({ name: id(), cells: [{ cell: at(row, col), value: '9' }] }));
    }
    case 'pivot':
      return void g.insertPivotTable({ source: 'Towns', rows: [{ field: 'City' }], values: [{ field: 'Sold', summary: 'sum' }] }, { cell: at(row, 4), sheet: g.activeSheet });
    case 'table':
      return void g.addTable(area(row, col, 2, 2));
    case 'untable':
      return void (table && g.removeTable(table.id));
    case 'retable':
      return void (table && g.updateTable(table.id, { name: ['Towns', 'Cities', 'Places', 'T9'][n] }));
    case 'totals':
      return void (table && g.updateTable(table.id, { totalsRow: n % 2 === 0 }));
    case 'insertRows':
    case 'deleteRows':
    case 'insertColumns':
    case 'deleteColumns': {
      const rows = s.t.endsWith('Rows');
      const size = rows ? g.rows : g.cols;
      if (s.t.startsWith('delete') && size < 4) return;
      if (s.code) return g[s.t](rows ? row : col, 1);
      select(g, row, col);
      if (s.t.startsWith('delete')) return void g[rows ? 'deleteSelectedRows' : 'deleteSelectedColumns']();
      return void (rows ? g.insertRowsAtSelection(n % 2 ? 'above' : 'below') : g.insertColumnsAtSelection(n % 2 ? 'left' : 'right'));
    }
    case 'sort': {
      const sorted = area(1, 0, Math.min(5, g.rows - 1), Math.min(3, g.cols));
      const direction = n % 2 ? 'descending' : 'ascending';
      if (s.code) return void g.sort(sorted, { col: 0, direction });
      select(g, 1, 0, sorted.end.row, sorted.end.col);
      return void g.sortSelection(direction);
    }
    case 'renameSheet': {
      const name = g.sheets[g.sheets.length - 1];
      const to = ['Ref', 'Notes', 'Other', 'Main'][n];
      if (g.sheets.includes(to)) return;
      if (s.code) return void g.renameSheet(name, to);
      g.activateSheet(name);
      return inner(g)._handleSheetRename(new CustomEvent('sheet-rename', { detail: { id: inner(g)._activeSheetId, name: to } }));
    }
    case 'removeSheet':
      return void (g.sheets.length > 2 && g.removeSheet(g.sheets[g.sheets.length - 1]));
    case 'fill':
      select(g, row, col, Math.min(row + 5, g.rows - 1), Math.min(col + 1, g.cols - 1));
      return inner(g)._fillSelection('down');
    case 'cut':
    case 'copy':
      select(g, row, col, range.end.row, range.end.col);
      return g[s.t]();
    case 'paste':
      // More than fits in one frame
      clip = Array.from({ length: 4 }, () => `${id()}\t${n % 2 ? '=B1' : id()}`).join('\n');
      select(g, row, col);
      void g.paste();
      break;
    case 'pasteCells':
      select(g, row, col);
      void g.paste();
      break;
  }
  // The clipboard is read
  for (let i = 0; i < 5; i++) await Promise.resolve();
}

/** The texts that were being typed when the server said something and that it must not have committed. */
type Typed = Map<Client, string>;

async function make(w: World, s: Step, id: () => string, lost: string[]): Promise<void> {
  const before: Typed = new Map();
  const said = ['deliver', 'process', 'fetched', 'reload'].includes(s.t);
  if (said) for (const c of w.clients) if (typing(c.grid) !== null) before.set(c, typing(c.grid)!);
  try {
    await act(w, s, id);
  } catch (error) {
    // No room for it, a name that is taken, a single cell to merge, a table in the way
    if (!(error instanceof RangeError || error instanceof TypeError)) throw error;
    if (said) throw error;
  }
  for (const c of w.clients) await c.grid.updateComplete;
  // The keyboard is still somewhere: on a cell that is shown, and in the grid it was in
  const lostIt = () => w.clients.flatMap(({ name, grid }) => focusProblems(grid, hadFocus && grid === acting).map((problem) => `${name}: ${problem}`));
  for (let i = 0; i < 20 && lostIt().length > 0; i++) await new Promise((done) => setTimeout(done));
  expect(lostIt(), `after ${s.t}`).toEqual([]);
  for (const c of w.clients) if (/is lost/.test(shownText(c.grid))) lostDrafts.add(c);
  // An edit ends only with its cell; what was typed is then not written anywhere
  for (const [c, text] of before) {
    const now = typing(c.grid);
    // Not the mark of a cell that something is open for
    const token = /(?<!m)k\d+z/.exec(text)?.[0];
    if (now === null && token && !committed.includes(text)) lost.push(token);
    if (now !== null && token) expect(now, 'what is being typed').toContain(token);
  }
}

afterEach(() => {
  document.body.innerHTML = '';
  vi.unstubAllGlobals();
  for (const type of ['blur', 'focusout']) document.removeEventListener(type, notFromOthers, true);
});

describe('co-editing in the middle of things', () => {
  it('ends with the same workbook everywhere, and commits nothing half-typed', async () => {
    // Loaded, so that a history goes the same way alone as after others
    await Promise.all([import('../../components/y11n-comment-card.js'), import('../../components/y11n-validation-dialog.js'), import('../../components/y11n-chart-dialog.js')]);
    for (const type of ['blur', 'focusout']) document.addEventListener(type, notFromOthers, true);
    vi.stubGlobal('requestAnimationFrame', (f: FrameRequestCallback) => frames.push(f));
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => Promise.resolve(clip), writeText: (text: string) => Promise.resolve(void (clip = text)) },
    });
    const { FC_SEED, FC_RUNS, FC_REPLAY, FC_SHRINK, FC_DUMP } = process.env;
    const examples = FC_REPLAY ? [JSON.parse(FC_REPLAY) as [{ clients: number; collaborative: [boolean, boolean, boolean] }, Step[]]] : [];
    await fc.assert(
      fc.asyncProperty(setup, fc.array(step, { minLength: 5, maxLength: 60, size: 'max' }), async ({ clients, collaborative }, history) => {
        acting = null;
        committed = [];
        older = new Map();
        asked = [];
        hasCut = false;
        hasSorted = false;
        lostDrafts = new Set();
        document.body.innerHTML = '';
        frames = [];
        clip = '';
        const w = await world(INITIAL, ['Ana', 'Bo', 'Cy'].slice(0, clients), { lateSnapshots: true });
        w.clients.forEach(({ grid }, i) => {
          grid.collaborative = collaborative[i];
          // A few cells are a large paste
          (grid.constructor as unknown as { PASTE_CHUNK_SIZE: number }).PASTE_CHUNK_SIZE = 3;
        });
        let ids = 0;
        const id = () => `k${++ids}z`;
        const lost: string[] = [];
        for (const s of history) await make(w, s, id, lost);
        // What was written for a cell that is still there waits for it
        for (const a of asked) {
          if (a.about !== 'comment' || a.text === '' || lostDrafts.has(a.client)) continue;
          expect([...inner(a.client.grid)._comments._drafts.values()].join('\n'), 'an unsent comment').toContain(a.text);
        }
        const settle = async () => {
          while (frames.length > 0) frame();
          await w.settle();
        };
        await settle();
        // What is still being typed is committed where it is now
        for (const { grid } of w.clients) {
          turnTo(grid);
          if (typing(grid) !== null) key(inner(grid)._isEditing ? editor(grid) : field(grid), 'Enter');
        }
        await settle();
        const log: Transaction[] = w.sequencer.log.map((t) => ({ id: `seq:${t.seq}`, ops: t.ops, sequenced: t.sequenced, source: 'remote', applied: true }));
        const expected = shared(applyOperations(INITIAL, log));
        if (FC_DUMP) {
          const fs = (await import(/* @vite-ignore */ 'node:fs' as string)) as { writeFileSync(path: string, text: string): void };
          fs.writeFileSync(FC_DUMP, JSON.stringify({ expected, log: w.sequencer.log, grids: w.clients.map((c) => shared(c.grid.getWorkbook())) }, null, 1));
        }
        for (const c of w.clients) expect(shared(c.grid.getWorkbook()), c.name).toEqual(expected);
        const written = JSON.stringify(log);
        for (const token of lost) expect(written).not.toContain(token);
      }),
      { seed: Number(FC_SEED ?? 20261224), numRuns: FC_REPLAY ? 1 : Number(FC_RUNS ?? 40), endOnFailure: !FC_SHRINK, examples }
    );
  }, 3_600_000);
});
