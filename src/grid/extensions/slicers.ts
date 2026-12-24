/** Slicers in the grid: on its floating layer, connected to the filter of a table or the formula of a pivot table; commands, dialog and what is said. */
import { css, html } from 'lit';
import type { TemplateResult } from 'lit';
import {
  type AddSlicerOptions,
  type BeforeSlicerChangeDetail,
  type CellCoord,
  type SelectionRange,
  type SheetSlicer,
  type SlicerChanges,
  coordToRef,
} from '../../types.js';
import type { FormProblem } from '../../components/modal.js';
import type { SlicerSelectDetail } from '../../components/y11n-slicer.js';
import type { SlicerCreateDetail, SlicerSettings, SlicerSourceChoice } from '../../components/y11n-slicer-dialog.js';
import type { BoxAnchor, FloatingKind, FloatingLayer, FloatingText } from '../../controllers/floating-layer.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { SlicersStrings } from '../../i18n/ns/slicers.js';
import { foldCase } from '../../engine/values.js';
import { MAX_OBJECT_SIZE } from '../../objects/anchor.js';
import { findObject, inRange } from '../../objects/collection.js';
import type { SheetView } from '../../objects/command.js';
import type { Operation } from '../../collab/operation-types.js';
import { addSlicers, changeSlicer, removeSlicer } from '../../slicers/commands.js';
import { DEFAULT_SLICER_SIZE, MAX_SLICER_COLUMNS, MAX_SLICER_TITLE, MIN_SLICER_SIZE, SLICERS } from '../../slicers/slicer.js';
import { type SlicerItem, type SlicerSource, chooseValue, columnOfFormula, sameField, slicerOrder } from '../../slicers/source.js';
import { jsonClone, jsonEqual } from '../../utils/json.js';
import { type GridExtension, type MenuEntry, type MenuPart, type ObjectsHost, checkedObject, tooLongText } from '../objects-host.js';

/** What a slicer shows, kept until something it may be made of changes. */
interface Read {
  slicer: SheetSlicer;
  revision: number;
  l10n: ObjectsHost['l10n'];
  source: SlicerSource | null;
  field: string | null;
  items: SlicerItem[];
  selected: ReadonlySet<string> | null;
  /** Why it has no values to choose from */
  problem: string;
}

/** The messages of the floating layer that are about slicers; the others are the same for everything on it. */
const OWN: ReadonlySet<FloatingText> = new Set(['behind', 'goTo', 'size', 'notChanged']);
/** How long after a choice its result is said, in ms: the last of several quick ones only. */
const SAY_AFTER = 500;

export class SlicersExtension implements GridExtension {
  private readonly _reads = new Map<string, Read>();
  /** Those where a plain click adds and removes */
  private readonly _several = new Set<string>();
  /** The slicer the focus is in, and what was selected in it when that was said last */
  private _heard: { id: string; selected: string } | null = null;
  private _timer: ReturnType<typeof setTimeout> | null = null;
  /** What was undone or redone and is said with the result, if there is one */
  private _step: { text: string; result: boolean } | null = null;

  constructor(
    private readonly _host: ObjectsHost,
    /** Where slicers float over the cells, with whatever else does */
    private readonly _layer: FloatingLayer
  ) {
    _layer.add(this._floating);
  }

  // ─── Reading ──────────────────────────────────────────

  private _t(key: keyof SlicersStrings, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.slicers[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private _read(slicer: SheetSlicer): Read {
    const { viewport, l10n } = this._host;
    const { revision } = viewport;
    const was = this._reads.get(slicer.id);
    if (was && was.revision === revision && was.slicer === slicer && was.l10n === l10n) return was;
    const source = this._host.slicerSource(slicer.source);
    const field = source?.field(slicer.field) ?? null;
    const read: Read = { slicer, revision, l10n, source, field, items: [], selected: null, problem: this._problem(slicer, source, field) };
    if (source && field !== null && !read.problem) {
      const items = slicerOrder(source.values(field), slicer.sort);
      read.items = was && jsonEqual(was.items, items) ? was.items : items;
      read.selected = source.selected(field);
    }
    this._reads.set(slicer.id, read);
    return read;
  }

  private _problem(slicer: SheetSlicer, source: SlicerSource | null, field: string | null): string {
    const named = columnOfFormula(slicer.field);
    if (!source) return 'table' in slicer.source ? this._t('sourceDeleted', { name: named?.table ?? '' }) : this._t('pivotDeleted');
    if (source.handmade) return this._t('handmade', { name: source.name });
    return field === null ? this._t('fieldDeleted', { field: this._title(slicer), name: source.name }) : '';
  }

  private _title(slicer: SheetSlicer): string {
    if (slicer.title) return slicer.title;
    return this._host.slicerSource(slicer.source)?.field(slicer.field) ?? columnOfFormula(slicer.field)?.column ?? this._t('untitled');
  }

  // ─── On the floating layer ────────────────────────────

  private readonly _floating: FloatingKind<SheetSlicer> = {
    name: 'slicer',
    tag: 'y11n-slicer',
    min: { width: MIN_SLICER_SIZE, height: MIN_SLICER_SIZE },
    max: { width: MAX_OBJECT_SIZE, height: MAX_OBJECT_SIZE },
    handle: '.head',
    scroller: '.list, .problem',
    items: () => this._sheet.objects().slicers,
    title: (slicer) => this._title(slicer),
    say: (text, params) => this._say(text, params),
    load: () => import('../../components/y11n-slicer.js'),
    render: (slicer, idle) => this._renderSlicer(slicer, idle),
    // A search is cleared first
    ownsEscape: (target) => target instanceof HTMLInputElement && target.value !== '',
    place: (slicer, change, said) => this._place(slicer, change, said),
  };

  private _say(text: FloatingText, params?: MessageParams): string {
    if (OWN.has(text)) return this._t(text as keyof SlicersStrings, params);
    const { l10n } = this._host;
    return l10n.t(l10n.strings.charts[text], params);
  }

  private _renderSlicer(slicer: SheetSlicer, idle: boolean): TemplateResult {
    const { items, selected, problem, source } = this._read(slicer);
    this._listen(slicer, selected);
    return html`<y11n-slicer
      .l10n=${this._host.l10n}
      .slicerTitle=${this._title(slicer)}
      .items=${items}
      .selected=${selected}
      .columns=${slicer.columns}
      .several=${this._several.has(slicer.id)}
      .problem=${problem}
      .locked=${source?.locked ?? false}
      .fixed=${this._host.locked}
      .idle=${idle}
      @slicer-select=${(e: CustomEvent<SlicerSelectDetail>) => this._choose(slicer.id, e.detail)}
      @slicer-several=${(e: CustomEvent<{ on: boolean }>) => {
        if (e.detail.on) this._several.add(slicer.id);
        else this._several.delete(slicer.id);
        this._host.requestUpdate();
      }}
      @slicer-action=${(e: CustomEvent<{ id: string }>) => this._act(slicer.id, e.detail.id)}
    ></y11n-slicer>`;
  }

  /** What is selected in the slicer the focus is in changed, whoever did it (a click, undo, a co-editor's pivot table): say it. */
  private _listen({ id }: SheetSlicer, selected: ReadonlySet<string> | null): void {
    if (!this._layer.holds('slicer', id)) return;
    const now = selected === null ? '*' : JSON.stringify([...selected].sort());
    if (this._heard?.id === id && this._heard.selected !== now) {
      this._layer.keepInView('slicer', id);
      if (this._step) this._step.result = true;
      this._saySoon(id);
    }
    this._heard = { id, selected: now };
  }

  private _saySoon(id: string): void {
    if (this._timer) clearTimeout(this._timer);
    this._timer = setTimeout(() => this._sayResult(id), this._step ? 0 : SAY_AFTER);
  }

  /** `text` was said of what was undone. While the focus is in a slicer, what is selected now goes with it, or it would cut that off. */
  undone(text: string): void {
    const id = this._heard?.id;
    if (id === undefined || !this._layer.holds('slicer', id)) return;
    this._step = { text, result: false };
    this._saySoon(id);
  }

  private _sayResult(id: string): void {
    this._timer = null;
    const step = this._step;
    this._step = null;
    const slicer = findObject(this._sheet.objects().slicers, id);
    const { items, selected, source } = (slicer && this._read(slicer)) ?? {};
    if (!slicer || !items || !source || (step && !step.result)) return;
    const title = this._title(slicer);
    const params = { title, selected: selected?.size ?? items.length, total: items.length, rows: source.result() };
    const result = this._t(selected === null ? 'pickedAll' : 'picked', params);
    this._host.announce(step ? `${step.text}. ${result}` : result);
  }

  private _choose(id: string, { key, toggle }: SlicerSelectDetail): void {
    const slicer = findObject(this._sheet.objects().slicers, id);
    if (!slicer) return;
    const { items, selected, source, field } = this._read(slicer);
    if (!source || field === null) return;
    this._step = null;
    const keep = key === null ? null : chooseValue(items.map((item) => item.key), selected, key, toggle);
    if (keep === null && selected === null) return this._sayResult(id);
    source.select(field, keep, 'user');
  }

  private _act(id: string, action: string): void {
    if (action === 'settings') void this.openDialog(id);
    else if (action === 'delete') this.removeAsUser(id);
    else if (action === 'move' || action === 'size') this._layer.startKeys('slicer', id, action);
  }

  private _place(slicer: SheetSlicer, change: (anchor: BoxAnchor) => BoxAnchor, said: string): void {
    if (!this._allowed('move', slicer.id)) return;
    this._host.run(changeSlicer(this._sheet.id, slicer.id, (s) => ({ ...s, anchor: change(s.anchor) })), { announce: said });
  }

  /** Put the focus on the values of a slicer. */
  focusSlicer(id: string): boolean {
    return this._layer.focus('slicer', id);
  }

  // ─── What the grid shows and says ─────────────────────

  names(ops: readonly Operation[]): string | null {
    const names = ops.flatMap((op) => {
      if ((op.type !== 'setObject' && op.type !== 'removeObject') || op.list !== 'slicers') return [];
      const slicer = op.type === 'setObject' ? (op.object as SheetSlicer) : findObject(this._host.view.sheet(op.sheet)?.objects().slicers ?? [], op.id);
      return slicer ? this._t('named', { title: this._title(slicer) }) : this._t('untitled');
    });
    return [...new Set(names)].join(', ') || null;
  }

  sheetShown(): string | null {
    const count = this._sheet.objects().slicers.length;
    return count > 0 ? this._t('onSheet', { count }) : null;
  }

  insert(): MenuEntry[] {
    return [{ id: 'slicer', label: this._t('insert'), disabled: this._host.locked, run: () => void this.openDialog(null) }];
  }

  menu(cell: CellCoord): MenuPart | null {
    return this._sourceAt(cell) ? { entries: this.insert() } : null;
  }

  // ─── Commands and API ─────────────────────────────────

  private _allowed(action: BeforeSlicerChangeDetail['action'], id: string): boolean {
    return this._host.allowed('before-slicer-change', { action, sheet: this._sheet.name, id } satisfies BeforeSlicerChangeDetail);
  }

  /** All tables and pivot tables of the workbook that can be filtered. */
  private _sources(): Array<{ source: SheetSlicer['source']; from: SlicerSource; label: string; sheet: string; range: SelectionRange }> {
    return this._host.view.sheets().flatMap((sheet) => {
      const { tables, pivots } = sheet.objects();
      const one = (source: SheetSlicer['source'], label: 'sourceTable' | 'sourcePivot', range: SelectionRange) => {
        const from = this._host.slicerSource(source);
        return from && !from.handmade ? [{ source, from, label: this._t(label, { name: from.name }), sheet: sheet.id, range }] : [];
      };
      return [
        ...tables.flatMap((t) => one({ table: t.id }, 'sourceTable', t.range)),
        ...pivots.flatMap(({ id, cell }) => {
          const layout = this._host.computed.arrayLayout(`${cell.row}:${cell.col}`, sheet.name)?.layout;
          const size = layout ? { rows: layout.headerRows + layout.rows.length, cols: layout.labelCols + layout.cols.length } : { rows: 1, cols: 1 };
          return one({ pivot: id, sheet: sheet.id }, 'sourcePivot', { start: cell, end: { row: cell.row + size.rows - 1, col: cell.col + size.cols - 1 } });
        }),
      ];
    });
  }

  private _sourceAt(cell: CellCoord) {
    const sheet = this._sheet.id;
    return this._sources().find((s) => s.sheet === sheet && inRange(s.range, cell.row, cell.col));
  }

  /** A place for new slicers: right of what they filter, where that is on the same sheet; else at the active cell. */
  private _placeFor(sheet: SheetView, near: SelectionRange | null): BoxAnchor {
    const { selection } = this._host;
    const at = near ? { row: near.start.row, col: Math.min(sheet.cols - 1, near.end.col + 2) } : sheet.id === selection.sheet ? selection.active : { row: 0, col: 0 };
    return { row: at.row, col: at.col, dx: 0, dy: 0, ...DEFAULT_SLICER_SIZE };
  }

  /** Several are put side by side, as long as the sheet has room. */
  private _beside(sheet: SheetView, { width, ...at }: BoxAnchor): BoxAnchor {
    const { viewport } = this._host;
    const x = viewport.left(at.col) + at.dx + width + 8;
    const next = x + width <= viewport.left(sheet.cols) ? { ...at, width, col: viewport.colAt(x), dx: Math.round(x - viewport.left(viewport.colAt(x))) } : { ...at, width };
    return this._layer.freePlace(next);
  }

  private _find(id: string): { sheet: SheetView; slicer: SheetSlicer } | null {
    for (const sheet of this._host.view.sheets()) {
      const slicer = findObject(sheet.objects().slicers, id);
      if (slicer) return { sheet, slicer };
    }
    return null;
  }

  add(sheet: SheetView, options: AddSlicerOptions): string {
    const { table, pivot, field, cell, width, height, sheet: _sheet, ...rest } = options;
    const wanted = table ?? pivot;
    const found = this._sources().find(
      ({ source, from }) => ('table' in source ? table !== undefined && source.table === wanted : pivot !== undefined && source.pivot === wanted) || ('table' in source === (table !== undefined) && foldCase(from.name) === foldCase(wanted ?? ''))
    );
    if (!found) throw new RangeError(`addSlicer: there is no ${pivot === undefined ? 'table' : 'pivot table'} "${wanted}" to filter`);
    const column = found.from.fields.find((f) => sameField(f, field));
    if (column === undefined) throw new RangeError(`addSlicer: "${found.from.name}" has no column "${field}"`);
    const near = found.sheet === sheet.id ? found.range : null;
    const free = this._placeFor(sheet, near);
    const place = cell ? { ...DEFAULT_SLICER_SIZE, dx: 0, dy: 0, ...cell } : sheet.id === this._sheet.id ? this._layer.freePlace(free) : free;
    const anchor = { ...place, width: width ?? place.width, height: height ?? place.height };
    const slicer = checkedObject(SLICERS, { ...rest, id: this._host.newId(), source: found.source, field: found.from.formula(column), anchor }, sheet, 'addSlicer');
    if (!this._host.run(addSlicers(this._host.view, sheet.id, [slicer]), { source: 'programmatic' })) {
      throw new RangeError(`addSlicer: the sheet "${sheet.name}" has as many slicers as it can have`);
    }
    return slicer.id;
  }

  list(sheet: SheetView): SheetSlicer[] {
    return jsonClone([...sheet.objects().slicers]);
  }

  update(id: string, changes: SlicerChanges): boolean {
    const found = this._find(id);
    if (!found) return false;
    const { sheet, slicer } = found;
    const { cell, width, height, ...rest } = changes;
    const anchor = { ...slicer.anchor, ...(cell ? { ...cell, dx: 0, dy: 0 } : {}), ...(width !== undefined ? { width } : {}), ...(height !== undefined ? { height } : {}) };
    const next = checkedObject(SLICERS, { ...slicer, ...rest, anchor }, sheet, 'updateSlicer');
    if (!jsonEqual(next, slicer)) this._host.run(changeSlicer(sheet.id, id, () => next), { source: 'programmatic' });
    return true;
  }

  remove(id: string): boolean {
    const found = this._find(id);
    return !!found && this._host.run(removeSlicer(found.sheet.id, id), { source: 'programmatic' });
  }

  removeAsUser(id: string): boolean {
    const slicer = findObject(this._sheet.objects().slicers, id);
    if (!slicer || this._host.refuse() || !this._allowed('remove', id)) return false;
    const title = this._title(slicer);
    this._layer.release();
    const done = this._host.run(removeSlicer(this._sheet.id, id), { announce: this._t('deleted', { title }) });
    if (done) this._host.focusCells();
    return done;
  }

  /** The values that are chosen in a slicer, as it shows them; null when all are, or there are none to choose from. */
  selection(id: string): string[] | null {
    const slicer = this._find(id)?.slicer;
    if (!slicer) return null;
    const { items, selected } = this._read(slicer);
    return selected && items.filter((item) => selected.has(item.key)).map((item) => item.text);
  }

  select(id: string, values: readonly string[] | null): boolean {
    const slicer = this._find(id)?.slicer;
    if (!slicer) return false;
    const { items, source, field, problem } = this._read(slicer);
    if (!source || field === null || problem) return false;
    if (values === null) return source.select(field, null, 'programmatic');
    const wanted = new Set(values.map(foldCase));
    const keys = items.filter((item) => wanted.has(foldCase(item.text))).map((item) => item.key);
    if (keys.length === 0) throw new RangeError(`setSlicerSelection: none of the values is in "${this._title(slicer)}"`);
    return source.select(field, keys.length === items.length ? null : new Set(keys), 'programmatic');
  }

  // ─── Dialog ───────────────────────────────────────────

  /** Insert slicers, or change the settings of one. */
  openDialog(id: string | null): Promise<boolean> {
    const existing = id === null ? null : findObject(this._sheet.objects().slicers, id);
    if ((id !== null && !existing) || this._host.refuse()) return Promise.resolve(false);
    const sources = existing ? [] : this._sources();
    if (!existing && sources.length === 0) {
      this._host.announce(this._t('noSources'));
      return Promise.resolve(false);
    }
    const at = existing ? undefined : this._sourceAt(this._host.selection.active);
    const choices = sources.map(({ label, from }, i): SlicerSourceChoice => ({ key: String(i), label, fields: from.fields }));
    const first = String(Math.max(0, sources.findIndex((s) => at !== undefined && jsonEqual(s.source, at.source))));
    const settings: SlicerSettings | null = existing
      ? { title: existing.title ?? '', columns: String(existing.columns), sort: existing.sort, width: String(existing.anchor.width), height: String(existing.anchor.height) }
      : null;
    let problem: FormProblem | null = null;
    const finish = (outcome: FormProblem | null) => {
      problem = outcome;
      if (problem) this._host.requestUpdate();
    };
    return this._host.openDialog({
      selector: 'y11n-slicer-dialog',
      load: () => import('../../components/y11n-slicer-dialog.js'),
      render: () => html`<y11n-slicer-dialog
        .l10n=${this._host.l10n}
        .sources=${choices}
        .source=${first}
        .settings=${settings}
        .readOnly=${this._host.locked}
        .problem=${problem}
        @slicer-create=${(e: CustomEvent<SlicerCreateDetail>) => finish(this._create(sources[Number(e.detail.source)], e.detail.fields))}
        @slicer-save=${(e: CustomEvent<SlicerSettings>) => finish(this._save(existing!.id, e.detail))}
        @dialog-close=${() => {
          this._host.closeDialog(!existing);
          if (existing) this.focusSlicer(existing.id);
        }}
      ></y11n-slicer-dialog>`,
    });
  }

  private _create(chosen: ReturnType<SlicersExtension['_sources']>[number], fields: readonly string[]): FormProblem | null {
    if (fields.length === 0) return { field: 'slicer-fields', text: this._t('fieldsProblem') };
    const sheet = this._sheet;
    // Where it is now
    const { sheet: on, range } = this._sources().find(({ source }) => jsonEqual(source, chosen.source)) ?? chosen;
    if (sheet.objects().slicers.length + fields.length > SLICERS.limit) return { text: this._t('tooMany') };
    let anchor = this._layer.freePlace(this._placeFor(sheet, on === sheet.id ? range : null));
    const slicers = fields.map((field, i): SheetSlicer => {
      if (i > 0) anchor = this._beside(sheet, anchor);
      return { id: this._host.newId(), source: chosen.source, field: chosen.from.formula(field), anchor, columns: 1, sort: 'ascending' };
    });
    const [{ id }] = slicers;
    if (this._host.refuse() || !this._allowed('create', id)) return { text: this._t('notChanged') };
    const announce = fields.length === 1 ? this._t('created', { title: fields[0], ref: coordToRef(slicers[0].anchor) }) : this._t('createdMore', { count: fields.length });
    if (!this._host.run(addSlicers(this._host.view, sheet.id, slicers), { announce })) return { text: this._t('notChanged') };
    this._host.closeDialog(false);
    this.focusSlicer(id);
    return null;
  }

  private _save(id: string, { title, columns, sort, width, height }: SlicerSettings): FormProblem | null {
    const sheet = this._sheet;
    const slicer = findObject(sheet.objects().slicers, id);
    if (!slicer) return { text: this._t('notChanged') };
    const whole = (text: string, min: number, max: number) => /^\s*\d+\s*$/.test(text) && Number(text) >= min && Number(text) <= max;
    if (!whole(columns, 1, MAX_SLICER_COLUMNS)) return { field: 'slicer-columns', text: this._t('columnsProblem', { max: MAX_SLICER_COLUMNS }) };
    for (const [field, size] of [['slicer-width', width], ['slicer-height', height]]) {
      if (!whole(size, MIN_SLICER_SIZE, MAX_OBJECT_SIZE)) return { field, text: this._t('sizeProblem', { min: MIN_SLICER_SIZE, max: MAX_OBJECT_SIZE }) };
    }
    const tooLong = tooLongText(this._host.l10n, ['slicer-title', title.trim(), MAX_SLICER_TITLE]);
    if (tooLong) return tooLong;
    const change = ({ title: _title, ...s }: SheetSlicer): SheetSlicer => ({
      ...s,
      ...(title.trim() ? { title: title.trim() } : {}),
      columns: Number(columns),
      sort,
      anchor: { ...s.anchor, width: Number(width), height: Number(height) },
    });
    const next = change(slicer);
    if (!jsonEqual(next, slicer)) {
      if (this._host.refuse() || !this._allowed('change', id)) return { text: this._t('notChanged') };
      if (!this._host.run(changeSlicer(sheet.id, id, change), { announce: this._t('changed', { title: this._title(next) }) })) return { text: this._t('notChanged') };
    }
    this._host.closeDialog(false);
    this.focusSlicer(id);
    return null;
  }
}

export const slicerStyles = css`
  .ls-slicer y11n-slicer {
    height: 100%;
    border-radius: 3px;
    overflow: hidden;
  }

  .ls-slicer y11n-slicer::part(head) { cursor: move; }
  .ls-slicer.ls-float-locked y11n-slicer::part(head) { cursor: auto; }
`;
