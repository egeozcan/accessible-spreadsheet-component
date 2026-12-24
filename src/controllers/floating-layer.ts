/**
 * Things that float over the cells (charts, slicers): placed by a cell, cut
 * off at the headers and frozen panes, moved and sized with the pointer and
 * the arrow keys, scrolled through, never hiding the focused cell. One layer
 * is shared by everything that floats, so there is one order for the Tab
 * key, the stacking and Alt+Shift+J, by position.
 *
 * A feature describes its things with a `FloatingKind` and draws what is in
 * the box; the element it draws is a `FloatingElement`. What the layer needs
 * of the grid it declares itself, and it answers the grid's questions
 * (`layer`, `announce`, `insert`, `key`, …) as any feature does.
 */
import { css, html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { ref } from 'lit/directives/ref.js';
import { repeat } from 'lit/directives/repeat.js';
import { bringIntoView } from '../components/modal.js';
import { inlineStyle } from '../directives/inline-style.js';
import type { MessageParams } from '../i18n/messages.js';
import { type CellCoord, coordToRef } from '../types.js';
import { jsonEqual } from '../utils/json.js';

/** A box in px from the first cell. */
export interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** A box as it is stored: the cell it starts in, how far into it, and its size in px. */
export interface BoxAnchor extends CellCoord {
  dx: number;
  dy: number;
  width: number;
  height: number;
}

/** Where cells are, in px from the first one, and what of them is in view. */
export interface LayerViewport {
  /** The scrolled view; 0 before it has a size */
  readonly width: number;
  readonly height: number;
  readonly scrollLeft: number;
  readonly scrollTop: number;
  readonly headers: { width: number; height: number };
  readonly frozen: { width: number; height: number; rows: number; cols: number };
  /** Default height of a row */
  readonly rowHeight: number;
  /** What it scrolls down by, in px: a row where rows snap, else 1 */
  readonly scrollStep: number;
  /** Where a column or row starts; the one after the last where the sheet ends */
  left(col: number): number;
  top(row: number): number;
  colAt(x: number): number;
  rowAt(y: number): number;
  /** Whether the focus is on a cell, or one is edited */
  readonly focused: boolean;
  /** False when it is at its end already */
  scrollBy(x: number, y: number): boolean;
}

/** What the layer asks of the grid it is over. */
export interface LayerHost {
  readonly viewport: LayerViewport;
  readonly view: { sheet(id: string): { rows: number; cols: number } | undefined };
  readonly selection: { sheet: string; active: CellCoord };
  /** Nothing can be moved or sized now; `refuse()` says why */
  readonly locked: boolean;
  refuse(): boolean;
  focusCells(): void;
  history(step: 'undo' | 'redo'): void;
  announce(text: string): void;
  requestUpdate(): void;
}

/** How a thing is changed with the arrow keys or the pointer. */
export type FloatingChange = 'move' | 'size';

/**
 * What the layer says of a thing: `{title}` is its title, `{ref}` a cell.
 * `size` is the tooltip of the corner that sizes it, `goTo` its entry in the
 * Insert menu, `behind` said with a cell under it.
 */
export type FloatingText = 'behind' | 'goTo' | 'size' | 'moving' | 'sizing' | 'movedTo' | 'sizedTo' | 'movedKept' | 'sizedKept' | 'cancelled' | 'notChanged';

export interface FloatingItem {
  id: string;
  anchor: BoxAnchor;
}

/** What has the focus in `box`, in the shadow trees there. */
function innermostFocus(box: HTMLElement): HTMLElement | undefined {
  let active = (box.getRootNode() as Document | ShadowRoot).activeElement;
  if (!active || !box.contains(active)) return undefined;
  while (active.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
  return active as HTMLElement;
}

/** The element drawn in a box. It has `focus()` for where its user starts. */
export interface FloatingElement extends HTMLElement {
  readonly updateComplete: Promise<unknown>;
  /** Out of view: it need not draw itself yet */
  idle?: boolean;
  /** Focus the button that starts moving or sizing it, after that ended */
  focusAction(change: FloatingChange): void;
}

/** Something that floats, as the feature it is of describes it. */
export interface FloatingKind<T extends FloatingItem = FloatingItem> {
  /** One word: the box gets the class `ls-<name>` and the attribute `data-<name>` with the id */
  readonly name: string;
  /** Tag of the `FloatingElement` that `render()` gives */
  readonly tag: string;
  readonly min: { width: number; height: number };
  readonly max: { width: number; height: number };
  /** What of the element the pointer moves it by */
  readonly handle: string;
  /** What of it scrolls by itself */
  readonly scroller: string;
  /** Those on the sheet shown */
  items(): readonly T[];
  title(item: T): string;
  say(text: FloatingText, params?: MessageParams): string;
  /** Loads the element, once there is something to draw with it */
  load(): Promise<unknown>;
  /** `idle`: far from what is in view, and without the focus */
  render(item: T, idle: boolean): TemplateResult;
  /** Whether Escape there is the element's own; otherwise it leads to the cells */
  ownsEscape(target: Element): boolean;
  /** The user moved or sized it: store what `change` makes of its anchor, and say `said`. */
  place(item: T, change: (anchor: BoxAnchor) => BoxAnchor, said: string): void;
}

interface Entry {
  kind: FloatingKind;
  item: FloatingItem;
  /** Of all things on the layer */
  key: string;
}

/** A thing being moved or sized: with the pointer, or with the arrow keys. */
interface Drag {
  key: string;
  change: FloatingChange;
  from: Box;
  now: Box;
  /** Where the pointer went down; null for the keyboard */
  pointer: { x: number; y: number } | null;
  /** The pointer went far enough to mean it */
  begun: boolean;
}

/** Pointer travel in px before a press on a handle is a move. */
const THRESHOLD = 4;

const overlaps = (a: Box, b: Box) => a.left < b.left + b.width && b.left < a.left + a.width && a.top < b.top + b.height && b.top < a.top + a.height;
const clamp = (v: number, low: number, high: number) => Math.max(low, Math.min(high, v));
const keyOf = (kind: Pick<FloatingKind, 'name'>, id: string) => `${kind.name}:${id}`;

export class FloatingLayer {
  private readonly _kinds: FloatingKind[] = [];
  private readonly _loading = new Map<FloatingKind, Promise<unknown>>();
  private readonly _loaded = new Set<FloatingKind>();
  private _drag: Drag | null = null;
  /** The finger that scrolls the grid from a thing */
  private _pan: { id: number; x: number; y: number } | null = null;
  /** The thing the focus is in, or was in last: Alt+Shift+J goes to the one after it */
  private _last: string | null = null;
  private _inside: string | null = null;
  /** What was drawn last, in order */
  private _drawn = '';

  constructor(
    private readonly _host: LayerHost,
    /** The element the layer is drawn in */
    private readonly _root: () => ParentNode | null,
    /** What to say when nothing floats over the sheet */
    private readonly _none: () => string
  ) {}

  /** Have the layer show another kind of thing. */
  add<T extends FloatingItem>(kind: FloatingKind<T>): void {
    this._kinds.push(kind);
  }

  // ─── Where things are ─────────────────────────────────

  private _box({ row, col, dx, dy, width, height }: BoxAnchor): Box {
    const { viewport } = this._host;
    return { left: viewport.left(col) + dx, top: viewport.top(row) + dy, width, height };
  }

  private _anchor({ left, top, width, height }: Box, { min, max }: FloatingKind): BoxAnchor {
    const { viewport } = this._host;
    const [x, y] = [Math.max(0, left), Math.max(0, top)];
    const col = viewport.colAt(x);
    const row = viewport.rowAt(y);
    return {
      row,
      col,
      dx: Math.round(x - viewport.left(col)),
      dy: Math.round(y - viewport.top(row)),
      width: Math.round(clamp(width, min.width, max.width)),
      height: Math.round(clamp(height, min.height, max.height)),
    };
  }

  private _boxNow({ key, item }: Entry): Box {
    return this._drag?.key === key ? this._drag.now : this._box(item.anchor);
  }

  private _entries(): Entry[] {
    return this._kinds.flatMap((kind) => kind.items().map((item) => ({ kind, item, key: keyOf(kind, item.id) })));
  }

  /** What floats over the sheet shown from top to bottom, as the keyboard reaches it. */
  private _inOrder(): Entry[] {
    return this._entries().sort(({ item: { anchor: a } }, { item: { anchor: b } }) => a.row - b.row || a.col - b.col || a.dy - b.dy || a.dx - b.dx);
  }

  private _entry(key: string): Entry | undefined {
    return this._entries().find((e) => e.key === key);
  }

  /** What is over a cell. */
  private _over({ row, col }: CellCoord): Entry[] {
    const entries = this._inOrder();
    if (entries.length === 0) return [];
    const { viewport } = this._host;
    const [left, top] = [viewport.left(col), viewport.top(row)];
    const cell = { left, top, width: viewport.left(col + 1) - left, height: viewport.top(row + 1) - top };
    return entries.filter((entry) => overlaps(this._boxNow(entry), cell));
  }

  /** A place for something new on the sheet shown: the one given, or further down where nothing is under it. */
  freePlace<A extends BoxAnchor>(place: A): A {
    const { viewport } = this._host;
    let anchor = place;
    for (let i = 0; i < 20; i++) {
      const under = this._entries().find(({ item }) => overlaps(this._box(item.anchor), this._box(anchor)));
      if (!under) break;
      const box = this._box(under.item.anchor);
      const row = viewport.rowAt(box.top + box.height + viewport.rowHeight);
      if (row <= anchor.row) break;
      anchor = { ...anchor, row };
    }
    return anchor;
  }

  // ─── What the grid asks of a feature ──────────────────

  announce(cell: CellCoord): { after?: string } | null {
    const over = this._over(cell);
    return over.length > 0 ? { after: over.map(({ kind, item }) => kind.say('behind', { title: kind.title(item) })).join(', ') } : null;
  }

  holdsFocus(): boolean {
    return this._inside !== null;
  }

  viewChanged(): void {
    if (this._kinds.some((kind) => kind.items().length > 0)) this._host.requestUpdate();
  }

  /** An entry for each thing, to go to it. */
  insert(): Array<{ id: string; label: string; separate: boolean; run(): void }> {
    return this._inOrder().map(({ kind, item }, i) => ({
      id: `${kind.name}-${item.id}`,
      label: kind.say('goTo', { title: kind.title(item) }),
      separate: i === 0,
      run: () => void this.focus(kind.name, item.id),
    }));
  }

  /** Alt+Shift+J: the next thing on the sheet. */
  key(e: KeyboardEvent): boolean {
    if (!e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey || e.code !== 'KeyJ') return false;
    const entries = this._inOrder();
    if (entries.length === 0) this._host.announce(this._none());
    else {
      const { kind, item } = entries[(entries.findIndex(({ key }) => key === this._last) + 1) % entries.length];
      this.focus(kind.name, item.id);
    }
    return true;
  }

  // ─── Drawing ──────────────────────────────────────────

  private _load(kind: FloatingKind): Promise<unknown> {
    let loading = this._loading.get(kind);
    if (!loading) {
      loading = kind.load().then(
        () => {
          this._loaded.add(kind);
          this._host.requestUpdate();
        },
        () => void this._loading.delete(kind)
      );
      this._loading.set(kind, loading);
    }
    return loading;
  }

  layer(): TemplateResult | null {
    const entries = this._inOrder();
    if (this._inside !== null && !entries.some((e) => e.key === this._inside)) {
      // Someone else deleted the thing the focus was in, or another sheet is shown
      this._inside = null;
      this._drag = null;
      this._host.focusCells();
    }
    this._keepFocus(entries);
    if (entries.length === 0) return null;
    for (const kind of new Set(entries.map((e) => e.kind))) void this._load(kind);
    const { viewport, selection } = this._host;
    const { headers, frozen } = viewport;
    const behind = new Set(viewport.focused && this._inside === null ? this._over(selection.active).map((e) => e.key) : []);
    // What starts in the frozen rows or columns stays with them; the rest is cut off below them
    return html`${[true, false].flatMap((rowFrozen) =>
      [true, false].map((colFrozen) => {
        const own = entries.filter(({ item: { anchor } }) => anchor.row < frozen.rows === rowFrozen && anchor.col < frozen.cols === colFrozen);
        if (own.length === 0) return nothing;
        const x = colFrozen ? 0 : frozen.width;
        const y = rowFrozen ? 0 : frozen.height;
        const view = {
          left: x + (colFrozen ? 0 : viewport.scrollLeft),
          top: y + (rowFrozen ? 0 : viewport.scrollTop),
          width: viewport.width > 0 ? viewport.width - headers.width - x : 1e6,
          height: viewport.height > 0 ? viewport.height - headers.height - y : 1e6,
        };
        const names = [...new Set(own.map(({ kind }) => `ls-${kind.name}s`))].join(' ');
        return html`<div
          class="ls-floats ${names} ${rowFrozen || colFrozen ? 'ls-floats-frozen' : ''}"
          style=${inlineStyle({
            left: `${headers.width + x}px`,
            top: `${headers.height + y}px`,
            width: viewport.width > 0 ? `${Math.max(0, view.width)}px` : '100%',
            height: viewport.height > 0 ? `${Math.max(0, view.height)}px` : '100%',
          })}
          @scroll=${(e: Event) => Object.assign(e.currentTarget as HTMLElement, { scrollTop: 0, scrollLeft: 0 })}
        >
          ${repeat(own, (e) => e.key, (e) => this._renderEntry(e, view, behind.has(e.key)))}
        </div>`;
      })
    )}`;
  }

  private _renderEntry(entry: Entry, view: Box, behind: boolean): TemplateResult {
    const { kind, item, key } = entry;
    const { locked, viewport } = this._host;
    const { name } = kind;
    const box = this._boxNow(entry);
    const dragged = this._drag?.key === key && this._drag.begun;
    const near = { left: view.left - 200, top: view.top - 200, width: view.width + 400, height: view.height + 400 };
    // On a narrow screen or zoomed in, no wider than what can be seen at once
    const width = viewport.width > 0 ? Math.min(box.width, Math.max(kind.min.width, viewport.width - viewport.headers.width - 8)) : box.width;
    const mode = dragged && !this._drag!.pointer ? this._modeText(entry) : null;
    return html`<div
      class="ls-float ls-${name} ${dragged ? 'ls-float-dragged' : ''} ${behind ? 'ls-float-behind' : ''} ${locked ? 'ls-float-locked' : ''}"
      data-float=${key}
      style=${inlineStyle({ left: `${box.left - view.left}px`, top: `${box.top - view.top}px`, width: `${width}px`, height: `${box.height}px` })}
      ${ref((el) => {
        if (el) (el as HTMLElement).dataset[name] = item.id;
      })}
      @keydown=${{ capture: true, handleEvent: (e: KeyboardEvent) => this._handleKeydown(e, entry) }}
      @focusin=${(e: FocusEvent) => this._handleFocusIn(e, key)}
      @focusout=${(e: FocusEvent) => this._handleFocusOut(e)}
      @wheel=${(e: WheelEvent) => this._handleWheel(e, kind)}
      @pointerdown=${(e: PointerEvent) => this._handlePointerDown(e, entry)}
      @pointermove=${(e: PointerEvent) => this._handlePointerMove(e, kind)}
      @pointerup=${(e: PointerEvent) => this._handlePointerUp(e)}
      @pointercancel=${() => this._cancelDrag(false)}
    >
      ${behind ? html`<div class="ls-float-name" aria-hidden="true" style=${inlineStyle({ top: `${Math.max(0, view.top - box.top)}px` })}>${kind.title(item)}</div>` : nothing}
      ${this._loaded.has(kind) ? kind.render(item, !overlaps(box, near) && this._inside !== key) : nothing}
      ${mode === null ? nothing : html`<div class="ls-float-mode ls-${name}-mode" role="application" tabindex="-1" aria-label=${mode} ${ref(this._focusMode)}>${mode}</div>`}
      ${locked ? nothing : html`<div class="ls-float-corner ls-${name}-corner" aria-hidden="true" title=${kind.say('size')}></div>`}
    </div>`;
  }

  private _boxElement(key: string): HTMLElement | null {
    return this._root()?.querySelector<HTMLElement>(`[data-float="${key}"]`) ?? null;
  }

  private _elementOf({ key, kind }: Entry): FloatingElement | null {
    return this._boxElement(key)?.querySelector<FloatingElement>(kind.tag) ?? null;
  }

  /** An element that is moved in the document loses the focus: when drawing changes the order, give it back. */
  private _keepFocus(entries: readonly Entry[]): void {
    const order = entries.map((e) => e.key).join(' ');
    if (order === this._drawn) return;
    this._drawn = order;
    const key = this._inside;
    const box = key === null ? null : this._boxElement(key);
    const held = box && innermostFocus(box);
    if (!held) return;
    queueMicrotask(() => {
      const now = (box!.getRootNode() as Document | ShadowRoot).activeElement;
      if (held.isConnected && (!now || now === document.body)) held.focus({ preventScroll: true });
    });
  }

  // ─── Focus and scrolling ──────────────────────────────

  /** Put the focus on a thing, loading its element first when it isn't there yet. False when there is none. */
  focus(name: string, id: string): boolean {
    const entry = this._entry(keyOf({ name }, id));
    if (!entry) return false;
    this._last = entry.key;
    void this._load(entry.kind).then(async () => {
      // Drawn by now, whether or not it was in view
      for (let i = 0; i < 5; i++) {
        // After a menu or dialog that is closing gave its focus back
        await new Promise((resolve) => setTimeout(resolve));
        const element = this._elementOf(entry);
        if (element) {
          this._reveal(this._boxElement(entry.key)!);
          element.idle = false;
          await element.updateComplete;
          element.focus();
          return;
        }
        this._host.requestUpdate();
      }
    });
    return true;
  }

  /** Scroll until a thing the focus is in is in view, after the rows under it moved. */
  keepInView(name: string, id: string): void {
    if (this._inside === keyOf({ name }, id)) requestAnimationFrame(() => this._inside && this._boxElement(this._inside) && this._reveal(this._boxElement(this._inside)!));
  }

  /** Whether the focus is in a thing. */
  holds(name: string, id: string): boolean {
    return this._inside === keyOf({ name }, id);
  }

  /** The user removes the thing the focus is in: where it goes next is up to the command. */
  release(): void {
    this._inside = null;
  }

  private _handleFocusIn(e: FocusEvent, key: string): void {
    this._last = key;
    if (this._inside !== key) {
      this._inside = key;
      this._host.requestUpdate();
    }
    const target = e.composedPath()[0] as HTMLElement;
    const box = e.currentTarget as HTMLElement;
    requestAnimationFrame(() => this._reveal(box, target));
  }

  private _handleFocusOut(e: FocusEvent): void {
    if ((e.currentTarget as Element).contains(e.relatedTarget as Node | null)) return;
    this._inside = null;
    // Leaving with the arrow keys still in use keeps where it is
    if (this._drag && !this._drag.pointer) this._keep(false);
    this._host.requestUpdate();
  }

  /** Scroll the grid until a box can be seen, then the page to what the keyboard is used on in it: the grid can be taller than the window. */
  private _reveal(floating: HTMLElement, target?: HTMLElement): void {
    this._revealInGrid(floating, target);
    // Once what the grid was scrolled to is drawn
    requestAnimationFrame(() => bringIntoView(innermostFocus(floating)));
  }

  /** Scroll until a box, or what has the focus in it when it is larger than the view, is clear of headers and frozen panes. */
  private _revealInGrid(floating: HTMLElement, target?: HTMLElement): void {
    const pane = floating.parentElement?.getBoundingClientRect();
    if (!pane || pane.width === 0) return;
    const distance = (box: DOMRect, from: 'left' | 'top', to: 'right' | 'bottom') => {
      if (box[from] < pane[from]) return box[from] - pane[from] - 4;
      if (box[to] > pane[to]) return Math.min(box[to] - pane[to] + 4, box[from] - pane[from]);
      return 0;
    };
    const { viewport } = this._host;
    // At least as far, where it stops at rows
    const { scrollStep } = viewport;
    const scroll = (x: number, y: number) => viewport.scrollBy(x, Math.sign(y) * Math.ceil(Math.abs(y) / scrollStep) * scrollStep);
    const whole = floating.getBoundingClientRect();
    const x = distance(whole, 'left', 'right');
    const y = distance(whole, 'top', 'bottom');
    if (x || y) scroll(x, y);
    if (!target?.isConnected || target === floating) return;
    const own = target.getBoundingClientRect();
    // A control in it, or a part of what is drawn; not what is as large as the box
    if (own.width === 0 || own.width > pane.width || own.height > pane.height) return;
    const moved = floating.getBoundingClientRect();
    const [dx, dy] = [moved.left - whole.left, moved.top - whole.top];
    const place = DOMRect.fromRect({ x: own.x + dx - (moved.left === whole.left && x ? x : 0), y: own.y + dy - (moved.top === whole.top && y ? y : 0), width: own.width, height: own.height });
    const [tx, ty] = [distance(place, 'left', 'right'), distance(place, 'top', 'bottom')];
    if (tx || ty) scroll(tx, ty);
  }

  /** Over a thing the wheel scrolls the grid, unless what is under the pointer can scroll that way. */
  private _handleWheel(e: WheelEvent, kind: FloatingKind): void {
    if (e.ctrlKey) return;
    const own = e.composedPath().find((el): el is HTMLElement => el instanceof HTMLElement && el.matches(kind.scroller));
    if (own) {
      const room = (at: number, view: number, all: number, by: number) => (by < 0 ? at > 0 : by > 0 && at + view < all - 1);
      if (room(own.scrollTop, own.clientHeight, own.scrollHeight, e.deltaY) || room(own.scrollLeft, own.clientWidth, own.scrollWidth, e.deltaX)) return;
    }
    const line = e.deltaMode === 1 ? this._host.viewport.rowHeight : 1;
    const [x, y] = e.shiftKey && !e.deltaX ? [e.deltaY, 0] : [e.deltaX, e.deltaY];
    if (this._host.viewport.scrollBy(x * line, y * line)) e.preventDefault();
  }

  // ─── Moving and sizing ────────────────────────────────

  private _handlePointerDown(e: PointerEvent, { kind, item, key }: Entry): void {
    const path = e.composedPath().filter((el): el is Element => el instanceof Element);
    const on = (selector: string) => path.some((el) => el.matches(selector));
    if (e.pointerType === 'touch' && !on('.ls-float-corner')) {
      // A drag that starts on a thing scrolls the grid, as beside it
      if (!on(kind.scroller)) this._pan = { id: e.pointerId, x: e.clientX, y: e.clientY };
      return;
    }
    const change = on('.ls-float-corner') ? 'size' : on(kind.handle) && !on('button') ? 'move' : null;
    if (!change || e.button !== 0 || this._host.locked) return;
    const from = this._box(item.anchor);
    this._drag = { key, change, from, now: from, pointer: { x: e.clientX, y: e.clientY }, begun: false };
    (e.currentTarget as HTMLElement).setPointerCapture?.(e.pointerId);
    e.preventDefault();
  }

  private _handlePointerMove(e: PointerEvent, kind: FloatingKind): void {
    if (this._pan && this._pan.id === e.pointerId) {
      this._host.viewport.scrollBy(this._pan.x - e.clientX, this._pan.y - e.clientY);
      this._pan = { id: e.pointerId, x: e.clientX, y: e.clientY };
      return;
    }
    const drag = this._drag;
    if (!drag?.pointer) return;
    const [x, y] = [e.clientX - drag.pointer.x, e.clientY - drag.pointer.y];
    if (!drag.begun && Math.hypot(x, y) < THRESHOLD) return;
    drag.begun = true;
    const { from } = drag;
    drag.now = this._bounded(drag.change === 'move' ? { ...from, left: from.left + x, top: from.top + y } : { ...from, width: from.width + x, height: from.height + y }, kind);
    this._host.requestUpdate();
  }

  private _handlePointerUp(e: PointerEvent): void {
    if (this._pan?.id === e.pointerId) this._pan = null;
    if (!this._drag?.pointer) return;
    if (this._drag.begun) this._keep();
    else this._drag = null;
  }

  private _bounded(box: Box, { min, max }: FloatingKind): Box {
    const { viewport, view, selection } = this._host;
    const sheet = view.sheet(selection.sheet)!;
    return {
      left: clamp(box.left, 0, viewport.left(sheet.cols) - 20),
      top: clamp(box.top, 0, viewport.top(sheet.rows) - 10),
      width: clamp(box.width, min.width, max.width),
      height: clamp(box.height, min.height, max.height),
    };
  }

  private _modeText({ kind, item }: Entry): string {
    return kind.say(this._drag?.change === 'size' ? 'sizing' : 'moving', { title: kind.title(item) });
  }

  /** What takes the arrow keys while a thing is moved or sized: a screen reader passes them on to an `application` only */
  private readonly _focusMode = (el?: Element): void => {
    if (el) queueMicrotask(() => (el as HTMLElement).focus({ preventScroll: true }));
  };

  /** Moving or sizing with the keys ends: the focus goes back to the button it began with. */
  private _leaveMode(drag: Drag): void {
    const entry = drag.pointer ? undefined : this._entry(drag.key);
    if (entry) this._elementOf(entry)?.focusAction(drag.change);
  }

  /** Move or size a thing with the arrow keys from now on, until Enter or Escape. */
  startKeys(name: string, id: string, change: FloatingChange): void {
    const entry = this._entry(keyOf({ name }, id));
    if (!entry || this._host.refuse()) return;
    const from = this._box(entry.item.anchor);
    this._drag = { key: entry.key, change, from, now: from, pointer: null, begun: true };
    this._host.requestUpdate();
  }

  private _handleKeydown(e: KeyboardEvent, { kind, key }: Entry): void {
    const drag = this._drag;
    // Where the focus goes inside its element isn't told out here, and the view may have been scrolled away
    if (drag?.key !== key && !['Control', 'Shift', 'Alt', 'Meta'].includes(e.key)) {
      requestAnimationFrame(() => {
        const box = this._inside === key ? this._boxElement(key) : null;
        if (box) this._reveal(box, innermostFocus(box));
      });
    }
    if (drag?.key !== key) {
      const letter = e.key.toLowerCase();
      // In a text field they undo what was typed there
      const step = (e.ctrlKey || e.metaKey) && !e.altKey && !(e.composedPath()[0] instanceof HTMLInputElement) ? (letter === 'y' || (e.shiftKey && letter === 'z') ? 'redo' : letter === 'z' ? 'undo' : null) : null;
      if (step) this._host.history(step);
      else if (e.key === 'Escape' && !kind.ownsEscape(e.composedPath()[0] as Element)) this._host.focusCells();
      else if (!this.key(e)) return;
    } else if (e.key === 'Escape') this._cancelDrag(true);
    else if (e.key === 'Enter' || (e.key === ' ' && !drag.pointer)) this._keep();
    else if (drag.pointer || !e.key.startsWith('Arrow') || e.ctrlKey || e.metaKey || e.altKey) return;
    else this._step(drag, e.key, kind);
    e.preventDefault();
    e.stopPropagation();
  }

  /** Move by a cell, or grow and shrink by the size of one. */
  private _step(drag: Drag, arrow: string, kind: FloatingKind): void {
    const { viewport } = this._host;
    const [x, y] = [arrow === 'ArrowRight' ? 1 : arrow === 'ArrowLeft' ? -1 : 0, arrow === 'ArrowDown' ? 1 : arrow === 'ArrowUp' ? -1 : 0];
    const { left, top, width, height } = drag.now;
    if (drag.change === 'size') {
      const step = viewport.rowHeight;
      drag.now = this._bounded({ ...drag.now, width: width + x * step, height: height + y * step }, kind);
      this._host.announce(kind.say('sizedTo', { width: Math.round(drag.now.width), height: Math.round(drag.now.height) }));
    } else {
      const [col, row] = [viewport.colAt(left), viewport.rowAt(top)];
      const atCol = x === 0 ? left : x > 0 ? viewport.left(col + 1) : left > viewport.left(col) ? viewport.left(col) : viewport.left(Math.max(0, viewport.colAt(left - 1)));
      const atRow = y === 0 ? top : y > 0 ? viewport.top(row + 1) : top > viewport.top(row) ? viewport.top(row) : viewport.top(viewport.rowAt(Math.max(0, top - 1)));
      drag.now = this._bounded({ ...drag.now, left: atCol, top: atRow }, kind);
      this._host.announce(kind.say('movedTo', { ref: coordToRef(this._anchor(drag.now, kind)) }));
    }
    this._host.requestUpdate();
    requestAnimationFrame(() => {
      const box = this._boxElement(drag.key);
      if (box) this._reveal(box);
    });
  }

  private _keep(focus = true): void {
    const drag = this._drag;
    this._drag = null;
    if (drag && focus) this._leaveMode(drag);
    const entry = drag && this._entry(drag.key);
    if (!drag || !entry) return;
    const { kind, item } = entry;
    const { row, col, dx, dy, width, height } = this._anchor(drag.now, kind);
    // Where rows or columns came in meanwhile, only what was changed is replaced
    const change = (anchor: BoxAnchor): BoxAnchor => (drag.change === 'move' ? { ...anchor, row, col, dx, dy } : { ...anchor, width, height });
    this._host.requestUpdate();
    if (jsonEqual(change(item.anchor), item.anchor)) return void this._host.announce(kind.say('notChanged'));
    if (this._host.refuse()) return;
    kind.place(item, change, drag.change === 'move' ? kind.say('movedKept', { ref: coordToRef({ row, col }) }) : kind.say('sizedKept', { width, height }));
  }

  private _cancelDrag(say: boolean): void {
    this._pan = null;
    const drag = this._drag;
    if (!drag) return;
    this._drag = null;
    if (say) {
      this._leaveMode(drag);
      const kind = this._entry(drag.key)?.kind;
      if (kind) this._host.announce(kind.say('cancelled'));
    }
    this._host.requestUpdate();
  }
}

export const floatingStyles = css`
  .ls-floats {
    position: absolute;
    z-index: 8;
    overflow: hidden;
    overflow: clip;
    pointer-events: none;
  }

  .ls-floats-frozen { z-index: 9; }

  .ls-float {
    position: absolute;
    box-sizing: border-box;
    pointer-events: auto;
    touch-action: pinch-zoom;
    background: var(--ls-cell-bg, #fff);
    border: 1px solid var(--ls-chart-border, #767676);
    border-radius: 4px;
  }

  .ls-float:focus-within,
  .ls-float-dragged {
    border-color: var(--ls-chart-accent, #1a73e8);
    box-shadow: 0 0 0 1px var(--ls-chart-accent, #1a73e8);
  }

  .ls-float-dragged > * { opacity: 0.85; }

  .ls-float > .ls-float-mode {
    position: absolute;
    inset: auto 0 0 0;
    padding: 4px 8px;
    border-top: 1px solid var(--ls-chart-accent, #1a73e8);
    background: var(--ls-cell-bg, #fff);
    color: var(--ls-text-color, #333);
    outline: none;
    opacity: 1;
  }

  .ls-float-corner {
    position: absolute;
    right: 0;
    bottom: 0;
    width: 24px;
    height: 24px;
    cursor: nwse-resize;
    background: linear-gradient(135deg, transparent 72%, var(--ls-chart-accent, #1a73e8) 72% 78%, transparent 78% 86%, var(--ls-chart-accent, #1a73e8) 86% 92%, transparent 92%);
    opacity: 0;
  }

  .ls-float:hover .ls-float-corner,
  .ls-float:focus-within .ls-float-corner { opacity: 1; }

  /* The active cell is under it: the cells show, with an outline where it is */
  .ls-float.ls-float-behind {
    background: transparent;
    border-style: dashed;
    pointer-events: none;
  }

  .ls-float-behind > :not(.ls-float-name) { opacity: 0; }

  .ls-float-name {
    position: absolute;
    right: 0;
    top: 0;
    max-width: 60%;
    padding: 1px 6px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    font-size: 11px;
    color: var(--ls-text-color, #333);
    background: var(--ls-header-bg, #f3f3f3);
  }

  @media (hover: none) {
    .ls-float-corner { opacity: 1; }
  }

  @media (forced-colors: active) {
    .ls-float { border-color: CanvasText; }
    .ls-float:focus-within { outline: 2px solid Highlight; }
  }
`;
