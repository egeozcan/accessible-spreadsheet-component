// @vitest-environment jsdom
/** The floating layer with two kinds of things on it, over a plain sheet of cells of 100 x 20 px. */
import { afterEach, describe, expect, it, vi } from 'vitest';
import { html, render } from 'lit';
import { type BoxAnchor, type FloatingItem, type FloatingKind, FloatingLayer, type LayerHost } from '../floating-layer.js';

const COL = 100;
const ROW = 20;

/** Something to draw in a box: a button to size it with and one to move it. */
class Thing extends HTMLElement {
  readonly updateComplete = Promise.resolve(true);
  idle = false;
  connectedCallback(): void {
    this.innerHTML = '<button class="size">size</button><button class="move">move</button>';
  }
  override focus(): void {
    this.querySelector('button')!.focus();
  }
  focusAction(change: string): void {
    this.querySelector<HTMLElement>(`.${change}`)!.focus();
  }
}
customElements.define('test-note', class extends Thing {});
customElements.define('test-list', class extends Thing {});

const anchor = (row: number, col: number, more: Partial<BoxAnchor> = {}): BoxAnchor => ({ row, col, dx: 0, dy: 0, width: 150, height: 50, ...more });

function setUp(notes: FloatingItem[], lists: FloatingItem[], frozen = { rows: 0, cols: 0 }) {
  const root = document.body.appendChild(document.createElement('div'));
  const said: string[] = [];
  const state = { active: { row: 0, col: 0 }, focused: false, locked: false, notes, lists };
  const host: LayerHost = {
    viewport: {
      width: 640, height: 420, scrollLeft: 0, scrollTop: 0,
      headers: { width: 40, height: ROW },
      frozen: { ...frozen, width: frozen.cols * COL, height: frozen.rows * ROW },
      rowHeight: ROW,
      scrollStep: ROW,
      left: (col) => col * COL,
      top: (row) => row * ROW,
      colAt: (x) => Math.floor(x / COL),
      rowAt: (y) => Math.floor(y / ROW),
      get focused() {
        return state.focused;
      },
      scrollBy: () => true,
    },
    view: { sheet: () => ({ rows: 100, cols: 20 }) },
    get selection() {
      return { sheet: 's', active: state.active };
    },
    get locked() {
      return state.locked;
    },
    refuse: () => state.locked,
    focusCells: vi.fn(),
    history: vi.fn(),
    announce: (text) => void said.push(text),
    requestUpdate: () => draw(),
  };
  const layer = new FloatingLayer(host, () => root, () => 'nothing here');
  const draw = () => render(layer.layer(), root);
  const kind = (name: string, items: () => FloatingItem[], set: (items: FloatingItem[]) => void): FloatingKind => ({
    name,
    tag: `test-${name}`,
    min: { width: 40, height: 30 },
    max: { width: 400, height: 300 },
    handle: '.head',
    scroller: '.none',
    items,
    title: ({ id }) => `${name} ${id}`,
    say: (text, params = {}) => [text, ...Object.values(params)].join(' '),
    load: () => Promise.resolve(),
    render: (_item, idle) => (name === 'note' ? html`<test-note .idle=${idle}></test-note>` : html`<test-list .idle=${idle}></test-list>`),
    ownsEscape: () => false,
    place(item, change, text) {
      set(items().map((i) => (i.id === item.id ? { ...i, anchor: change(i.anchor) } : i)));
      said.push(text);
      draw();
    },
  });
  layer.add(kind('note', () => state.notes, (next) => (state.notes = next)));
  layer.add(kind('list', () => state.lists, (next) => (state.lists = next)));
  draw();
  return { layer, root, host, said, state, draw };
}

const settle = () => new Promise((r) => setTimeout(r, 20));
const altShiftJ = () => new KeyboardEvent('keydown', { key: 'J', code: 'KeyJ', altKey: true, shiftKey: true });
const focusedBox = () => (document.activeElement?.closest('[data-float]') as HTMLElement | null)?.dataset.float ?? null;

afterEach(() => {
  document.body.innerHTML = '';
});

describe('floating layer', () => {
  it('has one order by position for what two features put on it: in the page, in the menu and for the next-thing key', async () => {
    const { layer, root } = setUp(
      [{ id: 'low', anchor: anchor(20, 0) }, { id: 'top', anchor: anchor(1, 0) }],
      [{ id: 'mid', anchor: anchor(5, 2) }]
    );
    const wanted = ['note:top', 'list:mid', 'note:low'];
    expect([...root.querySelectorAll<HTMLElement>('[data-float]')].map((el) => el.dataset.float)).toEqual(wanted);
    expect(layer.insert().map(({ id, separate }) => [id, separate])).toEqual([['note-top', true], ['list-mid', false], ['note-low', false]]);
    for (const key of [...wanted, wanted[0]]) {
      expect(layer.key(altShiftJ())).toBe(true);
      await vi.waitFor(() => expect(focusedBox()).toBe(key));
      expect(layer.holdsFocus()).toBe(true);
    }
  });

  it('says when there is nothing to go to, and leaves other keys alone', () => {
    const { layer, said } = setUp([], []);
    expect(layer.layer()).toBeNull();
    expect(layer.key(altShiftJ())).toBe(true);
    expect(said).toEqual(['nothing here']);
    expect(layer.key(new KeyboardEvent('keydown', { key: 'j', code: 'KeyJ' }))).toBe(false);
  });

  it('shows the focused cell through everything over it, and says what that is', () => {
    const { layer, root, state, draw } = setUp([{ id: 'a', anchor: anchor(2, 1) }], [{ id: 'b', anchor: anchor(3, 1) }, { id: 'c', anchor: anchor(30, 1) }]);
    const behind = () => [...root.querySelectorAll<HTMLElement>('.ls-float-behind')].map((el) => el.dataset.float);
    state.active = { row: 3, col: 1 };
    draw();
    expect(behind()).toEqual([]);
    state.focused = true;
    draw();
    expect(behind()).toEqual(['note:a', 'list:b']);
    expect(layer.announce(state.active)).toEqual({ after: 'behind note a, behind list b' });
    expect(layer.announce({ row: 3, col: 5 })).toBeNull();
  });

  it('keeps what starts in the frozen cells apart from what scrolls below them', () => {
    const { root } = setUp([{ id: 'a', anchor: anchor(0, 0) }], [{ id: 'b', anchor: anchor(0, 4) }, { id: 'c', anchor: anchor(9, 4) }], { rows: 2, cols: 1 });
    expect([...root.querySelectorAll('.ls-floats')].map((pane) => [pane.classList.contains('ls-floats-frozen'), pane.className.match(/ls-(note|list)s/)![1]])).toEqual([
      [true, 'note'],
      [true, 'list'],
      [false, 'list'],
    ]);
  });

  it('moves and sizes with the arrow keys within the limits of its kind, and gives the focus back to the button', async () => {
    const { layer, root, said, state } = setUp([], [{ id: 'b', anchor: anchor(3, 1) }]);
    await settle();
    const press = (key: string) => root.querySelector('.ls-float')!.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
    layer.startKeys('list', 'b', 'move');
    await settle();
    expect(document.activeElement!.getAttribute('role')).toBe('application');
    press('ArrowRight');
    press('ArrowDown');
    press('Enter');
    expect(state.lists[0].anchor).toEqual(anchor(4, 2));
    expect(document.activeElement!.className).toBe('move');
    expect(said).toEqual(['movedTo C4', 'movedTo C5', 'movedKept C5']);
    layer.startKeys('list', 'b', 'size');
    for (let i = 0; i < 20; i++) press('ArrowUp');
    press('Enter');
    expect(state.lists[0].anchor).toEqual(anchor(4, 2, { height: 30 }));
    layer.startKeys('list', 'b', 'size');
    press('ArrowRight');
    press('Escape');
    expect(said[said.length - 1]).toBe('cancelled');
    expect(state.lists[0].anchor.width).toBe(150);
    state.locked = true;
    layer.startKeys('list', 'b', 'size');
    expect(root.querySelector('.ls-float-mode')).toBeNull();
  });

  it('gives the focus to the cells when what it was in is gone', async () => {
    const { layer, host, state, draw } = setUp([{ id: 'a', anchor: anchor(1, 1) }], [{ id: 'b', anchor: anchor(5, 1) }]);
    layer.focus('note', 'a');
    await settle();
    expect(focusedBox()).toBe('note:a');
    state.notes = [];
    draw();
    expect(host.focusCells).toHaveBeenCalled();
    expect(layer.holdsFocus()).toBe(false);
  });

  it('finds a free place under what is there already, whatever kind it is', () => {
    const { layer } = setUp([{ id: 'a', anchor: anchor(1, 1) }], [{ id: 'b', anchor: anchor(4, 1) }]);
    expect(layer.freePlace(anchor(1, 5))).toEqual(anchor(1, 5));
    expect(layer.freePlace(anchor(1, 1))).toEqual(anchor(7, 1));
  });
});
