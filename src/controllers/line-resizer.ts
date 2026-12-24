/** Dragging the edge of a header to resize its row or column, and double-clicking it to fit its content. */
import { type Axis, lineSize } from '../lines/commands.js';

export interface ResizeHost {
  /** Commits an edit; false when nothing can be resized now */
  ready(): boolean;
  size(axis: Axis, line: number): number;
  /** The lines whose size follows the pointer when the edge of one is dragged */
  linesWith(axis: Axis, line: number): readonly number[];
  preview(axis: Axis, preview: { lines: readonly number[]; size: number } | null): void;
  /** Give the lines a size, or null to fit them to their content */
  resize(axis: Axis, line: number, size: number | null): void;
  /** Tells the grid of a gesture, which it can cancel */
  follow(controller: AbortController, cancel: () => void): void;
}

/** Its handlers go on elements with `data-resize-row` or `data-resize-col`. */
export class LineResizer {
  constructor(private readonly _host: ResizeHost) {}

  private _lineOf(e: Event): { axis: Axis; line: number } {
    const { resizeRow, resizeCol } = (e.currentTarget as HTMLElement).dataset;
    return resizeRow === undefined ? { axis: 'col', line: Number(resizeCol) } : { axis: 'row', line: Number(resizeRow) };
  }

  /** The size follows the pointer until it is let go; Escape gives the old one back. */
  readonly start = (e: PointerEvent): void => {
    if (e.button !== 0) return;
    // Not a selection of the header it is on
    e.preventDefault();
    e.stopPropagation();
    const { axis, line } = this._lineOf(e);
    const host = this._host;
    if (!host.ready()) return;

    const at = (ev: PointerEvent) => (axis === 'row' ? ev.clientY : ev.clientX);
    const lines = host.linesWith(axis, line);
    const start = at(e);
    const before = host.size(axis, line);
    let size: number | null = null;
    const controller = new AbortController();
    const { signal } = controller;
    const finish = (commit: boolean) => {
      controller.abort();
      host.preview(axis, null);
      if (commit && size !== null) host.resize(axis, line, size);
    };
    const cancel = () => finish(false);
    host.follow(controller, cancel);
    document.addEventListener(
      'pointermove',
      (ev) => {
        size = lineSize(axis, before + at(ev) - start);
        host.preview(axis, { lines, size });
      },
      { signal }
    );
    document.addEventListener('pointerup', () => finish(true), { signal });
    document.addEventListener('pointercancel', cancel, { signal });
    window.addEventListener('blur', cancel, { signal });
    document.addEventListener(
      'keydown',
      (ev) => {
        if (ev.key !== 'Escape') return;
        ev.preventDefault();
        ev.stopPropagation();
        cancel();
      },
      { signal, capture: true }
    );
  };

  readonly fit = (e: MouseEvent): void => {
    e.preventDefault();
    e.stopPropagation();
    const { axis, line } = this._lineOf(e);
    if (this._host.ready()) this._host.resize(axis, line, null);
  };
}
