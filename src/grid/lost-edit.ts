/**
 * The keys of an edit that ended without the user ending it: a co-editor
 * deleted its row, or the workbook was reloaded. Whoever types looks at the
 * text and not at the grid, and the focus is on another cell by then: what
 * they go on typing would replace what is in it. So those keys go nowhere
 * until the user does something meant for the grid, and a note over the grid
 * says so as long as they do, for those who don't hear it announced.
 */
import { type TemplateResult, html, nothing } from 'lit';
import { inlineStyle } from '../directives/inline-style.js';

/** Keys that change the state of the keyboard, not the grid. */
const MODIFIERS = new Set(['Shift', 'Control', 'Alt', 'AltGraph', 'Meta', 'CapsLock', 'NumLock', 'Fn']);
/** Those that end a text: meant for the one that is lost, so that they end this too, and do no more */
const ENDS = new Set(['Enter', 'Tab', 'Escape']);
const EDITS = new Set(['Backspace', 'Delete', 'Process', 'Dead', 'Unidentified']);
/** With Ctrl, in a text: paste, cut, undo, redo, select all */
const TEXT_SHORTCUTS = new Set(['v', 'x', 'z', 'y', 'a']);
/** Someone who types on after a pause, in ms, is told again */
const PAUSE = 1500;

export class LostEdit {
  private _on = false;
  private _last = 0;
  /** What was said last while the keys go nowhere */
  private _note = '';

  /**
   * @param _ignored - A message with that the keys are ignored, and what ends that
   * @param _again - Says once more why they do nothing
   * @param _changed - The note has to be drawn, or taken away
   */
  constructor(
    private readonly _ignored: (message: string) => string,
    private readonly _again: () => void,
    private readonly _changed: () => void
  ) {}

  /** Why the edit ended, with what is typed now, if it goes nowhere. */
  said(message: string): string {
    if (!this._on) return message;
    this._note = this._ignored(message);
    this._changed();
    return this._note;
  }

  begin(): void {
    this._on = true;
    this._last = performance.now();
  }

  readonly end = (): void => {
    if (!this._on) return;
    this._on = false;
    this._note = '';
    this._changed();
  };

  /** The note over the grid. It is announced already, so screen readers don't come across it. */
  render(place: Record<string, string>): TemplateResult | typeof nothing {
    if (!this._note) return nothing;
    return html`<div class="ls-lost-note" part="lost-edit-note" aria-hidden="true" style=${inlineStyle(place)}>${this._note}</div>`;
  }

  /** The focus went somewhere else in the page: what is typed after it comes back is meant for the grid. */
  readonly left = (e: FocusEvent): void => {
    const to = e.relatedTarget as Node | null;
    if (to && !(e.currentTarget as Node).contains(to)) this.end();
  };

  /** Whether a key pressed in the grid was meant for the text that is lost; the grid does nothing with it then. */
  takes(e: KeyboardEvent): boolean {
    if (!this._on || MODIFIERS.has(e.key)) return false;
    const ctrl = e.ctrlKey || e.metaKey;
    const typed = !ctrl && !e.altKey && [...e.key].length === 1;
    const edits = EDITS.has(e.key) || e.isComposing || (ctrl && TEXT_SHORTCUTS.has(e.key.toLowerCase())) || (e.key === 'Enter' && e.altKey);
    if (!typed && !edits) this.end();
    if (!typed && !edits && !ENDS.has(e.key)) return false;
    e.preventDefault();
    e.stopPropagation();
    const now = performance.now();
    if (this._on && now - this._last > PAUSE) this._again();
    this._last = now;
    return true;
  }
}
