/**
 * Keyboard shortcuts a host can switch off (`disabledShortcuts`), because
 * the page or its readers use the keys for something else. New shortcuts of
 * the grid go here; `shortcutOf()` tells which one a key press is.
 */

interface Shortcut {
  /** As it is written in the documentation */
  keys: string;
  /** The key by its place on the keyboard (`KeyboardEvent.code`) */
  code: string;
  /** Control itself: Cmd with a digit belongs to the browser's tabs */
  ctrl?: boolean;
  alt?: boolean;
  shift?: boolean;
}

export const SHORTCUTS = {
  /** Opens the Format cells dialog */
  formatCells: { keys: 'Ctrl+1', code: 'Digit1', ctrl: true },
  /** Hides the selected rows. No key hides columns: Ctrl+0 is the browser's, for the size of the page */
  hideRows: { keys: 'Ctrl+9', code: 'Digit9', ctrl: true },
  /** Shows the hidden rows among the selected ones, or beside them */
  unhideRows: { keys: 'Ctrl+Shift+9', code: 'Digit9', ctrl: true, shift: true },
  /** Opens the comments of the active cell */
  comments: { keys: 'Shift+F2', code: 'F2', shift: true },
  /** Opens the menu of what can be done with the data */
  dataMenu: { keys: 'Alt+Shift+D', code: 'KeyD', alt: true, shift: true },
  /** While editing: starts a new line. Switched off, it commits as Enter does */
  lineBreak: { keys: 'Alt+Enter', code: 'Enter', alt: true },
} as const satisfies Record<string, Shortcut>;

/** The shortcuts that can be switched off, by id. */
export type ShortcutId = keyof typeof SHORTCUTS;

/** The shortcut of a key press, or null when it is none or is switched off. */
export function shortcutOf(e: Pick<KeyboardEvent, 'code' | 'ctrlKey' | 'altKey' | 'shiftKey' | 'metaKey'>, disabled: readonly string[]): ShortcutId | null {
  if (e.metaKey) return null;
  for (const [id, shortcut] of Object.entries(SHORTCUTS) as Array<[ShortcutId, Shortcut]>) {
    if (shortcut.code !== e.code || !!shortcut.ctrl !== e.ctrlKey || !!shortcut.alt !== e.altKey || !!shortcut.shift !== e.shiftKey) continue;
    return disabled.includes(id) ? null : id;
  }
  return null;
}

/** `disabled-shortcuts="formatCells"`: ids separated by spaces or commas. */
export const shortcutsAttribute = {
  fromAttribute: (value: string | null): string[] => (value ?? '').split(/[\s,]+/).filter(Boolean),
};
