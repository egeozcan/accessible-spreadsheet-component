import type { Message } from '../messages.js';

/** Messages of the grid itself: announcements, status bar, find bar, menus, Paste Special, editor messages. */
export interface GridStrings {
  /** The editor stays open: the formula has the locale's decimal separator where an argument separator belongs */
  strayDecimalSeparator: Message;
}

export const gridEn: GridStrings = {
  strayDecimalSeparator: 'Separate arguments with {separator}',
};

export const gridTr: GridStrings = {
  strayDecimalSeparator: 'Bağımsız değişkenleri {separator} ile ayırın',
};
