import type { Message } from '../messages.js';

/** The menu of a cell (right click, Shift+F10, the Menu key), and why a command in it can't be used. */
export interface MenuStrings {
  /** Name of the menu: `{ref}` is the cell or the selected range */
  label: Message;
  cut: Message;
  copy: Message;
  paste: Message;
  pasteSpecial: Message;
  insertRowsAbove: Message;
  insertRowsBelow: Message;
  insertColumnsLeft: Message;
  insertColumnsRight: Message;
  deleteRows: Message;
  deleteColumns: Message;
  formatCells: Message;
  describe: Message;

  // ─── Under a command that can't be used ───
  readOnly: Message;
  sheetProtected: Message;
  cellsLocked: Message;
  everyRow: Message;
  everyColumn: Message;
}

export const menuEn: MenuStrings = {
  label: 'Commands for {ref}',
  cut: 'Cut',
  copy: 'Copy',
  paste: 'Paste',
  pasteSpecial: 'Paste special…',
  insertRowsAbove: { one: 'Insert row above', other: 'Insert {count} rows above' },
  insertRowsBelow: { one: 'Insert row below', other: 'Insert {count} rows below' },
  insertColumnsLeft: { one: 'Insert column left', other: 'Insert {count} columns left' },
  insertColumnsRight: { one: 'Insert column right', other: 'Insert {count} columns right' },
  deleteRows: { one: 'Delete row', other: 'Delete {count} rows' },
  deleteColumns: { one: 'Delete column', other: 'Delete {count} columns' },
  formatCells: 'Format cells…',
  describe: 'Describe cell',

  readOnly: 'The spreadsheet is read-only',
  sheetProtected: '{sheet} is protected',
  cellsLocked: 'The selected cells are locked',
  everyRow: 'A sheet needs at least one row',
  everyColumn: 'A sheet needs at least one column',
};

export const menuTr: MenuStrings = {
  label: '{ref} için komutlar',
  cut: 'Kes',
  copy: 'Kopyala',
  paste: 'Yapıştır',
  pasteSpecial: 'Özel yapıştır…',
  insertRowsAbove: { one: 'Üste satır ekle', other: 'Üste {count} satır ekle' },
  insertRowsBelow: { one: 'Alta satır ekle', other: 'Alta {count} satır ekle' },
  insertColumnsLeft: { one: 'Sola sütun ekle', other: 'Sola {count} sütun ekle' },
  insertColumnsRight: { one: 'Sağa sütun ekle', other: 'Sağa {count} sütun ekle' },
  deleteRows: { one: 'Satırı sil', other: '{count} satırı sil' },
  deleteColumns: { one: 'Sütunu sil', other: '{count} sütunu sil' },
  formatCells: 'Hücreleri biçimlendir…',
  describe: 'Hücreyi açıkla',

  readOnly: 'Elektronik tablo salt okunur',
  sheetProtected: '{sheet} korumalı',
  cellsLocked: 'Seçili hücreler kilitli',
  everyRow: 'Bir sayfada en az bir satır olmalı',
  everyColumn: 'Bir sayfada en az bir sütun olmalı',
};
