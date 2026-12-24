import type { Message } from '../messages.js';

/** Merged cells. `{from}` and `{to}` are their first and last cell. */
export interface MergesStrings {
  // ─── Commands ───
  center: Message;
  cells: Message;
  across: Message;
  unmerge: Message;
  /** Unmerge, where merged cells hide values */
  unmergeToShow: Message;

  // ─── What a merged cell is ───
  merged: Message;
  /** Values of cells it covers, which nobody sees */
  hides: Message;

  // ─── The question before values are lost ───
  title: Message;
  lost: Message;
  lostAcross: Message;
  confirm: Message;
  cancel: Message;

  // ─── Outcomes ───
  done: Message;
  doneAcross: Message;
  unmerged: Message;
  cancelled: Message;
  /** What an undone or redone change was about */
  name: Message;

  // ─── Why not ───
  single: Message;
  table: Message;
  tooMany: Message;
  outside: Message;
  none: Message;
  partBlocked: Message;
  sortBlocked: Message;
  spillBlocked: Message;

  // ─── Pasted and filled cells that stay unmerged ───
  notMergedLocked: Message;
  notMergedLockedMany: Message;
  notMergedProtected: Message;
  /** The page kept them out */
  notPasted: Message;
}

export const mergesEn: MergesStrings = {
  center: 'Merge & center',
  cells: 'Merge cells',
  across: 'Merge across',
  unmerge: 'Unmerge cells',
  unmergeToShow: 'Unmerge to show',

  merged: 'merged {from} to {to}',
  hides: { one: 'hides {count} value', other: 'hides {count} values' },

  title: 'Merge these cells?',
  lost: {
    one: 'Merged cells have one value: the first one is kept. {count} other value will be cleared.',
    other: 'Merged cells have one value: the first one is kept. {count} other values will be cleared.',
  },
  lostAcross: {
    one: 'Merged cells have one value: the first one of each row is kept. {count} other value will be cleared.',
    other: 'Merged cells have one value: the first one of each row is kept. {count} other values will be cleared.',
  },
  confirm: 'Merge',
  cancel: 'Cancel',

  done: 'Merged {from} to {to}',
  doneAcross: { one: 'Merged the cells of {count} row', other: 'Merged the cells of {count} rows' },
  unmerged: { one: 'Unmerged {count} merged cell', other: 'Unmerged {count} merged cells' },
  cancelled: 'The cells were not changed',
  name: 'merged cells',

  single: 'Select more than one cell to merge',
  table: 'The table {name} is here. It can’t contain merged cells',
  tooMany: 'The sheet can’t have that many merged cells',
  outside: 'These cells are not on the sheet',
  none: 'There are no merged cells here',
  partBlocked: 'This would change a part of merged cells: {from} to {to}. Unmerge them first',
  sortBlocked: 'Can’t sort: {from} to {to} are merged. Unmerge them first, or merge the cells of every row alike',
  spillBlocked: 'the result is blocked by merged cells',

  notMergedLocked: '{from} to {to} were not merged: there are locked cells',
  notMergedLockedMany: { one: '{count} range was not merged: there are locked cells', other: '{count} ranges were not merged: there are locked cells' },
  notMergedProtected: 'The cells were not merged: {sheet} is protected',
  notPasted: 'The cells were not merged',
};

export const mergesTr: MergesStrings = {
  center: 'Birleştir ve ortala',
  cells: 'Hücreleri birleştir',
  across: 'Satır satır birleştir',
  unmerge: 'Hücreleri ayır',
  unmergeToShow: 'Göstermek için ayır',

  merged: 'birleştirilmiş, {from} ile {to} arası',
  hides: '{count} değer gizliyor',

  title: 'Bu hücreler birleştirilsin mi?',
  lost: 'Birleştirilmiş hücrelerin tek değeri olur: ilki kalır. Diğer {count} değer silinecek.',
  lostAcross: 'Birleştirilmiş hücrelerin tek değeri olur: her satırın ilk değeri kalır. Diğer {count} değer silinecek.',
  confirm: 'Birleştir',
  cancel: 'İptal',

  done: '{from} ile {to} arası birleştirildi',
  doneAcross: '{count} satırın hücreleri birleştirildi',
  unmerged: '{count} birleştirilmiş hücre ayrıldı',
  cancelled: 'Hücreler değiştirilmedi',
  name: 'birleştirilmiş hücreler',

  single: 'Birleştirmek için birden fazla hücre seçin',
  table: 'Burada {name} tablosu var. Tabloda birleştirilmiş hücre olamaz',
  tooMany: 'Sayfada bu kadar çok birleştirilmiş hücre olamaz',
  outside: 'Bu hücreler sayfada yok',
  none: 'Burada birleştirilmiş hücre yok',
  partBlocked: 'Bu işlem birleştirilmiş hücrelerin bir bölümünü değiştirir: {from} ile {to} arası. Önce onları ayırın',
  sortBlocked: 'Sıralanamıyor: {from} ile {to} arası birleştirilmiş. Önce onları ayırın veya her satırın hücrelerini aynı şekilde birleştirin',
  spillBlocked: 'sonucu birleştirilmiş hücreler engelliyor',

  notMergedLocked: '{from} ile {to} arası birleştirilmedi: kilitli hücreler var',
  notMergedLockedMany: '{count} aralık birleştirilmedi: kilitli hücreler var',
  notMergedProtected: 'Hücreler birleştirilmedi: {sheet} korumalı',
  notPasted: 'Hücreler birleştirilmedi',
};
