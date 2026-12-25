import type { Message } from '../messages.js';

/**
 * Messages about co-editors' changes and about the user's own changes in a
 * shared workbook: what the polite region for remote changes says
 * (`applyRemote()`), why an undo did nothing, and what became of a change
 * the server refused. `{who}` is a co-editor's name (or `someone`), `{ref}`
 * and `{range}` cell references, `{sheet}`, `{old}`, `{name}` and `{next}`
 * sheet names; `{first}`, `{last}` and `{at}` row numbers or column letters.
 */
export interface CollabStrings {
  /** `{who}` when the host did not say who made a change */
  someone: Message;

  // ─── Co-editors' changes (the polite region for them) ───
  /** The active cell was written by a co-editor whose name is not known */
  cellChanged: Message;
  /** The active cell was written by `{who}` */
  cellChangedBy: Message;
  sheetRenamed: Message;
  sorted: Message;
  deletedRow: Message;
  deletedRows: Message;
  deletedColumn: Message;
  deletedColumns: Message;
  /** Plural on `count` */
  insertedRowsAbove: Message;
  insertedRowsBelow: Message;
  insertedColumnsLeft: Message;
  insertedColumnsRight: Message;
  /** The sheet the user was editing on was deleted */
  sheetDeleted: Message;
  /** The sheet shown was deleted: `{next}` is shown instead */
  shownSheetDeleted: Message;
  /** Said assertively: `{reason}` is one of the sentences above */
  editCancelled: Message;
  /** The same for a new name that was being typed for a sheet */
  renameCancelled: Message;
  /** What becomes of the keys typed after that; `{message}` is what ended the edit */
  keysIgnored: Message;
  /** Why an edit ended (`editCancelled`): the whole workbook was replaced */
  workbookReloaded: Message;
  /** A dialog, menu or popup closed because its cells were deleted (`reason`: "Ana deleted row 5") */
  dialogClosed: Message;
  /** `reason` when what a popup showed was taken away: a table with its filter, the values of a cell */
  contentGone: Message;

  // ─── Undo and redo while others edit ───
  /** Undo found every cell of the change changed since by `{who}` */
  nothingUndoneBy: Message;
  /** … by someone or something not known */
  nothingUndone: Message;
  nothingRedoneBy: Message;
  nothingRedone: Message;
  /** Part was undone: plural on `count`, the cells left as `{who}` made them */
  partlyUndoneBy: Message;
  partlyUndone: Message;
  partlyRedoneBy: Message;
  partlyRedone: Message;

  // ─── The user's own changes, in collaborative mode ───
  /** A proposal was refused and can no longer be made (`{action}` describes it) */
  proposalDiscarded: Message;
  /** A proposal the server refused for the user's rights */
  proposalDenied: Message;
  /** One whose cells were deleted, or taken apart by a sort, before its turn came (`reason`: "Ana deleted row 5") */
  proposalCellsGone: Message;
  /** `reason` when rows were sorted by the user */
  rowsSorted: Message;
  /** A proposal given up on after being refused again and again */
  proposalGivenUp: Message;
  /** One of the three messages above (`{message}`), when an undo or redo was asked for after it */
  stepsDropped: Message;
  /** The same when there was more than undo and redo after it that is not done */
  actionsDropped: Message;
  /** An undo or redo asked for while a change waits for the server's answer (`{action}`: undo or redo) */
  stepWaits: Message;
  /** Cell changes the server refused, written back: plural on `count` */
  changesRefused: Message;
  /** Changes given up on after retrying: plural on `count` */
  changesGivenUp: Message;
  /** Changes dropped when the workbook was reloaded from the server: plural on `count` */
  changesDropped: Message;
  /** What a proposal does, for the three messages above */
  actionStructure: Message;
  actionSort: Message;
  actionUndo: Message;
  actionRedo: Message;
  actionSheet: Message;
  actionNames: Message;
  actionObject: Message;
}

export const collabEn: CollabStrings = {
  someone: 'A co-editor',

  cellChanged: '{ref} changed',
  cellChangedBy: '{ref} changed by {who}',
  sheetRenamed: '{who} renamed the sheet {old} to {name}',
  sorted: '{who} sorted {range}',
  deletedRow: '{who} deleted row {first}',
  deletedRows: '{who} deleted rows {first} to {last}',
  deletedColumn: '{who} deleted column {first}',
  deletedColumns: '{who} deleted columns {first} to {last}',
  insertedRowsAbove: { one: '{who} inserted a row above row {at}', other: '{who} inserted {count} rows above row {at}' },
  insertedRowsBelow: { one: '{who} inserted a row below row {at}', other: '{who} inserted {count} rows below row {at}' },
  insertedColumnsLeft: {
    one: '{who} inserted a column left of column {at}',
    other: '{who} inserted {count} columns left of column {at}',
  },
  insertedColumnsRight: {
    one: '{who} inserted a column right of column {at}',
    other: '{who} inserted {count} columns right of column {at}',
  },
  sheetDeleted: '{who} deleted the sheet {sheet}',
  shownSheetDeleted: '{who} deleted the sheet {sheet}. {next} is shown',
  editCancelled: 'Edit of {ref} cancelled: {reason}',
  renameCancelled: 'The name {name} was not given: {reason}',
  keysIgnored: '{message}. What you type is ignored until you press an arrow key, Enter, F2 or Escape',
  workbookReloaded: 'the workbook was reloaded',
  dialogClosed: 'What was open has closed: {reason}',
  contentGone: 'what it showed is gone',

  nothingUndoneBy: 'Nothing undone: {who} changed those cells since',
  nothingUndone: 'Nothing undone: those cells changed since',
  nothingRedoneBy: 'Nothing redone: {who} changed those cells since',
  nothingRedone: 'Nothing redone: those cells changed since',
  partlyUndoneBy: {
    one: 'Undone, except {count} cell {who} changed since',
    other: 'Undone, except {count} cells {who} changed since',
  },
  partlyUndone: {
    one: 'Undone, except {count} cell that changed since',
    other: 'Undone, except {count} cells that changed since',
  },
  partlyRedoneBy: {
    one: 'Redone, except {count} cell {who} changed since',
    other: 'Redone, except {count} cells {who} changed since',
  },
  partlyRedone: {
    one: 'Redone, except {count} cell that changed since',
    other: 'Redone, except {count} cells that changed since',
  },

  proposalDiscarded: '{action}: not done, the workbook changed in a way that rules it out',
  proposalDenied: '{action}: not done, the server refused it',
  proposalCellsGone: '{action}: not done, its cells are not there any more: {reason}',
  rowsSorted: 'the rows were sorted',
  proposalGivenUp: '{action}: not done, the server could not take it in time',
  actionsDropped: '{message}. What was asked for after it was not done either',
  stepsDropped: '{message}. What was to be undone or redone after it was left as it is',
  stepWaits: '{action}: waits until the server has answered to the change before it',
  changesRefused: {
    one: 'The server refused your change to {count} cell; it is put back',
    other: 'The server refused your changes to {count} cells; they are put back',
  },
  changesGivenUp: {
    one: 'Your change to {count} cell could not be saved and is put back',
    other: 'Your changes to {count} cells could not be saved and are put back',
  },
  changesDropped: {
    one: 'The workbook was reloaded; your change to {count} cell could not be kept',
    other: 'The workbook was reloaded; your changes to {count} cells could not be kept',
  },
  actionStructure: 'Inserting or deleting rows or columns',
  actionSort: 'Sorting',
  actionUndo: 'Undo',
  actionRedo: 'Redo',
  actionSheet: 'Changing the sheets',
  actionNames: 'Changing the names',
  actionObject: 'Changing the table',
};

export const collabTr: CollabStrings = {
  someone: 'Başka bir kullanıcı',

  cellChanged: '{ref} değişti',
  cellChangedBy: '{ref}, {who} tarafından değiştirildi',
  sheetRenamed: '{who}, {old} sayfasının adını {name} olarak değiştirdi',
  sorted: '{who}, {range} aralığını sıraladı',
  deletedRow: '{who}, {first}. satırı sildi',
  deletedRows: '{who}, {first} ile {last} arasındaki satırları sildi',
  deletedColumn: '{who}, {first} sütununu sildi',
  deletedColumns: '{who}, {first} ile {last} arasındaki sütunları sildi',
  insertedRowsAbove: {
    one: '{who}, {at}. satırın üstüne bir satır ekledi',
    other: '{who}, {at}. satırın üstüne {count} satır ekledi',
  },
  insertedRowsBelow: {
    one: '{who}, {at}. satırın altına bir satır ekledi',
    other: '{who}, {at}. satırın altına {count} satır ekledi',
  },
  insertedColumnsLeft: {
    one: '{who}, {at} sütununun soluna bir sütun ekledi',
    other: '{who}, {at} sütununun soluna {count} sütun ekledi',
  },
  insertedColumnsRight: {
    one: '{who}, {at} sütununun sağına bir sütun ekledi',
    other: '{who}, {at} sütununun sağına {count} sütun ekledi',
  },
  sheetDeleted: '{who}, {sheet} sayfasını sildi',
  shownSheetDeleted: '{who}, {sheet} sayfasını sildi. Şimdi {next} sayfası gösteriliyor',
  editCancelled: '{ref} hücresindeki düzenleme iptal edildi: {reason}',
  renameCancelled: '{name} adı verilmedi: {reason}',
  keysIgnored: '{message}. Bir ok tuşuna, Enter, F2 veya Escape tuşuna basana kadar yazdıklarınız yok sayılır',
  workbookReloaded: 'çalışma kitabı yeniden yüklendi',
  dialogClosed: 'Açık olan pencere kapandı: {reason}',
  contentGone: 'gösterdiği içerik artık yok',

  nothingUndoneBy: 'Hiçbir şey geri alınmadı: {who} bu hücreleri sonradan değiştirdi',
  nothingUndone: 'Hiçbir şey geri alınmadı: bu hücreler sonradan değişti',
  nothingRedoneBy: 'Hiçbir şey yinelenmedi: {who} bu hücreleri sonradan değiştirdi',
  nothingRedone: 'Hiçbir şey yinelenmedi: bu hücreler sonradan değişti',
  partlyUndoneBy: {
    one: 'Geri alındı; yalnızca {who} tarafından sonradan değiştirilen {count} hücre olduğu gibi kaldı',
    other: 'Geri alındı; yalnızca {who} tarafından sonradan değiştirilen {count} hücre olduğu gibi kaldı',
  },
  partlyUndone: {
    one: 'Geri alındı; yalnızca sonradan değişen {count} hücre olduğu gibi kaldı',
    other: 'Geri alındı; yalnızca sonradan değişen {count} hücre olduğu gibi kaldı',
  },
  partlyRedoneBy: {
    one: 'Yinelendi; yalnızca {who} tarafından sonradan değiştirilen {count} hücre olduğu gibi kaldı',
    other: 'Yinelendi; yalnızca {who} tarafından sonradan değiştirilen {count} hücre olduğu gibi kaldı',
  },
  partlyRedone: {
    one: 'Yinelendi; yalnızca sonradan değişen {count} hücre olduğu gibi kaldı',
    other: 'Yinelendi; yalnızca sonradan değişen {count} hücre olduğu gibi kaldı',
  },

  proposalDiscarded: '{action}: yapılamadı, çalışma kitabı bu arada buna izin vermeyecek şekilde değişti',
  proposalDenied: '{action}: yapılamadı, sunucu izin vermedi',
  proposalCellsGone: '{action}: yapılamadı, hücreleri artık orada değil: {reason}',
  rowsSorted: 'satırlar sıralandı',
  proposalGivenUp: '{action}: yapılamadı, sunucu değişikliği zamanında kabul edemedi',
  actionsDropped: '{message}. Ardından istenenler de yapılmadı',
  stepsDropped: '{message}. Ardından geri alınacak veya yinelenecek değişiklikler olduğu gibi bırakıldı',
  stepWaits: '{action}: sunucu önceki değişikliğe yanıt verene kadar bekliyor',
  changesRefused: {
    one: 'Sunucu {count} hücredeki değişikliğinizi kabul etmedi; hücre eski hâline döndürüldü',
    other: 'Sunucu {count} hücredeki değişikliklerinizi kabul etmedi; hücreler eski hâline döndürüldü',
  },
  changesGivenUp: {
    one: '{count} hücredeki değişikliğiniz kaydedilemedi; hücre eski hâline döndürüldü',
    other: '{count} hücredeki değişiklikleriniz kaydedilemedi; hücreler eski hâline döndürüldü',
  },
  changesDropped: {
    one: 'Çalışma kitabı yeniden yüklendi; {count} hücredeki değişikliğiniz korunamadı',
    other: 'Çalışma kitabı yeniden yüklendi; {count} hücredeki değişiklikleriniz korunamadı',
  },
  actionStructure: 'Satır veya sütun ekleme ya da silme',
  actionSort: 'Sıralama',
  actionUndo: 'Geri alma',
  actionRedo: 'Yineleme',
  actionSheet: 'Sayfaları değiştirme',
  actionNames: 'Adları değiştirme',
  actionObject: 'Tabloyu değiştirme',
};
