/** Messages of `<y11n-sheet-tabs>`: the tab list, its menu, the delete confirmation and announcements. */

export interface SheetTabsStrings {
  /** Accessible name of the tab list, when the `label` property is empty */
  tabList: string;
  /** Tooltip of a protected sheet's tab (`{name}`: the sheet) */
  protectedTitle: string;
  /** Accessible name of a protected sheet's tab (`{name}`: the sheet) */
  protectedLabel: string;
  /** Accessible name of the field that renames a sheet (`{name}`: its name before) */
  renameLabel: string;
  /** Button (accessible name and tooltip) that adds a sheet */
  addSheet: string;
  /** Button (accessible name and tooltip) that opens the menu; also the menu's name when no sheet is active */
  sheetOptions: string;
  /** Accessible name of the menu (`{name}`: the active sheet) */
  menuLabel: string;
  menuRename: string;
  menuDelete: string;
  menuMoveLeft: string;
  menuMoveRight: string;
  /** Accessible name of the delete confirmation */
  deleteLabel: string;
  /** Text of the delete confirmation (`{name}`: the sheet) */
  deleteQuestion: string;
  /** Button that confirms the delete */
  deleteConfirm: string;
  /** Button that closes the delete confirmation */
  deleteCancel: string;
  /** Announced after a move from the keyboard or the menu (`{name}`: the sheet) */
  movedLeft: string;
  movedRight: string;
  /** Announced after a drag (`{name}`: the sheet, `{position}`: 1-based, `{total}`: number of sheets) */
  movedTo: string;
  /** Announced when deleting the last sheet is asked for */
  onlySheet: string;
}

export const sheetTabsEn: SheetTabsStrings = {
  tabList: 'Sheets',
  protectedTitle: '{name} (protected)',
  protectedLabel: '{name}, protected',
  renameLabel: 'Rename sheet {name}',
  addSheet: 'Add sheet',
  sheetOptions: 'Sheet options',
  menuLabel: 'Options for {name}',
  menuRename: 'Rename',
  menuDelete: 'Delete',
  menuMoveLeft: 'Move left',
  menuMoveRight: 'Move right',
  deleteLabel: 'Delete sheet',
  deleteQuestion: 'Delete "{name}"? This cannot be undone.',
  deleteConfirm: 'Delete',
  deleteCancel: 'Cancel',
  movedLeft: 'Moved {name} left',
  movedRight: 'Moved {name} right',
  movedTo: 'Moved {name} to position {position} of {total}',
  onlySheet: 'The only sheet cannot be deleted',
};

export const sheetTabsTr: SheetTabsStrings = {
  tabList: 'Sayfalar',
  protectedTitle: '{name} (korumalı)',
  protectedLabel: '{name}, korumalı',
  renameLabel: '{name} sayfasını yeniden adlandır',
  addSheet: 'Sayfa ekle',
  sheetOptions: 'Sayfa seçenekleri',
  menuLabel: '{name} sayfası seçenekleri',
  menuRename: 'Yeniden adlandır',
  menuDelete: 'Sil',
  menuMoveLeft: 'Sola taşı',
  menuMoveRight: 'Sağa taşı',
  deleteLabel: 'Sayfayı sil',
  deleteQuestion: '"{name}" silinsin mi? Bu işlem geri alınamaz.',
  deleteConfirm: 'Sil',
  deleteCancel: 'İptal',
  movedLeft: '{name} sola taşındı',
  movedRight: '{name} sağa taşındı',
  movedTo: '{name}, {total} sayfa içinde {position}. sıraya taşındı',
  onlySheet: 'Tek sayfa silinemez',
};
