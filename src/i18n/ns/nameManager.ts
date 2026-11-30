/** Messages of `<y11n-name-manager>`, the defined-names dialog. */

export interface NameManagerStrings {
  /** Heading of the list, and the dialog's accessible name */
  title: string;
  /** Shown instead of the list when there are no names */
  empty: string;
  /** Accessible name of the table of names */
  tableLabel: string;
  /** Column header and form label: the name */
  name: string;
  /** Column header and form label: the formula the name stands for */
  refersTo: string;
  /** Column header and form label: the sheet references without a sheet name point to */
  sheet: string;
  /** Column header of the row buttons */
  actions: string;
  /** Row button: select what the name refers to */
  goTo: string;
  /** Accessible name of a row's "Go to" (`{name}`: the defined name) */
  goToLabel: string;
  edit: string;
  /** `{name}`: the defined name */
  editLabel: string;
  delete: string;
  /** `{name}`: the defined name */
  deleteLabel: string;
  /** Accessible name of the delete confirmation */
  deleteDialogLabel: string;
  /** Text of the delete confirmation (`{name}`: the defined name) */
  deleteQuestion: string;
  /** Button that confirms the delete */
  deleteConfirm: string;
  /** Closes the confirmation, or leaves the form without saving */
  cancel: string;
  /** Button that opens the form for a new name */
  newName: string;
  /** Heading of the form for a new name */
  newTitle: string;
  /** Heading of the form for an existing name */
  editTitle: string;
  /**
   * Hint under "Refers to". `{range}`, `{constant}` and `{lambda}` are
   * example formulas, written in the grid's formula syntax.
   */
  refersToHint: string;
  /** Hint under "Sheet" */
  sheetHint: string;
  save: string;
  close: string;
  /** Error: the name is not a valid defined name */
  invalidName: string;
  /** Error: another name is already called that (`{name}`: the other name) */
  duplicateName: string;
  /** Error: "Refers to" is empty or not a formula */
  invalidRefersTo: string;
  /**
   * Error: "Refers to" has a `,` that is not a decimal separator in a locale
   * whose argument separator differs (`{separator}`: the argument separator)
   */
  argumentSeparator: string;
}

export const nameManagerEn: NameManagerStrings = {
  title: 'Name manager',
  empty: 'No names yet.',
  tableLabel: 'Defined names',
  name: 'Name',
  refersTo: 'Refers to',
  sheet: 'Sheet',
  actions: 'Actions',
  goTo: 'Go to',
  goToLabel: 'Go to {name}',
  edit: 'Edit',
  editLabel: 'Edit {name}',
  delete: 'Delete',
  deleteLabel: 'Delete {name}',
  deleteDialogLabel: 'Delete name',
  deleteQuestion: 'Delete the name "{name}"? Formulas that use it will show a #NAME? error.',
  deleteConfirm: 'Delete',
  cancel: 'Cancel',
  newName: 'New name',
  newTitle: 'New name',
  editTitle: 'Edit name',
  refersToHint: 'A range, a constant or a function, such as {range}, {constant} or {lambda}',
  sheetHint: 'Sheet that references without a sheet name point to',
  save: 'Save',
  close: 'Close',
  invalidName:
    'A name starts with a letter or underscore, has only letters, digits, underscores and periods, and is not a cell reference',
  duplicateName: 'There is already a name {name}',
  invalidRefersTo: 'Refers to is not a valid formula',
  argumentSeparator: 'Separate arguments with {separator}',
};

export const nameManagerTr: NameManagerStrings = {
  title: 'Ad Yöneticisi',
  empty: 'Henüz tanımlı ad yok.',
  tableLabel: 'Tanımlı adlar',
  name: 'Ad',
  refersTo: 'Başvuru yeri',
  sheet: 'Sayfa',
  actions: 'Eylemler',
  goTo: 'Git',
  goToLabel: '{name} adına git',
  edit: 'Düzenle',
  editLabel: '{name} adını düzenle',
  delete: 'Sil',
  deleteLabel: '{name} adını sil',
  deleteDialogLabel: 'Adı sil',
  deleteQuestion: '"{name}" adı silinsin mi? Bu adı kullanan formüller #NAME? hatası gösterir.',
  deleteConfirm: 'Sil',
  cancel: 'İptal',
  newName: 'Yeni ad',
  newTitle: 'Yeni ad',
  editTitle: 'Adı düzenle',
  refersToHint: 'Bir aralık, sabit değer veya işlev; örneğin {range}, {constant} ya da {lambda}',
  sheetHint: 'Sayfa adı belirtilmeyen başvuruların gösterdiği sayfa',
  save: 'Kaydet',
  close: 'Kapat',
  invalidName:
    'Ad bir harf veya alt çizgiyle başlamalı, yalnızca harf, rakam, alt çizgi ve nokta içermeli ve bir hücre başvurusu olmamalıdır',
  duplicateName: '{name} adı zaten var',
  invalidRefersTo: 'Başvuru yeri geçerli bir formül değil',
  argumentSeparator: 'Bağımsız değişkenleri {separator} ile ayırın',
};
