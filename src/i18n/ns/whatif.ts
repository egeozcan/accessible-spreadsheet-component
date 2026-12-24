import type { Message } from '../messages.js';

/**
 * What-if analysis: goal seek, data tables (`=TABLE(…)`) and scenarios.
 * `{ref}`, `{cell}` and `{changing}` are cell or range references,
 * `{value}` and `{x}` values as cells show them, `{name}` a scenario's name.
 */
export interface WhatIfStrings {
  // ─── Menu ───
  /** Name of the menu with the three below */
  menu: Message;
  goalSeek: Message;
  dataTable: Message;
  scenarios: Message;

  // ─── Shared by the dialogs ───
  /** A field that takes one cell */
  badCell: Message;
  /** Of a cell that has to be on the sheet shown */
  otherSheet: Message;
  notChanged: Message;
  /** The user's checks (locked cell, validation, the host) refused a value */
  refused: Message;
  changedMeanwhile: Message;
  tooSlow: Message;
  cancel: Message;
  close: Message;
  back: Message;

  // ─── Goal seek ───
  goalTitle: Message;
  goalCell: Message;
  goalCellHint: Message;
  goalValue: Message;
  goalValueHint: Message;
  goalChanging: Message;
  goalChangingHint: Message;
  goalFind: Message;
  goalStop: Message;
  goalKeep: Message;
  /** For a result that is not the goal */
  goalKeepClosest: Message;
  goalSearching: Message;
  goalStep: Message;
  goalStopped: Message;
  goalFound: Message;
  goalClosest: Message;
  goalNoNumber: Message;
  goalNoEffect: Message;
  goalKept: Message;
  goalReadOnly: Message;
  badGoal: Message;
  noFormula: Message;
  changingFormula: Message;
  changingText: Message;

  // ─── Data tables ───
  tableTitle: Message;
  tableEditTitle: Message;
  tableIntro: Message;
  tableRange: Message;
  tableRangeHint: Message;
  tableRow: Message;
  tableRowHint: Message;
  tableCol: Message;
  tableColHint: Message;
  tableCreate: Message;
  tableSave: Message;
  tableCreated: Message;
  tableChanged: Message;
  tableRemoved: Message;
  tableMenuLabel: Message;
  tableChange: Message;
  tableRemove: Message;
  badRange: Message;
  tableTooSmall: Message;
  tableNoInput: Message;
  tableInputSheet: Message;
  tableInputInside: Message;
  /** Two inputs: the formula is in one cell, the corner */
  tableNoCorner: Message;
  tableNoFormulasAbove: Message;
  tableNoFormulasLeft: Message;
  tableNoRowValues: Message;
  tableNoColValues: Message;
  tableOccupied: Message;
  /** Said on entering the results and on leaving them */
  tableEntered: Message;
  tableLeft: Message;
  /** An input and what is put into it for a result */
  tableInput: Message;
  /** Which formula a result is of, where there are several */
  tableResultOf: Message;

  // ─── Scenarios ───
  scenariosTitle: Message;
  scenarioList: Message;
  noScenarios: Message;
  /** What a scenario does, below the list: `{cells}` is `B2 = 5%, B3 = 10` */
  scenarioCells: Message;
  scenarioCell: Message;
  /** A cell with a defined name, or without content */
  namedCell: Message;
  blank: Message;
  scenarioShow: Message;
  scenarioAdd: Message;
  scenarioEdit: Message;
  scenarioDelete: Message;
  scenarioSummarize: Message;
  scenarioAddTitle: Message;
  scenarioEditTitle: Message;
  scenarioName: Message;
  scenarioComment: Message;
  scenarioChanging: Message;
  scenarioChangingHint: Message;
  scenarioValues: Message;
  scenarioValuesHint: Message;
  scenarioSave: Message;
  scenarioSaved: Message;
  scenarioAdded: Message;
  scenarioDeleted: Message;
  scenarioShown: Message;
  scenarioShownAlready: Message;
  scenarioLocked: Message;
  scenarioNameEmpty: Message;
  scenarioNameTooLong: Message;
  scenarioNameTaken: Message;
  scenarioBadCells: Message;
  scenarioTooManyCells: Message;
  scenarioTooMany: Message;
  scenarioGone: Message;
  /** What undo and redo name */
  scenarioNamed: Message;
  scenarioUnnamed: Message;

  // ─── Scenario summary ───
  summaryTitle: Message;
  summaryResults: Message;
  summaryResultsHint: Message;
  summaryCreate: Message;
  summaryTooMany: Message;
  summaryNoSheet: Message;
  summaryDone: Message;
  /** Name of the new sheet: at most 31 characters, none of `:\/?*[]` */
  summarySheet: Message;
  summaryHeading: Message;
  summaryCurrent: Message;
  summaryComment: Message;
  summaryChangingCells: Message;
  summaryResultCells: Message;
}

export const whatifEn: WhatIfStrings = {
  menu: 'What-if analysis',
  goalSeek: 'Goal seek…',
  dataTable: 'Data table…',
  scenarios: 'Scenarios…',

  badCell: 'Type one cell, like C9 or Sheet2!C9, or the name of one',
  otherSheet: '{ref} is on another sheet. Choose a cell of this one',
  notChanged: 'Nothing was changed',
  refused: '{ref} was not changed: it is locked, or the value is not allowed there',
  changedMeanwhile: 'The workbook changed in the meantime. Search again',
  tooSlow: 'This workbook takes too long to calculate for a search',
  cancel: 'Cancel',
  close: 'Close',
  back: 'Back to the scenarios',

  goalTitle: 'Goal seek',
  goalCell: 'Set cell',
  goalCellHint: 'A cell with a formula, like C9',
  goalValue: 'To value',
  goalValueHint: 'The number the formula should give',
  goalChanging: 'By changing cell',
  goalChangingHint: 'A cell with a number that the formula depends on, like B4',
  goalFind: 'Find',
  goalStop: 'Stop',
  goalKeep: 'Keep it',
  goalKeepClosest: 'Keep the closest',
  goalSearching: 'Searching',
  goalStep: 'Step {step} of at most {max}',
  goalStopped: 'Search stopped',
  goalFound: 'Found: {changing} = {x} gives {cell} = {value}',
  goalClosest: 'No solution found. The closest is {changing} = {x}, which gives {cell} = {value}',
  goalNoNumber: 'No solution found: {cell} gives no number for any value of {changing} that was tried',
  goalNoEffect: 'No solution found: {cell} is {value} whatever {changing} is',
  goalKept: '{ref} is now {x}',
  goalReadOnly: 'This sheet is read-only, so the result can’t be kept',
  badGoal: 'Type a number, like 0 or 1250',
  noFormula: '{ref} has no formula. Choose a cell whose formula depends on the changing cell',
  changingFormula: '{ref} is computed by a formula. Choose a cell with a number that was typed in',
  changingText: '{ref} does not hold a number. Choose a cell with a number, or an empty one',

  tableTitle: 'Create data table',
  tableEditTitle: 'Change data table',
  tableIntro: 'Shows what formulas give for a list of values. Put the values in a row, in a column, or both, and the formula where they meet. With values in a column only, the formulas go in the row above; with values in a row only, in the column to the left.',
  tableRange: 'Cells',
  tableRangeHint: 'The values, the formulas and the empty cells for the results, like D2:G8',
  tableRow: 'Cell for the values in the first row',
  tableRowHint: 'Each value above the results is put into it, like B2. Leave empty if there are none',
  tableCol: 'Cell for the values in the first column',
  tableColHint: 'Each value to the left of the results is put into it, like B3. Leave empty if there are none',
  tableCreate: 'Create',
  tableSave: 'Save',
  tableCreated: 'Data table created, results in {ref}',
  tableChanged: 'Data table changed, results in {ref}',
  tableRemoved: 'Data table removed',
  tableMenuLabel: 'Data table',
  tableChange: 'Change data table…',
  tableRemove: 'Remove data table',
  badRange: 'Type a range of cells of this sheet, like D2:G8',
  tableTooSmall: 'It needs at least two rows and two columns: the values, the formula, and room for the results',
  tableNoInput: 'Fill in at least one of the two cells the values are put into',
  tableInputSheet: '{ref} is on another sheet. The values can only be put into a cell of the data table’s own sheet',
  tableInputInside: '{ref} is part of the data table. Choose the cell outside it that the formula uses',
  tableNoCorner: 'With values in the first row and the first column, the formula belongs in {ref}, which is empty',
  tableNoFormulasAbove: 'With values in the first column only, the formulas belong above the results, in {ref}, which is empty',
  tableNoFormulasLeft: 'With values in the first row only, the formulas belong to the left of the results, in {ref}, which is empty',
  tableNoRowValues: 'There are no values for this cell in {ref}',
  tableNoColValues: 'There are no values for this cell in {ref}',
  tableOccupied: '{ref} is in the way of the results: it is not empty',
  tableEntered: 'Data table',
  tableLeft: 'Left data table',
  tableInput: '{ref} = {value}',
  tableResultOf: 'result of {ref}',

  scenariosTitle: 'Scenarios of {sheet}',
  scenarioList: 'Scenarios',
  noScenarios: 'This sheet has no scenarios yet. A scenario is a named set of values for some cells, such as a best and a worst case.',
  scenarioCells: 'Sets {cells}',
  scenarioCell: '{ref} = {value}',
  namedCell: '{name} ({ref})',
  blank: 'blank',
  scenarioShow: 'Show',
  scenarioAdd: 'Add…',
  scenarioEdit: 'Edit…',
  scenarioDelete: 'Delete',
  scenarioSummarize: 'Summary…',
  scenarioAddTitle: 'Add scenario',
  scenarioEditTitle: 'Edit scenario: {name}',
  scenarioName: 'Name',
  scenarioComment: 'Comment',
  scenarioChanging: 'Changing cells',
  scenarioChangingHint: 'Cells of this sheet, at most {max}, like B2:B4, D1',
  scenarioValues: 'Values',
  scenarioValuesHint: 'What each cell holds in this scenario',
  scenarioSave: 'Save',
  scenarioSaved: 'Scenario {name} saved',
  scenarioAdded: 'Scenario {name} added',
  scenarioDeleted: 'Scenario {name} deleted',
  scenarioShown: { one: 'Scenario {name} shown, {count} cell changed', other: 'Scenario {name} shown, {count} cells changed' },
  scenarioShownAlready: 'The cells have the values of {name} already',
  scenarioLocked: 'Scenario {name} was not shown: a cell is locked, or a value is not allowed there',
  scenarioNameEmpty: 'Type a name for the scenario',
  scenarioNameTooLong: 'The name can have at most {max} characters',
  scenarioNameTaken: 'This sheet already has a scenario named {name}',
  scenarioBadCells: 'Type cells of this sheet, like B2:B4, D1',
  scenarioTooManyCells: 'A scenario can set at most {max} cells',
  scenarioTooMany: 'This sheet has as many scenarios as it can have',
  scenarioGone: 'This scenario was deleted in the meantime',
  scenarioNamed: 'scenario {name}',
  scenarioUnnamed: 'scenario',

  summaryTitle: 'Scenario summary',
  summaryResults: 'Result cells',
  summaryResultsHint: 'Cells of this sheet to compare, like C9, F2:F4. Leave empty for the changing cells only',
  summaryCreate: 'Create on a new sheet',
  summaryTooMany: 'A summary can compare at most {max} result cells',
  summaryNoSheet: 'The summary was not made: no sheet can be added to this workbook now',
  summaryDone: { one: 'Summary of {count} scenario on the sheet {sheet}', other: 'Summary of {count} scenarios on the sheet {sheet}' },
  summarySheet: 'Scenario summary',
  summaryHeading: 'Scenario summary',
  summaryCurrent: 'Current values',
  summaryComment: 'Comment',
  summaryChangingCells: 'Changing cells',
  summaryResultCells: 'Result cells',
};

export const whatifTr: WhatIfStrings = {
  menu: 'Durum çözümlemesi',
  goalSeek: 'Hedef ara…',
  dataTable: 'Veri tablosu…',
  scenarios: 'Senaryolar…',

  badCell: 'C9 ya da Sheet2!C9 gibi tek bir hücre ya da bir hücrenin adını yazın',
  otherSheet: '{ref} başka bir sayfada. Bu sayfadan bir hücre seçin',
  notChanged: 'Hiçbir şey değiştirilmedi',
  refused: '{ref} değiştirilmedi: kilitli ya da bu değere orada izin verilmiyor',
  changedMeanwhile: 'Çalışma kitabı bu arada değişti. Yeniden arayın',
  tooSlow: 'Bu çalışma kitabının hesaplanması bir arama için fazla uzun sürüyor',
  cancel: 'İptal',
  close: 'Kapat',
  back: 'Senaryolara dön',

  goalTitle: 'Hedef ara',
  goalCell: 'Ayarlanacak hücre',
  goalCellHint: 'Formülü olan bir hücre, örneğin C9',
  goalValue: 'Hedef değer',
  goalValueHint: 'Formülün vermesi gereken sayı',
  goalChanging: 'Değişecek hücre',
  goalChangingHint: 'Formülün bağlı olduğu, sayı içeren bir hücre, örneğin B4',
  goalFind: 'Bul',
  goalStop: 'Durdur',
  goalKeep: 'Sonucu kullan',
  goalKeepClosest: 'En yakınını kullan',
  goalSearching: 'Aranıyor',
  goalStep: 'Adım {step}, en çok {max}',
  goalStopped: 'Arama durduruldu',
  goalFound: 'Bulundu: {changing} = {x} olunca {cell} = {value}',
  goalClosest: 'Çözüm bulunamadı. En yakını {changing} = {x}; o zaman {cell} = {value}',
  goalNoNumber: 'Çözüm bulunamadı: denenen hiçbir {changing} değeri için {cell} bir sayı vermiyor',
  goalNoEffect: 'Çözüm bulunamadı: {changing} ne olursa olsun {cell} = {value}',
  goalKept: '{ref} artık {x}',
  goalReadOnly: 'Bu sayfa salt okunur, bu yüzden sonuç kullanılamaz',
  badGoal: '0 ya da 1250 gibi bir sayı yazın',
  noFormula: '{ref} hücresinde formül yok. Formülü değişecek hücreye bağlı olan bir hücre seçin',
  changingFormula: '{ref} bir formülle hesaplanıyor. Elle yazılmış bir sayı içeren bir hücre seçin',
  changingText: '{ref} bir sayı içermiyor. Sayı içeren ya da boş bir hücre seçin',

  tableTitle: 'Veri tablosu oluştur',
  tableEditTitle: 'Veri tablosunu değiştir',
  tableIntro: 'Formüllerin bir değer listesi için ne verdiğini gösterir. Değerleri bir satıra, bir sütuna ya da ikisine, formülü de kesiştikleri yere yazın. Yalnızca sütunda değer varsa formüller üstteki satıra, yalnızca satırda değer varsa soldaki sütuna yazılır.',
  tableRange: 'Hücreler',
  tableRangeHint: 'Değerler, formüller ve sonuçlar için boş hücreler, örneğin D2:G8',
  tableRow: 'İlk satırdaki değerlerin konacağı hücre',
  tableRowHint: 'Sonuçların üstündeki her değer buna konur, örneğin B2. Yoksa boş bırakın',
  tableCol: 'İlk sütundaki değerlerin konacağı hücre',
  tableColHint: 'Sonuçların solundaki her değer buna konur, örneğin B3. Yoksa boş bırakın',
  tableCreate: 'Oluştur',
  tableSave: 'Kaydet',
  tableCreated: 'Veri tablosu oluşturuldu, sonuçlar {ref} içinde',
  tableChanged: 'Veri tablosu değişti, sonuçlar {ref} içinde',
  tableRemoved: 'Veri tablosu kaldırıldı',
  tableMenuLabel: 'Veri tablosu',
  tableChange: 'Veri tablosunu değiştir…',
  tableRemove: 'Veri tablosunu kaldır',
  badRange: 'Bu sayfadan D2:G8 gibi bir hücre aralığı yazın',
  tableTooSmall: 'En az iki satır ve iki sütun gerekir: değerler, formül ve sonuçlar için yer',
  tableNoInput: 'Değerlerin konacağı iki hücreden en az birini doldurun',
  tableInputSheet: '{ref} başka bir sayfada. Değerler yalnızca veri tablosunun kendi sayfasındaki bir hücreye konabilir',
  tableInputInside: '{ref} veri tablosunun içinde. Formülün kullandığı, tablonun dışındaki hücreyi seçin',
  tableNoCorner: 'Hem ilk satırda hem ilk sütunda değer varsa formülün yeri {ref} hücresidir; orası boş',
  tableNoFormulasAbove: 'Yalnızca ilk sütunda değer varsa formüllerin yeri sonuçların üstü, {ref}; orası boş',
  tableNoFormulasLeft: 'Yalnızca ilk satırda değer varsa formüllerin yeri sonuçların solu, {ref}; orası boş',
  tableNoRowValues: 'Bu hücre için {ref} içinde değer yok',
  tableNoColValues: 'Bu hücre için {ref} içinde değer yok',
  tableOccupied: '{ref} sonuçlara engel oluyor: boş değil',
  tableEntered: 'Veri tablosu',
  tableLeft: 'Veri tablosundan çıkıldı',
  tableInput: '{ref} = {value}',
  tableResultOf: '{ref} sonucu',

  scenariosTitle: 'Senaryolar: {sheet}',
  scenarioList: 'Senaryolar',
  noScenarios: 'Bu sayfada henüz senaryo yok. Senaryo, bazı hücreler için adlandırılmış bir değer kümesidir; örneğin en iyi ve en kötü durum.',
  scenarioCells: 'Ayarladıkları: {cells}',
  scenarioCell: '{ref} = {value}',
  namedCell: '{name} ({ref})',
  blank: 'boş',
  scenarioShow: 'Göster',
  scenarioAdd: 'Ekle…',
  scenarioEdit: 'Düzenle…',
  scenarioDelete: 'Sil',
  scenarioSummarize: 'Özet…',
  scenarioAddTitle: 'Senaryo ekle',
  scenarioEditTitle: 'Senaryoyu düzenle: {name}',
  scenarioName: 'Ad',
  scenarioComment: 'Açıklama',
  scenarioChanging: 'Değişen hücreler',
  scenarioChangingHint: 'Bu sayfanın hücreleri, en çok {max}, örneğin B2:B4, D1',
  scenarioValues: 'Değerler',
  scenarioValuesHint: 'Bu senaryoda her hücrede ne olduğu',
  scenarioSave: 'Kaydet',
  scenarioSaved: '{name} senaryosu kaydedildi',
  scenarioAdded: '{name} senaryosu eklendi',
  scenarioDeleted: '{name} senaryosu silindi',
  scenarioShown: { one: '{name} senaryosu gösteriliyor, {count} hücre değişti', other: '{name} senaryosu gösteriliyor, {count} hücre değişti' },
  scenarioShownAlready: 'Hücrelerde zaten {name} senaryosunun değerleri var',
  scenarioLocked: '{name} senaryosu gösterilmedi: bir hücre kilitli ya da bir değere orada izin verilmiyor',
  scenarioNameEmpty: 'Senaryo için bir ad yazın',
  scenarioNameTooLong: 'Ad en çok {max} karakter olabilir',
  scenarioNameTaken: 'Bu sayfada zaten {name} adlı bir senaryo var',
  scenarioBadCells: 'Bu sayfanın hücrelerini yazın, örneğin B2:B4, D1',
  scenarioTooManyCells: 'Bir senaryo en çok {max} hücre ayarlayabilir',
  scenarioTooMany: 'Bu sayfada olabilecek en çok sayıda senaryo var',
  scenarioGone: 'Bu senaryo bu arada silindi',
  scenarioNamed: '{name} senaryosu',
  scenarioUnnamed: 'senaryo',

  summaryTitle: 'Senaryo özeti',
  summaryResults: 'Sonuç hücreleri',
  summaryResultsHint: 'Karşılaştırılacak hücreler, örneğin C9, F2:F4. Yalnızca değişen hücreler için boş bırakın',
  summaryCreate: 'Yeni sayfada oluştur',
  summaryTooMany: 'Bir özet en çok {max} sonuç hücresini karşılaştırabilir',
  summaryNoSheet: 'Özet oluşturulmadı: bu çalışma kitabına şu anda sayfa eklenemiyor',
  summaryDone: { one: '{sheet} sayfasında {count} senaryonun özeti', other: '{sheet} sayfasında {count} senaryonun özeti' },
  summarySheet: 'Senaryo özeti',
  summaryHeading: 'Senaryo özeti',
  summaryCurrent: 'Şimdiki değerler',
  summaryComment: 'Açıklama',
  summaryChangingCells: 'Değişen hücreler',
  summaryResultCells: 'Sonuç hücreleri',
};
