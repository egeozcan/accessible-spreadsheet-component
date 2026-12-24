import type { ChartType, SheetChart } from '../../types.js';
import type { Message } from '../messages.js';

/**
 * Charts: `<y11n-chart>`, charts on a sheet, sparklines and their dialogs.
 * `{title}` is a chart's title, `{series}` a series' name, `{category}` a
 * point's label, `{value}` a number as text, `{ref}` a cell or range reference.
 */
export interface ChartsStrings {
  /** Names of the chart types */
  types: Record<ChartType, Message>;
  /** Names of the types to choose from */
  typesShort: Record<ChartType, Message>;
  /** The same, stacked */
  stackedTypes: Record<Exclude<ChartType, 'pie' | 'doughnut' | 'scatter'>, Message>;
  /** Where the legend is */
  legends: Record<SheetChart['legend'], Message>;

  // ─── The chart itself (`<y11n-chart>`) ───
  /** Name of a chart without a title */
  untitled: Message;
  /** What a screen reader calls the plot */
  roleDescription: Message;
  /** Shown and said while the plot has the focus */
  keyHint: Message;
  /** The same where points come from cells */
  keyHintGoTo: Message;
  /** A point as it is read */
  point: Message;
  /** A point of the only series */
  pointAlone: Message;
  /** `{value}` of a slice */
  pointShare: Message;
  noValue: Message;
  errorValue: Message;
  noData: Message;
  showTable: Message;
  showChart: Message;
  /** Heading of the categories in the table, when they have no name */
  category: Message;
  /** Accessible name of the scrolling table */
  tableRegion: Message;
  tablePage: Message;
  previousPage: Message;
  nextPage: Message;
  defaultSeries: Message;

  // ─── The generated description ───
  /** `{type}` is one of `types`, `{series}` and `{points}` the messages below */
  describe: Message;
  seriesCount: Message;
  seriesCountMore: Message;
  pointCount: Message;
  pointCountEach: Message;
  axesAre: Message;
  rangeIs: Message;
  /** `{point}` is a category, with the series when there are several */
  highestIs: Message;
  lowestIs: Message;
  rises: Message;
  falls: Message;
  levels: Message;
  trendUp: Message;
  trendDown: Message;
  trendFlat: Message;
  largestShares: Message;
  gapCount: Message;
  errorCount: Message;
  leftOut: Message;
  sourceError: Message;

  // ─── Charts on a sheet ───
  menuLabel: Message;
  insert: Message;
  insertSparklines: Message;
  /** Entry of the Insert menu for a chart of the sheet */
  goTo: Message;
  edit: Message;
  move: Message;
  size: Message;
  delete: Message;
  /** When a sheet with charts is shown */
  onSheet: Message;
  /** Alt+Shift+J with no chart and no slicer to go to */
  noCharts: Message;
  /** The active cell is under a chart */
  behind: Message;
  created: Message;
  changed: Message;
  deleted: Message;
  moving: Message;
  sizing: Message;
  movedTo: Message;
  sizedTo: Message;
  movedKept: Message;
  sizedKept: Message;
  /** After "Undone: " */
  named: Message;
  sparklines: Message;
  cancelled: Message;
  notChanged: Message;
  tooMany: Message;

  // ─── The chart dialog ───
  createTitle: Message;
  editTitle: Message;
  type: Message;
  stacking: Message;
  stackNone: Message;
  stackStacked: Message;
  stackPercent: Message;
  source: Message;
  sourceHint: Message;
  sourceProblem: Message;
  seriesIn: Message;
  seriesAuto: Message;
  seriesColumns: Message;
  seriesRows: Message;
  headers: Message;
  headersAuto: Message;
  headersBoth: Message;
  headersRow: Message;
  headersCol: Message;
  headersNone: Message;
  title: Message;
  alt: Message;
  altHint: Message;
  legend: Message;
  dataLabels: Message;
  axes: Message;
  axisCategory: Message;
  axisValue: Message;
  axisSecondary: Message;
  axisTitle: Message;
  axisMin: Message;
  axisMax: Message;
  axisProblem: Message;
  seriesOptions: Message;
  seriesNumber: Message;
  seriesName: Message;
  seriesType: Message;
  seriesAxis: Message;
  primary: Message;
  secondary: Message;
  color: Message;
  ownColor: Message;
  trendline: Message;
  place: Message;
  cell: Message;
  width: Message;
  height: Message;
  placeProblem: Message;
  preview: Message;
  create: Message;
  save: Message;
  cancel: Message;
  close: Message;
  remove: Message;

  // ─── Sparklines: small charts in cells ───
  /** Read with the cell */
  sparkline: Message;
  sparklineEmpty: Message;
  sparklineWinLoss: Message;
  sparklineTitle: Message;
  sparklineEditTitle: Message;
  sparklineEdit: Message;
  sparklineRemove: Message;
  sparklineRange: Message;
  sparklineSource: Message;
  sparklineSourceHint: Message;
  sparklineType: Message;
  sparklineLine: Message;
  sparklineColumn: Message;
  sparklineWinLossType: Message;
  sparklineMarkers: Message;
  sparklineSameScale: Message;
  sparklineRangeProblem: Message;
  sparklinesAdded: Message;
  sparklinesChanged: Message;
  sparklinesRemoved: Message;
  sparklinesNotChanged: Message;
}

export const chartsEn: ChartsStrings = {
  types: {
    column: 'Column chart',
    bar: 'Bar chart',
    line: 'Line chart',
    area: 'Area chart',
    pie: 'Pie chart',
    doughnut: 'Doughnut chart',
    scatter: 'Scatter chart',
    combo: 'Combo chart',
  },
  typesShort: {
    column: 'Column',
    bar: 'Bar',
    line: 'Line',
    area: 'Area',
    pie: 'Pie',
    doughnut: 'Doughnut',
    scatter: 'Scatter',
    combo: 'Combo',
  },
  stackedTypes: {
    column: 'Stacked column chart',
    bar: 'Stacked bar chart',
    line: 'Stacked line chart',
    area: 'Stacked area chart',
    combo: 'Stacked combo chart',
  },
  legends: {
    auto: 'Where it fits best',
    none: 'None',
    top: 'Above',
    right: 'At the end',
    bottom: 'Below',
  },
  untitled: 'Chart',
  roleDescription: 'interactive chart',
  keyHint: 'Arrow keys move between points, Page Up and Page Down in larger steps, H and L go to the highest and lowest, T shows the table, Escape leaves',
  keyHintGoTo: 'Arrow keys move between points, Page Up and Page Down in larger steps, H and L go to the highest and lowest, Enter goes to the cell, T shows the table, Escape leaves',
  point: '{category}, {series}: {value}, {position} of {count}',
  pointAlone: '{category}: {value}, {position} of {count}',
  pointShare: '{value}, {share}',
  noValue: 'no value',
  errorValue: 'error {error}',
  noData: 'There is nothing to draw. Choose data with numbers.',
  showTable: 'Show as table',
  showChart: 'Show as chart',
  category: 'Category',
  tableRegion: '{title}, table',
  tablePage: 'Rows {from} to {to} of {count}',
  previousPage: 'Previous rows',
  nextPage: 'Next rows',
  defaultSeries: 'Series {number}',
  describe: '{type}, {series}, {points}.',
  seriesCount: { one: '{count} series: {names}', other: '{count} series: {names}' },
  seriesCountMore: { one: '{count} series: {names} and more', other: '{count} series: {names} and more' },
  pointCount: { one: '{count} point', other: '{count} points' },
  pointCountEach: { one: '{count} point each', other: '{count} points each' },
  axesAre: 'Across: {category}. Up: {value}.',
  rangeIs: 'Values from {low} to {high}.',
  highestIs: 'Highest: {point}, {value}.',
  lowestIs: 'Lowest: {point}, {value}.',
  rises: '{series} rises from {first} to {last}.',
  falls: '{series} falls from {first} to {last}.',
  levels: '{series} starts and ends at {first}.',
  trendUp: 'The trendline of {series} goes up.',
  trendDown: 'The trendline of {series} goes down.',
  trendFlat: 'The trendline of {series} is level.',
  largestShares: 'Largest: {shares}.',
  gapCount: { one: '{count} value is missing.', other: '{count} values are missing.' },
  errorCount: { one: '{count} value is an error.', other: '{count} values are errors.' },
  leftOut: 'The data has more than a chart shows: {series} series and {points} points are left out.',
  sourceError: 'The data of the chart gives {error}. Change its data to draw it.',
  menuLabel: 'Chart',
  insert: 'Chart…',
  insertSparklines: 'Sparklines…',
  goTo: 'Go to chart: {title}',
  edit: 'Change chart',
  move: 'Move chart',
  size: 'Resize chart',
  delete: 'Delete chart',
  onSheet: { one: '{count} chart on this sheet. Alt+Shift+J goes to it.', other: '{count} charts on this sheet. Alt+Shift+J goes to the next chart.' },
  noCharts: 'There are no charts or slicers on this sheet',
  behind: 'behind the chart {title}',
  created: 'Chart {title} added at {ref}',
  changed: 'Chart {title} changed',
  deleted: 'Chart {title} deleted',
  moving: 'Moving {title}. Arrow keys move it by a cell, Enter keeps, Escape cancels',
  sizing: 'Resizing {title}. Arrow keys change its size, Enter keeps, Escape cancels',
  movedTo: 'At {ref}',
  sizedTo: '{width} by {height} pixels',
  movedKept: 'Kept at {ref}',
  sizedKept: 'Kept at {width} by {height} pixels',
  named: '{title} chart',
  sparklines: 'sparklines',
  cancelled: 'Cancelled',
  notChanged: 'The chart was not changed',
  tooMany: 'This sheet can have no more charts',
  createTitle: 'Insert chart',
  editTitle: 'Change chart',
  type: 'Type',
  stacking: 'Stacking',
  stackNone: 'Not stacked',
  stackStacked: 'Stacked',
  stackPercent: 'Stacked to 100%',
  source: 'Data',
  sourceHint: 'A range, a table, or a cell with a spilled formula, like Sheet1!A1:C9, Sales or Pivot!A1#',
  sourceProblem: 'This is not a range, a table or a formula',
  seriesIn: 'Each series is',
  seriesAuto: 'Decided from the data',
  seriesColumns: 'A column',
  seriesRows: 'A row',
  headers: 'Names in the data',
  headersAuto: 'Decided from the data',
  headersBoth: 'First row and first column',
  headersRow: 'First row',
  headersCol: 'First column',
  headersNone: 'None',
  title: 'Title',
  alt: 'Description',
  altHint: 'What the chart is there to show. Screen readers read it before the generated description.',
  legend: 'Legend',
  dataLabels: 'Show the values beside the points',
  axes: 'Axes',
  axisCategory: 'Category axis',
  axisValue: 'Value axis',
  axisSecondary: 'Secondary axis',
  axisTitle: 'Title',
  axisMin: 'Lowest value',
  axisMax: 'Highest value',
  axisProblem: 'Type numbers, the lowest below the highest, or nothing',
  seriesOptions: 'Series',
  seriesNumber: 'Series {number}: {name}',
  seriesName: 'Name',
  seriesType: 'Drawn as',
  seriesAxis: 'Axis',
  primary: 'Main',
  secondary: 'Secondary',
  color: 'Color',
  ownColor: 'Own color',
  trendline: 'Trendline',
  place: 'Position and size',
  cell: 'At cell',
  width: 'Width',
  height: 'Height',
  placeProblem: 'Type a cell of the sheet, and a size from {min} to {max}',
  preview: 'Preview',
  create: 'Insert',
  save: 'Save',
  cancel: 'Cancel',
  close: 'Close',
  remove: 'Delete',
  sparkline: 'Sparkline, {points}, from {first} to {last}, highest {high}, lowest {low}',
  sparklineEmpty: 'Sparkline without numbers',
  sparklineWinLoss: 'Sparkline, {points}: {wins} positive, {losses} negative',
  sparklineTitle: 'Insert sparklines',
  sparklineEditTitle: 'Change sparklines',
  sparklineEdit: 'Change sparklines…',
  sparklineRemove: 'Remove sparklines',
  sparklineRange: 'Cells to draw in',
  sparklineSource: 'Data for the first cell',
  sparklineSourceHint: 'Like B2:M2. The other cells take the data beside theirs, as when a formula is filled.',
  sparklineType: 'Type',
  sparklineLine: 'Line',
  sparklineColumn: 'Columns',
  sparklineWinLossType: 'Win/loss',
  sparklineMarkers: 'Mark every point',
  sparklineSameScale: 'The same scale in every cell',
  sparklineRangeProblem: 'Type a range of cells of the sheet, like N2:N9',
  sparklinesAdded: 'Sparklines added in {ref}',
  sparklinesChanged: 'Sparklines in {ref} changed',
  sparklinesRemoved: 'Sparklines in {ref} removed',
  sparklinesNotChanged: 'The sparklines were not changed',
};

export const chartsTr: ChartsStrings = {
  types: {
    column: 'Sütun grafiği',
    bar: 'Çubuk grafik',
    line: 'Çizgi grafik',
    area: 'Alan grafiği',
    pie: 'Pasta grafik',
    doughnut: 'Halka grafik',
    scatter: 'Dağılım grafiği',
    combo: 'Karma grafik',
  },
  typesShort: {
    column: 'Sütun',
    bar: 'Çubuk',
    line: 'Çizgi',
    area: 'Alan',
    pie: 'Pasta',
    doughnut: 'Halka',
    scatter: 'Dağılım',
    combo: 'Karma',
  },
  stackedTypes: {
    column: 'Yığılmış sütun grafiği',
    bar: 'Yığılmış çubuk grafik',
    line: 'Yığılmış çizgi grafik',
    area: 'Yığılmış alan grafiği',
    combo: 'Yığılmış karma grafik',
  },
  legends: {
    auto: 'En uygun yerde',
    none: 'Yok',
    top: 'Üstte',
    right: 'Sonda',
    bottom: 'Altta',
  },
  untitled: 'Grafik',
  roleDescription: 'etkileşimli grafik',
  keyHint: 'Ok tuşları noktalar arasında gezinir, Page Up ve Page Down daha büyük adımlar atar, H ve L en yüksek ve en düşüğe gider, T tabloyu gösterir, Escape çıkar',
  keyHintGoTo: 'Ok tuşları noktalar arasında gezinir, Page Up ve Page Down daha büyük adımlar atar, H ve L en yüksek ve en düşüğe gider, Enter hücreye gider, T tabloyu gösterir, Escape çıkar',
  point: '{category}, {series}: {value}, {position}/{count}',
  pointAlone: '{category}: {value}, {position}/{count}',
  pointShare: '{value}, {share}',
  noValue: 'değer yok',
  errorValue: 'hata {error}',
  noData: 'Çizilecek bir şey yok. Sayı içeren veri seçin.',
  showTable: 'Tablo olarak göster',
  showChart: 'Grafik olarak göster',
  category: 'Kategori',
  tableRegion: '{title}, tablo',
  tablePage: '{count} satırdan {from}-{to} arası',
  previousPage: 'Önceki satırlar',
  nextPage: 'Sonraki satırlar',
  defaultSeries: 'Seri {number}',
  describe: '{type}, {series}, {points}.',
  seriesCount: { one: '{count} seri: {names}', other: '{count} seri: {names}' },
  seriesCountMore: { one: '{count} seri: {names} ve diğerleri', other: '{count} seri: {names} ve diğerleri' },
  pointCount: { one: '{count} nokta', other: '{count} nokta' },
  pointCountEach: { one: 'her birinde {count} nokta', other: 'her birinde {count} nokta' },
  axesAre: 'Yatay: {category}. Dikey: {value}.',
  rangeIs: 'Değerler {low} ile {high} arasında.',
  highestIs: 'En yüksek: {point}, {value}.',
  lowestIs: 'En düşük: {point}, {value}.',
  rises: '{series}: {first} değerinden {last} değerine yükseliyor.',
  falls: '{series}: {first} değerinden {last} değerine düşüyor.',
  levels: '{series}: {first} ile başlayıp bitiyor.',
  trendUp: '{series} eğilim çizgisi yükseliyor.',
  trendDown: '{series} eğilim çizgisi düşüyor.',
  trendFlat: '{series} eğilim çizgisi yatay.',
  largestShares: 'En büyükler: {shares}.',
  gapCount: { one: '{count} değer eksik.', other: '{count} değer eksik.' },
  errorCount: { one: '{count} değer hatalı.', other: '{count} değer hatalı.' },
  leftOut: 'Veri, grafiğin gösterebileceğinden fazla: {series} seri ve {points} nokta dışarıda bırakıldı.',
  sourceError: 'Grafiğin verisi {error} veriyor. Çizmek için verisini değiştirin.',
  menuLabel: 'Grafik',
  insert: 'Grafik…',
  insertSparklines: 'Mini grafikler…',
  goTo: 'Grafiğe git: {title}',
  edit: 'Grafiği değiştir',
  move: 'Grafiği taşı',
  size: 'Grafiği boyutlandır',
  delete: 'Grafiği sil',
  onSheet: { one: 'Bu sayfada {count} grafik var. Alt+Shift+J grafiğe gider.', other: 'Bu sayfada {count} grafik var. Alt+Shift+J sonraki grafiğe gider.' },
  noCharts: 'Bu sayfada grafik veya dilimleyici yok',
  behind: '{title} grafiğinin arkasında',
  created: '{title} grafiği {ref} konumuna eklendi',
  changed: '{title} grafiği değiştirildi',
  deleted: '{title} grafiği silindi',
  moving: '{title} taşınıyor. Ok tuşları bir hücre taşır, Enter onaylar, Escape vazgeçer',
  sizing: '{title} boyutlandırılıyor. Ok tuşları boyutunu değiştirir, Enter onaylar, Escape vazgeçer',
  movedTo: '{ref} konumunda',
  sizedTo: '{width} × {height} piksel',
  movedKept: '{ref} konumunda bırakıldı',
  sizedKept: '{width} × {height} piksel olarak bırakıldı',
  named: '{title} grafiği',
  sparklines: 'mini grafikler',
  cancelled: 'Vazgeçildi',
  notChanged: 'Grafik değiştirilmedi',
  tooMany: 'Bu sayfaya daha fazla grafik eklenemez',
  createTitle: 'Grafik ekle',
  editTitle: 'Grafiği değiştir',
  type: 'Tür',
  stacking: 'Yığma',
  stackNone: 'Yığılmamış',
  stackStacked: 'Yığılmış',
  stackPercent: '%100 yığılmış',
  source: 'Veri',
  sourceHint: 'Bir aralık, tablo veya taşan formüllü hücre: Sheet1!A1:C9, Satislar veya Pivot!A1# gibi',
  sourceProblem: 'Bu bir aralık, tablo veya formül değil',
  seriesIn: 'Her seri',
  seriesAuto: 'Veriye göre belirlensin',
  seriesColumns: 'Bir sütun',
  seriesRows: 'Bir satır',
  headers: 'Verideki adlar',
  headersAuto: 'Veriye göre belirlensin',
  headersBoth: 'İlk satır ve ilk sütun',
  headersRow: 'İlk satır',
  headersCol: 'İlk sütun',
  headersNone: 'Yok',
  title: 'Başlık',
  alt: 'Açıklama',
  altHint: 'Grafiğin anlatmak istediği. Ekran okuyucular bunu otomatik açıklamadan önce okur.',
  legend: 'Gösterge',
  dataLabels: 'Değerleri noktaların yanında göster',
  axes: 'Eksenler',
  axisCategory: 'Kategori ekseni',
  axisValue: 'Değer ekseni',
  axisSecondary: 'İkincil eksen',
  axisTitle: 'Başlık',
  axisMin: 'En düşük değer',
  axisMax: 'En yüksek değer',
  axisProblem: 'En düşüğü en yüksekten küçük olan sayılar yazın veya boş bırakın',
  seriesOptions: 'Seriler',
  seriesNumber: 'Seri {number}: {name}',
  seriesName: 'Ad',
  seriesType: 'Çizim',
  seriesAxis: 'Eksen',
  primary: 'Ana',
  secondary: 'İkincil',
  color: 'Renk',
  ownColor: 'Özel renk',
  trendline: 'Eğilim çizgisi',
  place: 'Konum ve boyut',
  cell: 'Hücre',
  width: 'Genişlik',
  height: 'Yükseklik',
  placeProblem: 'Sayfadan bir hücre ve {min} ile {max} arasında bir boyut yazın',
  preview: 'Önizleme',
  create: 'Ekle',
  save: 'Kaydet',
  cancel: 'Vazgeç',
  close: 'Kapat',
  remove: 'Sil',
  sparkline: 'Mini grafik, {points}, {first} ile başlıyor, {last} ile bitiyor, en yüksek {high}, en düşük {low}',
  sparklineEmpty: 'Sayı içermeyen mini grafik',
  sparklineWinLoss: 'Mini grafik, {points}: {wins} pozitif, {losses} negatif',
  sparklineTitle: 'Mini grafik ekle',
  sparklineEditTitle: 'Mini grafikleri değiştir',
  sparklineEdit: 'Mini grafikleri değiştir…',
  sparklineRemove: 'Mini grafikleri kaldır',
  sparklineRange: 'Çizilecek hücreler',
  sparklineSource: 'İlk hücrenin verisi',
  sparklineSourceHint: 'B2:M2 gibi. Diğer hücreler, formül doldurmada olduğu gibi kendi yanlarındaki veriyi alır.',
  sparklineType: 'Tür',
  sparklineLine: 'Çizgi',
  sparklineColumn: 'Sütun',
  sparklineWinLossType: 'Kazanç/kayıp',
  sparklineMarkers: 'Her noktayı işaretle',
  sparklineSameScale: 'Her hücrede aynı ölçek',
  sparklineRangeProblem: 'Sayfadan N2:N9 gibi bir hücre aralığı yazın',
  sparklinesAdded: 'Mini grafikler {ref} aralığına eklendi',
  sparklinesChanged: '{ref} aralığındaki mini grafikler değiştirildi',
  sparklinesRemoved: '{ref} aralığındaki mini grafikler kaldırıldı',
  sparklinesNotChanged: 'Mini grafikler değiştirilmedi',
};
