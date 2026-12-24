/**
 * The XML of every written part against the content models of ECMA-376
 * (sml.xsd, dml-main.xsd, dml-chart.xsd, dml-spreadsheetDrawing.xsd and
 * [MS-XLSX] for `x14`): which children an element may have and in which
 * order. Excel calls a file damaged for a wrong order.
 */
import { describe, expect, it } from 'vitest';
import { writeXlsx } from '../../xlsx.js';
import { WORKSHEET_ORDER } from '../write/sheet.js';
import { Budget } from '../read/budget.js';
import { type XmlNode, parseXml } from '../read/xml.js';
import { unpack } from './files.js';
import { richWorkbook } from './rich.js';

const words = (text: string) => text.split(' ').filter(Boolean);

/** Children in their order. `a|b` are alternatives in one place, `*` anything in any order (a choice that repeats). */
const COMMON: Record<string, string> = {
  extLst: 'ext', ext: '*',
};
const MAIN: Record<string, string> = {
  ...COMMON,
  workbook: 'fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches extLst',
  bookViews: 'workbookView', sheets: 'sheet', definedNames: 'definedName',
  worksheet: 'sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst',
  sheetViews: 'sheetView extLst', sheetView: 'pane selection pivotSelection extLst', cols: 'col', sheetData: 'row', row: 'c extLst', c: 'f v is extLst',
  autoFilter: 'filterColumn sortState extLst', filterColumn: 'colorFilter|dynamicFilter|customFilters|filters|iconFilter|top10 extLst', filters: 'filter dateGroupItem',
  conditionalFormatting: 'cfRule sqref extLst', cfRule: 'formula f colorScale dataBar iconSet dxf extLst', colorScale: 'cfvo color', iconSet: 'cfvo cfIcon',
  dataBar: 'cfvo color fillColor borderColor negativeFillColor negativeBorderColor axisColor', cfvo: 'f extLst',
  tableParts: 'tablePart', table: 'autoFilter sortState tableColumns tableStyleInfo extLst', tableColumns: 'tableColumn', tableColumn: 'calculatedColumnFormula totalsRowFormula xmlColumnPr extLst',
  styleSheet: 'numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst',
  numFmts: 'numFmt', fonts: 'font', fills: 'fill', borders: 'border', cellStyleXfs: 'xf', cellXfs: 'xf', cellStyles: 'cellStyle', dxfs: 'dxf',
  // CT_Font is a choice; Excel wants this order all the same
  font: 'b i strike condense extend outline shadow u vertAlign sz color name family charset scheme',
  fill: 'patternFill gradientFill', patternFill: 'fgColor bgColor', border: 'start end left right top bottom diagonal vertical horizontal', xf: 'alignment protection extLst', dxf: 'font numFmt fill alignment border protection',
  sst: 'si phoneticPr', si: 't rPh phoneticPr r',
  metadata: 'metadataTypes metadataStrings mdxMetadata futureMetadata cellMetadata valueMetadata extLst', metadataTypes: 'metadataType', futureMetadata: 'bk extLst', cellMetadata: 'bk', bk: 'extLst rc',
  conditionalFormattings: 'conditionalFormatting', sparklineGroups: 'sparklineGroup', sparklines: 'sparkline', sparkline: 'f sqref',
  mergeCells: 'mergeCell', scenarios: 'scenario', scenario: 'inputCells', dataValidations: 'dataValidation', // `list` is what the reader chose of `mc:AlternateContent`
  dataValidation: 'list|formula1 formula2', slicerList: 'slicer', slicerCaches: 'slicerCache',
  sparklineGroup: 'colorSeries colorNegative colorAxis colorMarkers colorFirst colorLast colorHigh colorLow f sparklines extLst',
};
/** Comments, threads and the people in them, slicers and their caches */
const PARTS: Record<string, string> = {
  ...COMMON,
  comments: 'authors commentList extLst', authors: 'author', commentList: 'comment', comment: 'text commentPr extLst', text: 't r rPh phoneticPr',
  slicers: 'slicer extLst', slicer: 'extLst', slicerCacheDefinition: 'pivotTables data extLst',
};
const THREADS: Record<string, string> = { ThreadedComments: 'threadedComment extLst', threadedComment: 'text mentions extLst', personList: 'person extLst', person: 'extLst' };
const VML: Record<string, string> = { xml: '*', shapelayout: 'idmap', shapetype: '*', shape: '*', textbox: 'div', ClientData: '*' };
const DRAWING: Record<string, string> = {
  ...COMMON,
  wsDr: '*', oneCellAnchor: 'from ext sp|grpSp|graphicFrame|cxnSp|pic|contentPart clientData', from: 'col colOff row rowOff', graphicFrame: 'nvGraphicFramePr xfrm graphic', nvGraphicFramePr: 'cNvPr cNvGraphicFramePr',
  xfrm: 'off ext', graphic: 'graphicData', graphicData: '*',
  twoCellAnchor: 'from to sp|grpSp|graphicFrame|cxnSp|pic|contentPart|AlternateContent clientData', to: 'col colOff row rowOff', AlternateContent: 'Choice Fallback', Choice: 'graphicFrame', Fallback: 'sp',
  sp: 'nvSpPr spPr style txBody', nvSpPr: 'cNvPr cNvSpPr', spPr: 'xfrm prstGeom solidFill ln', prstGeom: 'avLst', solidFill: 'srgbClr', ln: 'solidFill', txBody: 'bodyPr lstStyle p', p: 'r', r: 'rPr t', rPr: 'solidFill',
};
const SERIES = 'idx order tx spPr invertIfNegative pictureOptions marker explosion dPt dLbls trendline errBars cat xVal val yVal smooth shape extLst';
const TITLE = 'tx layout overlay spPr txPr extLst';
const CHART: Record<string, string> = {
  ...COMMON,
  chartSpace: 'date1904 lang roundedCorners AlternateContent style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst',
  chart: 'title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst',
  title: TITLE, tx: 'strRef|rich|v', rich: 'bodyPr lstStyle p', p: 'pPr r endParaRPr', pPr: 'defRPr', r: 'rPr t', ln: 'noFill|solidFill|gradFill prstDash round headEnd tailEnd', solidFill: 'srgbClr',
  spPr: 'xfrm noFill|solidFill|gradFill ln', marker: 'symbol size spPr', dPt: 'idx invertIfNegative marker bubble3D explosion spPr', trendline: 'name spPr trendlineType order period forward backward intercept dispRSqr dispEq',
  plotArea: 'layout *', scaling: 'logBase orientation max min', majorGridlines: 'spPr',
  barChart: 'barDir grouping varyColors ser dLbls gapWidth overlap serLines axId', lineChart: 'grouping varyColors ser dLbls dropLines hiLowLines upDownBars marker smooth axId', areaChart: 'grouping varyColors ser dLbls dropLines axId',
  pieChart: 'varyColors ser dLbls firstSliceAng', doughnutChart: 'varyColors ser dLbls firstSliceAng holeSize', scatterChart: 'scatterStyle varyColors ser dLbls axId',
  ser: SERIES, cat: 'multiLvlStrRef|numLit|numRef|strLit|strRef', val: 'numLit|numRef', xVal: 'multiLvlStrRef|numLit|numRef|strLit|strRef', yVal: 'numLit|numRef',
  numRef: 'f numCache', strRef: 'f strCache', multiLvlStrRef: 'f multiLvlStrCache', multiLvlStrCache: 'ptCount lvl', lvl: 'pt', numCache: 'formatCode ptCount pt', numLit: 'formatCode ptCount pt', strCache: 'ptCount pt', strLit: 'ptCount pt', pt: 'v',
  dLbls: 'dLbl delete numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator',
  catAx: 'axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses auto lblAlgn lblOffset noMultiLvlLbl',
  valAx: 'axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossBetween majorUnit minorUnit dispUnits',
  legend: 'legendPos legendEntry layout overlay spPr txPr',
};
/** Parts with nothing to check but that they are well formed. */
const OTHER = /^(\[Content_Types\]\.xml|customXml\/.*|.*\.rels|xl\/theme\/.*)$/;

const MODELS: Array<[path: string, models: Record<string, string>]> = [
  ['xl/charts/', CHART], ['xl/drawings/vml', VML], ['xl/drawings/', DRAWING], ['xl/comments', PARTS], ['xl/slicer', PARTS], ['xl/threadedComments/', THREADS], ['xl/persons/', THREADS],
];

function check(node: XmlNode, models: Record<string, string>, path: string, problems: string[]): void {
  const model = Object.prototype.hasOwnProperty.call(models, node.name) ? words(models[node.name]) : [];
  const open = model.includes('*');
  let last = -1;
  for (const inner of node.children) {
    const place = model.findIndex((step) => step.split('|').includes(inner.name));
    if (place < 0 && !open) problems.push(`${path}/${node.name} has no ${inner.name}`);
    if (place >= 0 && place < last) problems.push(`${path}/${node.name}: ${inner.name} comes too late`);
    if (place >= 0) last = place;
    check(inner, models, `${path}/${node.name}`, problems);
  }
}

describe('written XML', () => {
  it('is in the order of the schemas', async () => {
    const parts = await unpack((await writeXlsx(richWorkbook())).bytes);
    const problems: string[] = [];
    const kinds = new Set<string>();
    for (const [name, text] of Object.entries(parts)) {
      const root = parseXml(text, new Budget());
      if (OTHER.test(name)) continue;
      kinds.add(root.name);
      check(root, MODELS.find(([path]) => name.startsWith(path))?.[1] ?? MAIN, name, problems);
    }
    expect(problems).toEqual([]);
    expect([...kinds].sort()).toEqual(
      ['ThreadedComments', 'chartSpace', 'comments', 'metadata', 'personList', 'slicerCacheDefinition', 'slicers', 'sst', 'styleSheet', 'table', 'workbook', 'worksheet', 'wsDr', 'xml']
    );
  });

  it('has the worksheet in the order a sheet is put together', () => {
    expect([...WORKSHEET_ORDER]).toEqual(words(MAIN.worksheet));
  });

  it('names every part in the content types, and only what is there', async () => {
    const parts = await unpack((await writeXlsx(richWorkbook())).bytes);
    const named = [...parts['[Content_Types].xml'].matchAll(/PartName="\/([^"]+)"/g)].map((m) => m[1]);
    const there = Object.keys(parts).filter((name) => name !== '[Content_Types].xml' && !name.endsWith('.rels'));
    expect(named.sort()).toEqual(there.sort());
    expect(Object.keys(parts)[0]).toBe('[Content_Types].xml');
    for (const [name, text] of Object.entries(parts)) {
      if (!name.endsWith('.rels')) continue;
      for (const [, target] of text.matchAll(/Target="\/([^"]+)"/g)) expect(Object.keys(parts)).toContain(target);
    }
  });
});
