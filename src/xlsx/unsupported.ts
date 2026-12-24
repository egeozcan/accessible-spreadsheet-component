/**
 * What files have that no part reads: known things are reported by what they
 * are, everything else by its name in the file, so nothing is lost in
 * silence. A part that learns to read one of these claims it
 * (`SheetPart.elements`, `extensions`, `relations`), and this is never asked.
 */
import type { PackageReader, Relation } from './package.js';
import { type SheetReading, parseCell, parseRange } from './reading.js';
import type { Report, XlsxReportCode } from './report.js';
import { type XmlNode, boolAttr, child, children, descend, parseXml } from './xml.js';

type Children = 'children';
/** What an element is about; `children`: one for each of its children. Null: nothing is missing without it. */
const ELEMENTS: Readonly<Record<string, XlsxReportCode | [XlsxReportCode, Children] | null>> = {
  dimension: null,
  pageMargins: null,
  phoneticPr: null,
  ignoredErrors: null,
  cellWatches: null,
  // Reported with the part they belong to
  legacyDrawing: null,
  legacyDrawingHF: 'print-setup',
  drawingHF: 'print-setup',
  scenarios: ['scenarios', 'children'],
  sortState: 'sort-state',
  hyperlinks: ['hyperlinks', 'children'],
  mergeCells: ['merges', 'children'],
  dataValidations: ['validations', 'children'],
  printOptions: 'print-setup',
  pageSetup: 'print-setup',
  headerFooter: 'print-setup',
  rowBreaks: 'print-setup',
  colBreaks: 'print-setup',
  customSheetViews: 'view-options',
  picture: 'images',
  oleObjects: ['controls', 'children'],
  controls: ['controls', 'children'],
  customProperties: 'custom-data',
  protectedRanges: 'protection-options',
  webPublishItems: 'custom-data',
  smartTags: 'custom-data',
};

/** The same for extensions, by their address. */
const EXTENSIONS: Readonly<Record<string, XlsxReportCode | [XlsxReportCode, Children] | null>> = {
  '{78C0D931-6437-407D-A8EE-F0AAD7539E65}': ['conditional-formats', 'children'],
  '{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}': ['validations', 'children'],
  '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}': ['sparklines', 'children'],
  '{FC87AEE6-9EDD-4A0A-B7FB-166176984837}': 'protection-options',
  '{01252117-D84E-4E92-8308-4BE1C098FCBB}': null,
  // Slicers and timelines: counted in their own parts
  '{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}': null,
  '{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}': null,
  '{7E03D99C-DC04-49D9-9315-930204A7B6E9}': null,
  // Of the workbook: settings of Excel itself, and caches of slicers and timelines
  '{140A7094-0E35-4892-8432-C4D2E57EDEB5}': null,
  '{7626C862-2A13-11E5-B345-FEFF819CDC9F}': null, // LibreOffice: how it reads references
  '{79F54976-1DA5-4618-B147-4CDE4B953A38}': null,
  '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}': null,
  '{7523E5D3-25F3-A5E0-1632-64F254C22452}': null,
  '{BBE1A952-AA13-448E-AADC-164F8A28A991}': null,
  '{46BE6895-7355-4A93-B00E-2C351335B9C9}': null,
  '{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}': null,
  '{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}': 'queries',
};

const known = <T>(table: Readonly<Record<string, T>>, key: string): T | undefined => (Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined);

type Add = SheetReading['add'];

function tell(what: XlsxReportCode | [XlsxReportCode, Children] | null | undefined, node: XmlNode, add: Add, name: string): void {
  if (what === null) return;
  if (what === undefined) return add('unknown', { name });
  if (typeof what === 'string') return add(what);
  const items = node.children;
  for (const item of items) {
    const range = parseRange((item.attrs.ref ?? item.attrs.sqref)?.split(' ')[0]);
    if (range) add(what[0], range.start);
    else if (item.name !== 'extLst') add(what[0]);
  }
}

/** An element of a worksheet no part reads. */
export function leaveElement(node: XmlNode, sheet: SheetReading): void {
  const add: Add = (code, place) => sheet.add(code, place);
  if (node.name === 'sheetPr') {
    if (child(node, 'tabColor')) add('view-options');
    if (boolAttr(child(node, 'pageSetUpPr')?.attrs.fitToPage)) add('print-setup');
    return;
  }
  if (node.name === 'dataConsolidate' || node.name === 'sheetCalcPr') return;
  tell(known(ELEMENTS, node.name), node, add, node.name);
}

/** An extension of a worksheet no part reads. */
export function leaveExtension(node: XmlNode, sheet: SheetReading): void {
  const content = node.children[0];
  if (content) tell(known(EXTENSIONS, (node.attrs.uri ?? '').toUpperCase()), content, (code, place) => sheet.add(code, place), content.name);
}

async function markTree(pkg: PackageReader, target: string, depth = 0): Promise<void> {
  pkg.mark(target);
  if (depth > 4) return;
  for (const next of await pkg.relations(target)) if (!next.external && !pkg.seen.has(next.target.toLowerCase())) await markTree(pkg, next.target, depth + 1);
}

/** Parts that need no word of their own: what they belong to has been reported, or nothing is missing. */
const QUIET = new Set([
  'threadedComment', 'vmlDrawing', 'printerSettings', 'image', 'ctrlProp', 'oleObject', 'package', 'control', 'calcChain', 'externalLink', 'externalLinkPath', 'pivotCacheDefinition', 'person',
  'slicerCache', 'timelineCache', 'thumbnail', 'extended-properties', 'vbaProjectSignature', 'vbaProjectSignatureAgile', 'vbaProjectSignatureV3', 'sheetMetadata', 'theme', 'styles', 'sharedStrings',
]);
const REPORTED: Readonly<Record<string, XlsxReportCode>> = {
  queryTable: 'queries',
  connections: 'queries',
  powerPivotData: 'queries',
  customProperty: 'custom-data',
  classificationlabels: 'custom-data',
  vbaProject: 'macros',
  'custom-properties': 'properties',
};

/** Parts related to a worksheet that no part of the converter reads. */
export async function leaveRelations(sheet: SheetReading, claimed: ReadonlySet<string>): Promise<void> {
  const { pkg } = sheet.book;
  for (const relation of sheet.relations) {
    const { type, target, external } = relation;
    if (external || claimed.has(type)) continue;
    if (type === 'comments') {
      const root = await pkg.xml(target);
      for (const comment of children(child(root ?? undefined, 'commentList'), 'comment')) sheet.add('comments', parseCell(comment.attrs.ref) ?? {});
    } else if (type === 'pivotTable') {
      const root = await pkg.xml(target);
      sheet.add('pivot-tables', { ...(parseRange(child(root ?? undefined, 'location')?.attrs.ref)?.start ?? {}), name: root?.attrs.name });
      await markTree(pkg, target);
    } else if (type === 'slicer' || type === 'timeline') {
      const root = await pkg.xml(target);
      for (const item of root?.children ?? []) if (item.name !== 'extLst') sheet.add('slicers', { name: item.attrs.caption ?? item.attrs.name });
    } else await leaveRelation(relation, pkg, (code) => sheet.add(code));
  }
}

async function leaveRelation({ type, target }: Relation, pkg: PackageReader, add: (code: XlsxReportCode) => void): Promise<void> {
  const code = known(REPORTED, type);
  if (code) add(code);
  // Values of pictures in cells and of linked data: reported with the cells
  if (code || QUIET.has(type) || /^(rd|richValue|FeaturePropertyBag)/i.test(type)) await markTree(pkg, target);
}

/** Elements of the workbook itself that are read, or don't matter here. */
const WORKBOOK = new Set([
  'fileVersion', 'workbookPr', 'AlternateContent', 'revisionPtr', 'bookViews', 'workbookProtection', 'sheets', 'definedNames', 'calcPr', 'fileRecoveryPr', 'externalReferences', 'pivotCaches',
  'functionGroups', 'oleSize',
]);

/** What the workbook has beside its sheets. */
export async function leaveWorkbook(root: XmlNode, relations: readonly Relation[], packageRelations: readonly Relation[], pkg: PackageReader, report: Report): Promise<void> {
  const add: Add = (code, place) => report.add(code, undefined, place);
  for (const node of root.children) {
    if (node.name === 'extLst') {
      for (const ext of node.children) if (ext.children[0]) tell(known(EXTENSIONS, (ext.attrs.uri ?? '').toUpperCase()), ext.children[0], add, ext.children[0].name);
    } else if (node.name === 'customWorkbookViews') add('view-options');
    else if (node.name === 'fileSharing') add('protection-options');
    else if (!WORKBOOK.has(node.name)) add('unknown', { name: node.name });
  }
  if (boolAttr(descend(root, 'calcPr')?.attrs.iterate)) add('iteration');
  for (const relation of [...relations, ...packageRelations]) {
    const { type, target, external } = relation;
    if (external || pkg.seen.has(target.toLowerCase())) continue;
    if (type === 'customXml') {
      const text = (await pkg.text(target)) ?? '';
      add(text.slice(0, 1000).includes('DataMashup') ? 'queries' : 'custom-data');
      await markTree(pkg, target);
    } else if (type === 'core-properties') {
      const properties = parseXml((await pkg.text(target)) ?? '<x/>');
      if (properties.children.some((p) => ['title', 'subject', 'keywords', 'description', 'category'].includes(p.name) && p.text.trim() !== '')) add('properties');
    } else await leaveRelation(relation, pkg, add);
  }
}

/** At the very end: parts of the file nothing led to, or nobody knows. */
export function leaveUnseen(pkg: PackageReader, report: Report): void {
  for (const name of pkg.unseen()) {
    if (name === '[Content_Types].xml' || name.endsWith('/') || /(^|\/)_rels\/[^/]*\.rels$/.test(name)) continue;
    report.add('unknown', undefined, { name });
  }
}
