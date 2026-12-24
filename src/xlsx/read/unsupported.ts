/**
 * What files have that no part reads: known things are reported by what they
 * are, everything else by its name in the file, so nothing is lost in
 * silence. A part that learns to read one of these claims it
 * (`SheetPart.elements`, `extensions`, `relations`), and this is never asked.
 */
import type { Report, XlsxReportCode } from '../report.js';
import { type SheetReading, parseRange } from './sheet.js';
import { type XmlNode, type XmlReader, boolAttr, child, descend } from './xml.js';
import type { PackageReader, Relation } from './package.js';

type Children = 'children';
/** What an element is about; `children`: one for each of its children. Null: nothing is missing without it. */
const ELEMENTS: Readonly<Record<string, XlsxReportCode | [XlsxReportCode, Children] | null>> = {
  dimension: null,
  pageMargins: null,
  phoneticPr: null,
  dataConsolidate: null,
  sheetCalcPr: null,
  ignoredErrors: null,
  cellWatches: null,
  // Reported with the part they belong to
  legacyDrawing: null,
  legacyDrawingHF: 'print-setup',
  drawingHF: 'print-setup',
  sortState: 'sort-state',
  hyperlinks: ['hyperlinks', 'children'],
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
  '{05C60535-1F16-4FD2-B633-F4F36F0B64E0}': ['sparklines', 'children'],
  '{FC87AEE6-9EDD-4A0A-B7FB-166176984837}': 'protection-options',
  '{01252117-D84E-4E92-8308-4BE1C098FCBB}': null,
  // Timelines: counted in their own parts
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

function tell(what: XlsxReportCode | null | undefined, name: string, add: Add): void {
  if (what === null) return;
  if (what === undefined) add('unknown', { name });
  else add(what);
}

/** Say what the element at hand is about and go past it, without putting it together: nothing says how large it is. */
async function leave(reader: XmlReader, sheet: SheetReading, table: typeof ELEMENTS, key: string): Promise<void> {
  const { pace } = sheet.book;
  const what = known(table, key);
  if (!Array.isArray(what)) {
    tell(what, reader.name, (code, place) => sheet.add(code, place));
    return reader.leave(pace);
  }
  await reader.inside(pace, () => {
    const { name, attrs } = reader;
    const range = parseRange((attrs.ref ?? attrs.sqref)?.split(' ', 1)[0]);
    if (range || name !== 'extLst') sheet.add(what[0], range?.start);
    return reader.leave(pace);
  });
}

/** An element of a worksheet no part reads. */
export async function leaveElement(reader: XmlReader, sheet: SheetReading): Promise<void> {
  if (reader.name !== 'sheetPr') return leave(reader, sheet, ELEMENTS, reader.name);
  const { pace } = sheet.book;
  await reader.inside(pace, () => {
    if (reader.name === 'tabColor') sheet.add('view-options');
    if (reader.name === 'pageSetUpPr' && boolAttr(reader.attrs.fitToPage)) sheet.add('print-setup');
    return reader.leave(pace);
  });
}

/** An extension of a worksheet no part reads. What is in it tells what it is. */
export async function leaveExtension(reader: XmlReader, sheet: SheetReading): Promise<void> {
  const { pace } = sheet.book;
  const uri = (reader.attrs.uri ?? '').toUpperCase();
  let first = true;
  await reader.inside(pace, () => {
    if (!first) return reader.leave(pace);
    first = false;
    return leave(reader, sheet, EXTENSIONS, uri);
  });
}

async function markTree(pkg: PackageReader, target: string, depth = 0): Promise<void> {
  pkg.mark(target);
  if (depth > 4) return;
  for (const next of await pkg.relations(target)) if (!next.external && !pkg.seen.has(next.target.toLowerCase())) await markTree(pkg, next.target, depth + 1);
}

/** Parts that need no word of their own: what they belong to has been reported, or nothing is missing. */
const QUIET = new Set([
  'vmlDrawing', 'printerSettings', 'image', 'ctrlProp', 'oleObject', 'package', 'control', 'calcChain', 'externalLink', 'externalLinkPath', 'pivotCacheDefinition', 'person',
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
    if (type === 'pivotTable') {
      const root = await pkg.xml(target, []);
      sheet.add('pivot-tables', { ...(parseRange(child(root ?? undefined, 'location')?.attrs.ref)?.start ?? {}), name: root?.attrs.name });
      await markTree(pkg, target);
    } else if (type === 'timeline') {
      const root = await pkg.xml(target, []);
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
      for (const { attrs, children: [content] } of node.children) {
        const what = known(EXTENSIONS, (attrs.uri ?? '').toUpperCase());
        if (content) tell(Array.isArray(what) ? undefined : what, content.name, add);
      }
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
      const properties = await pkg.xml(target);
      if (properties?.children.some((p) => ['title', 'subject', 'keywords', 'description', 'category'].includes(p.name) && p.text.trim() !== '')) add('properties');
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
