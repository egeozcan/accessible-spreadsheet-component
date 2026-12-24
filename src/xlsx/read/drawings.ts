/** Reads what lies over the cells of a sheet, `xl/drawings/drawing1.xml`: charts, and where slicers are; pictures and shapes are reported. */
import { CHARTS, DEFAULT_CHART_SIZE, MAX_CHART_SIZE, MIN_CHART_SIZE } from '../../charts/chart.js';
import type { CellCoord, ChartAnchor, SheetChart } from '../../types.js';
import { emuToPixels } from '../units.js';
import { type ChartContent, readChart } from './charts.js';
import { relationById } from './package.js';
import type { Pace } from '../pace.js';
import type { SheetPart, SheetReading } from './sheet.js';
import { shownSizes } from './sizes.js';
import { type XmlNode, alternative, child, decodeXString, descend, indexAttr, numberAttr, relationAttr } from './xml.js';

const MAX_ALT = 2000;

interface Place {
  col: number;
  row: number;
  dx: number;
  dy: number;
}

/** A place as the file has it, until the sizes of the rows and columns are known. */
interface Box {
  from: Place;
  to?: Place;
  size?: { width: number; height: number };
}

interface Drawn {
  charts: Array<{ chart: ChartContent; alt: string; box: Box }>;
  /** By name */
  slicers: Map<string, Box>;
  /** Chart parts read, by their path: many drawings can show the same one */
  read: Map<string, Awaited<ReturnType<typeof readChart>>>;
  /** Made when the first one asks for it */
  sizes?: ReturnType<typeof shownSizes>;
}

const drawnOn = new WeakMap<SheetReading, Drawn>();

function drawnFor(sheet: SheetReading): Drawn {
  let drawn = drawnOn.get(sheet);
  if (!drawn) drawnOn.set(sheet, (drawn = { charts: [], slicers: new Map(), read: new Map() }));
  return drawn;
}

const emu = (text: string | undefined) => Math.max(0, emuToPixels(numberAttr(text) ?? 0));

function readPlace(node: XmlNode | undefined): Place | undefined {
  const at = (name: string) => indexAttr(child(node, name)?.text.trim());
  const [col, row] = [at('col'), at('row')];
  return col === undefined || row === undefined ? undefined : { col, row, dx: emu(child(node, 'colOff')?.text), dy: emu(child(node, 'rowOff')?.text) };
}

const nameOf = (frame: XmlNode) => {
  const attrs = frame.children.find((n) => /^nv.*Pr$/.test(n.name))?.children[0]?.attrs;
  return { name: attrs?.name ?? '', alt: (attrs?.descr || attrs?.title || '').trim().slice(0, MAX_ALT) };
};

/** The place of a drawing, `own` being its size when it keeps that whatever is below it. */
function boxOf(anchor: XmlNode, sheet: SheetReading, own?: Size): Box | null {
  const from = readPlace(child(anchor, 'from'));
  const pos = child(anchor, 'pos');
  if (!from && !pos) return null;
  const ext = child(anchor, 'ext');
  const start = from ?? { col: 0, row: 0, dx: emu(pos!.attrs.x), dy: emu(pos!.attrs.y) };
  const to = own ? undefined : readPlace(child(anchor, 'to'));
  sheet.claim({ start, end: to ?? start });
  return { from: start, to, size: own ?? (ext && { width: emu(ext.attrs.cx), height: emu(ext.attrs.cy) }) };
}

async function readFrame(frame: XmlNode, anchor: XmlNode | null, relations: Awaited<ReturnType<SheetReading['book']['pkg']['relations']>>, sheet: SheetReading): Promise<void> {
  const { pkg, pace } = sheet.book;
  const content = descend(frame, 'graphic', 'graphicData')?.children[0];
  // Slicers and timelines are counted where they are defined
  if (content?.name === 'timeslicer') return;
  if (content?.name === 'slicer') {
    const own = descend(frame, 'xfrm', 'ext')?.attrs;
    const size = { width: emu(own?.cx), height: emu(own?.cy) };
    const box = anchor && boxOf(anchor, sheet, size.width > 0 && size.height > 0 ? size : undefined);
    if (box) drawnFor(sheet).slicers.set(decodeXString(content.attrs.name ?? ''), box);
    return;
  }
  const { name, alt } = nameOf(frame);
  if (content?.name !== 'chart') return sheet.add('shapes', { name });
  const target = relationById(relations, relationAttr(content.attrs))?.target;
  if (target === undefined) return sheet.add('charts', { name });
  const { charts, read: known } = drawnFor(sheet);
  if (!known.has(target)) {
    const xml = await pkg.text(target);
    await pace.each(await pkg.relations(target), (related) => void (related.external || pkg.mark(related.target)));
    if (xml !== null) sheet.relatedText(xml);
    // Charts bring copies of all their numbers along: nothing of that is kept
    known.set(target, xml === null ? null : await pace.budget.lend(async () => readChart(await pkg.parse(xml, ['chart']), sheet)));
  }
  const read = anchor && known.get(target);
  const box = read && charts.length < CHARTS.limit ? boxOf(anchor!, sheet) : null;
  if (!read || !box) return sheet.add('charts', { name });
  if (read.simplified) sheet.add('chart-details', { name: read.chart.title ?? name });
  charts.push({ chart: read.chart, alt, box });
}

/** Everything in an anchor or a group (one in the other as deep as XML can be); a chart in a group has no place of its own. */
async function readContent(nodes: readonly XmlNode[], anchor: XmlNode | null, relations: Parameters<typeof readFrame>[2], sheet: SheetReading): Promise<void> {
  await sheet.book.pace.each(nodes.flatMap(alternative), async (node) => {
    if (node.name === 'graphicFrame') await readFrame(node, anchor, relations, sheet);
    else if (node.name === 'pic') sheet.add('images', { name: nameOf(node).name });
    else if (node.name === 'grpSp') await readContent(node.children, null, relations, sheet);
    else if (node.name === 'sp' || node.name === 'cxnSp' || node.name === 'contentPart') sheet.add('shapes', { name: nameOf(node).name });
  });
}

/** The cell a distance from another one ends in, and how far into it. */
async function walk(from: number, distance: number, sizeOf: (i: number) => number, count: number, pace: Pace): Promise<[index: number, rest: number]> {
  let at = from;
  let left = distance;
  // Over a million hidden rows it is a long way, and there can be thousands of drawings
  while (at < count - 1 && left >= sizeOf(at)) {
    if (pace.step()) await pace.pause();
    left -= sizeOf(at++);
  }
  return [at, Math.round(Math.min(left, 100_000))];
}

async function between(from: number, dx: number, to: number, dto: number, sizeOf: (i: number) => number, pace: Pace): Promise<number> {
  let size = Math.min(dto, sizeOf(to)) - Math.min(dx, sizeOf(from));
  // Beyond this it is as large as it can be
  for (let i = from; i < to && size < MAX_CHART_SIZE * 2; i++) {
    if (pace.step()) await pace.pause();
    size += sizeOf(i);
  }
  return size;
}

const inFile = new WeakMap<ChartAnchor, CellCoord>();
/** The cell the file has something at: it is at another one here when that one is too small. */
export const cellInFile = (anchor: ChartAnchor): CellCoord => inFile.get(anchor) ?? anchor;

interface Size {
  width: number;
  height: number;
}

/** Where on the grid a box is, once all of the sheet but its drawings is known. */
async function settle(sheet: SheetReading, { from, to, size }: Box, min: Size, usual: Size): Promise<ChartAnchor> {
  const { pace } = sheet.book;
  const { rows, cols } = sheet.size();
  const drawn = drawnFor(sheet);
  const { width, height } = (drawn.sizes ??= shownSizes(sheet));
  // What lies over cells stays over these cells, whatever their size here
  const wide = to ? await between(from.col, from.dx, Math.max(from.col, to.col), to.dx, width, pace) : (size?.width ?? 0);
  const high = to ? await between(from.row, from.dy, Math.max(from.row, to.row), to.dy, height, pace) : (size?.height ?? 0);
  const [col, dx] = await walk(Math.min(from.col, cols - 1), from.dx, width, cols, pace);
  const [row, dy] = await walk(Math.min(from.row, rows - 1), from.dy, height, rows, pace);
  const anchor = (size: Size): ChartAnchor => {
    const out = { row, col, dx, dy, ...size };
    inFile.set(out, { row: from.row, col: from.col });
    return out;
  };
  const clamp = (px: number, least: number, other: number) => Math.min(MAX_CHART_SIZE, Math.max(least, Math.round(px) || other));
  return anchor({ width: clamp(wide, min.width, usual.width), height: clamp(high, min.height, usual.height) });
}

/** Where a slicer is, or null when the drawing doesn't have it. */
export async function drawnAt(sheet: SheetReading, slicer: string, min: number, usual: Size): Promise<ChartAnchor | null> {
  const box = drawnFor(sheet).slicers.get(slicer);
  return box ? settle(sheet, box, { width: min, height: min }, usual) : null;
}

export const DRAWINGS: SheetPart = {
  elements: ['drawing'],
  relations: ['drawing'],

  async read(node, sheet) {
    const target = sheet.relation(relationAttr(node.attrs))?.target;
    const { pkg, pace } = sheet.book;
    const xml = target === undefined ? null : await pkg.text(target);
    if (target === undefined || xml === null) return;
    sheet.relatedText(xml);
    const relations = await pkg.relations(target);
    // Pictures are reported once for each place they are shown in
    await pace.each(relations, (r) => void (r.external || r.type === 'chart' || pkg.mark(r.target)));
    await pace.each((await pkg.parse(xml)).children.flatMap(alternative), (anchor) => readContent(anchor.children, anchor, relations, sheet));
  },

  async finish(sheet) {
    const { pace } = sheet.book;
    const least = { width: MIN_CHART_SIZE, height: MIN_CHART_SIZE };
    const charts: SheetChart[] = [];
    await pace.each(drawnFor(sheet).charts, async ({ chart, alt, box }) => {
      charts.push({ id: `chart${charts.length + 1}`, ...chart, ...(alt ? { alt } : {}), anchor: await settle(sheet, box, least, DEFAULT_CHART_SIZE) });
    });
    if (charts.length > 0) sheet.out.charts = charts;
  },
};
