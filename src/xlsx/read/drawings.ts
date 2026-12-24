/** Reads what lies over the cells of a sheet, `xl/drawings/drawing1.xml`: charts; pictures and shapes are reported. */
import { CHARTS, DEFAULT_CHART_SIZE, MAX_CHART_SIZE, MIN_CHART_SIZE } from '../../charts/chart.js';
import type { ChartAnchor, SheetChart } from '../../types.js';
import { GRID_COLUMN, GRID_ROW, emuToPixels } from '../units.js';
import { type ChartContent, readChart } from './charts.js';
import type { SheetPart, SheetReading } from './sheet.js';
import { type XmlNode, alternative, child, descend, indexAttr, numberAttr, parseXml, relationAttr } from './xml.js';

const MAX_ALT = 2000;

interface Place {
  col: number;
  row: number;
  dx: number;
  dy: number;
}

/** Where the drawing of a chart waits until the widths of the columns are known. */
interface Waiting {
  chart: ChartContent;
  alt: string;
  from: Place;
  to?: Place;
  size?: { width: number; height: number };
}

const waiting = new WeakMap<SheetReading, Waiting[]>();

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

async function readFrame(frame: XmlNode, anchor: XmlNode | null, relations: Awaited<ReturnType<SheetReading['book']['pkg']['relations']>>, sheet: SheetReading): Promise<void> {
  const { pkg } = sheet.book;
  const content = descend(frame, 'graphic', 'graphicData')?.children[0];
  // Slicers and timelines are counted where they are defined
  if (content?.name === 'slicer' || content?.name === 'timeslicer') return;
  const { name, alt } = nameOf(frame);
  if (content?.name !== 'chart') return sheet.add('shapes', { name });
  const target = relations.find((r) => r.id === relationAttr(content.attrs) && !r.external)?.target;
  const xml = target === undefined ? null : await pkg.text(target);
  if (target !== undefined) for (const related of await pkg.relations(target)) if (!related.external) pkg.mark(related.target);
  if (xml === null) return sheet.add('charts', { name });
  sheet.related.push(xml);
  const from = readPlace(child(anchor ?? undefined, 'from'));
  const pos = child(anchor ?? undefined, 'pos');
  const read = anchor && readChart(parseXml(xml), sheet);
  const list = waiting.get(sheet) ?? [];
  if (!read || (!from && !pos) || list.length >= CHARTS.limit) return sheet.add('charts', { name });
  if (read.simplified) sheet.add('chart-details', { name: read.chart.title ?? name });
  const ext = child(anchor, 'ext');
  const start = from ?? { col: 0, row: 0, dx: emu(pos!.attrs.x), dy: emu(pos!.attrs.y) };
  const to = readPlace(child(anchor, 'to'));
  sheet.claim({ start, end: to ?? start });
  list.push({
    chart: read.chart,
    alt,
    from: start,
    to,
    size: ext && { width: emu(ext.attrs.cx), height: emu(ext.attrs.cy) },
  });
  waiting.set(sheet, list);
}

/** Everything in an anchor or a group; a chart in a group has no place of its own. */
async function readContent(nodes: readonly XmlNode[], anchor: XmlNode | null, relations: Parameters<typeof readFrame>[2], sheet: SheetReading): Promise<void> {
  for (const node of nodes.flatMap(alternative)) {
    if (node.name === 'graphicFrame') await readFrame(node, anchor, relations, sheet);
    else if (node.name === 'pic') sheet.add('images', { name: nameOf(node).name });
    else if (node.name === 'grpSp') await readContent(node.children, null, relations, sheet);
    else if (node.name === 'sp' || node.name === 'cxnSp' || node.name === 'contentPart') sheet.add('shapes', { name: nameOf(node).name });
  }
}

/** The cell a distance from another one ends in, and how far into it. */
function walk(from: number, distance: number, sizeOf: (i: number) => number, count: number): [index: number, rest: number] {
  let at = from;
  let left = distance;
  while (at < count - 1 && left >= sizeOf(at)) left -= sizeOf(at++);
  return [at, Math.round(Math.min(left, 100_000))];
}

function between(from: number, dx: number, to: number, dto: number, sizeOf: (i: number) => number): number {
  let size = Math.min(dto, sizeOf(to)) - Math.min(dx, sizeOf(from));
  // Beyond this it is as large as it can be
  for (let i = from; i < to && size < MAX_CHART_SIZE * 2; i++) size += sizeOf(i);
  return size;
}

const clamp = (size: number, usual: number) => Math.min(MAX_CHART_SIZE, Math.max(MIN_CHART_SIZE, Math.round(size) || usual));

export const DRAWINGS: SheetPart = {
  elements: ['drawing'],
  relations: ['drawing'],

  async read(node, sheet) {
    const target = sheet.relation(relationAttr(node.attrs))?.target;
    const { pkg } = sheet.book;
    const xml = target === undefined ? null : await pkg.text(target);
    if (target === undefined || xml === null) return;
    sheet.related.push(xml);
    const relations = await pkg.relations(target);
    // Pictures are reported once for each place they are shown in
    for (const r of relations) if (!r.external && r.type !== 'chart') pkg.mark(r.target);
    for (const anchor of parseXml(xml).children.flatMap(alternative)) await readContent(anchor.children, anchor, relations, sheet);
  },

  finish(sheet) {
    const { rows, cols } = sheet.size();
    const widths = sheet.out.colWidths ?? {};
    const width = (col: number) => widths[col] ?? GRID_COLUMN;
    const height = () => GRID_ROW;
    const charts = (waiting.get(sheet) ?? []).map(({ chart, alt, from, to, size }, i): SheetChart => {
      // A chart over cells stays over these cells, whatever their size here
      const wide = to ? between(from.col, from.dx, Math.max(from.col, to.col), to.dx, width) : (size?.width ?? 0);
      const high = to ? between(from.row, from.dy, Math.max(from.row, to.row), to.dy, height) : (size?.height ?? 0);
      const [col, dx] = walk(Math.min(from.col, cols - 1), from.dx, width, cols);
      const [row, dy] = walk(Math.min(from.row, rows - 1), from.dy, height, rows);
      const anchor: ChartAnchor = { row, col, dx, dy, width: clamp(wide, DEFAULT_CHART_SIZE.width), height: clamp(high, DEFAULT_CHART_SIZE.height) };
      return { id: `chart${i + 1}`, ...chart, ...(alt ? { alt } : {}), anchor };
    });
    if (charts.length > 0) sheet.out.charts = charts;
  },
};
