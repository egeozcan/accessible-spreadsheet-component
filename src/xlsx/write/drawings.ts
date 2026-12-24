/** Writes what lies over the cells of a sheet, `xl/drawings/drawing1.xml`: charts and slicers. */
import type { ChartAnchor } from '../../types.js';
import { hasLine } from '../../utils/line-ranges.js';
import { SLICER } from '../slicers.js';
import { USUAL_HEIGHT } from '../sizes.js';
import { GRID_COLUMN, pixelsToEmu, pointsToPixels } from '../units.js';
import { placeOfCell } from '../memo.js';
import { attributes, element } from '../xml.js';
import { WORK } from '../budget.js';
import type { SheetWriting } from './sheet.js';
import { writeChart } from './charts.js';
import { NS } from './package.js';
import { encodeXString } from './xml.js';

const place = (name: string, col: number, dx: number, row: number, dy: number) =>
  `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>${pixelsToEmu(dx)}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${pixelsToEmu(dy)}</xdr:rowOff></xdr:${name}>`;

/** A frame around something drawn from another part. */
const frame = (id: number, name: string, alt: string | undefined, size: string, uri: string, content: string) =>
  `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr${attributes({ id, name, descr: alt })}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
  `<xdr:xfrm><a:off x="0" y="0"/>${size}</xdr:xfrm><a:graphic><a:graphicData uri="${uri}">${content}</a:graphicData></a:graphic></xdr:graphicFrame>`;

/** The lower right corner of a box, over the cells as Excel shows them: it wants one for slicers. */
async function corner({ sheet, rows, book }: SheetWriting, { row, col, dx, dy, width, height }: ChartAnchor): Promise<string> {
  const { colWidths = {}, rowHeights = {}, hiddenCols = [], defaultColWidth = GRID_COLUMN, defaultRowHeight = pointsToPixels(USUAL_HEIGHT) } = sheet;
  const walk = async (from: number, distance: number, sizeOf: (i: number) => number, count: number): Promise<[number, number]> => {
    let at = from;
    let left = distance;
    // Past the end of the sheet every row and column is as they usually are
    for (let size = sizeOf(at); left > size && at < count + 1000; size = sizeOf(at)) {
      if (book.pace.step()) await book.pace.pause();
      left -= size;
      at++;
    }
    return [at, Math.min(left, sizeOf(at))];
  };
  const [toCol, right] = await walk(col, dx + width, (i) => (hasLine(hiddenCols, i) ? 0 : (colWidths[i] ?? defaultColWidth)), sheet.cols);
  const [toRow, bottom] = await walk(row, dy + height, (i) => (rows.get(i)?.hidden ? 0 : (rowHeights[i] ?? defaultRowHeight)), sheet.rows);
  return place('to', toCol, right, toRow, bottom);
}

export async function writeDrawings(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { pkg } = book;
  let frames = '';
  let count = 0;
  let path = '';
  const parts: string[] = [];
  await book.pace.each(sheet.charts ?? [], async (chart) => {
    const content = await writeChart(chart, target);
    if (content === null) {
      target.add('charts', { name: chart.title });
      return;
    }
    path ||= pkg.path('xl/drawings/drawing#.xml');
    const part = pkg.path('xl/charts/chart#.xml');
    await pkg.add(part, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', content);
    if (book.whole) parts.push(target.text(content));
    const id = pkg.relate(path, 'chart', part);
    count++;
    target.placed('charts', chart.id, placeOfCell(chart.anchor));
    const { row, col, dx, dy, width, height } = chart.anchor;
    frames += target.text(
      `<xdr:oneCellAnchor>${place('from', col, dx, row, dy)}${element('xdr:ext', { cx: pixelsToEmu(width), cy: pixelsToEmu(height) })}` +
      frame(count + 1, `Chart ${count}`, chart.alt, '<a:ext cx="0" cy="0"/>', NS.c, `<c:chart xmlns:c="${NS.c}" xmlns:r="${NS.r}" r:id="${id}"/>`) +
      '<xdr:clientData/></xdr:oneCellAnchor>'
    );
  }, WORK.part);
  await book.pace.each(target.slicers, async ({ name, anchor }) => {
    path ||= pkg.path('xl/drawings/drawing#.xml');
    count++;
    const { row, col, dx, dy, width, height } = anchor;
    const size = element('a:ext', { cx: pixelsToEmu(width), cy: pixelsToEmu(height) });
    // Programs without slicers show the fallback: a box that says what is missing
    frames += target.text(
      `<xdr:twoCellAnchor editAs="oneCell">${place('from', col, dx, row, dy)}${await corner(target, anchor)}` +
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15">' +
      frame(count + 1, encodeXString(name), undefined, size, SLICER, `<sle:slicer xmlns:sle="${SLICER}"${attributes({ name: encodeXString(name) })}/>`) +
      `</mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/>${size}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
      '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr>' +
      '<a:t>This is a table slicer. It works in Excel 2013 and later.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>'
    );
  });
  if (count === 0) return;
  const xml = element('xdr:wsDr', { 'xmlns:xdr': NS.xdr, 'xmlns:a': NS.a }, frames);
  await pkg.add(path, 'application/vnd.openxmlformats-officedocument.drawing+xml', xml);
  // In the order they are read
  target.relatedPart(xml, ...parts);
  target.element('drawing', element('drawing', { 'r:id': target.relate('drawing', path) }));
}
