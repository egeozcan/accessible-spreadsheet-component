/** Writes what lies over the cells of a sheet, `xl/drawings/drawing1.xml`: charts. */
import { pixelsToEmu } from '../units.js';
import { attributes, element } from '../xml.js';
import type { SheetWriting } from './sheet.js';
import { writeChart } from './charts.js';
import { NS } from './package.js';

export async function writeDrawings(target: SheetWriting): Promise<void> {
  const { sheet, book } = target;
  const { pkg } = book;
  let frames = '';
  let count = 0;
  let path = '';
  const parts: string[] = [];
  for (const chart of sheet.charts ?? []) {
    const content = writeChart(chart, target);
    if (content === null) {
      target.add('charts', { name: chart.title });
      continue;
    }
    path ||= pkg.path('xl/drawings/drawing#.xml');
    const part = pkg.path('xl/charts/chart#.xml');
    await pkg.add(part, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml', content);
    parts.push(content);
    const id = pkg.relate(path, 'chart', part);
    count++;
    const { row, col, dx, dy, width, height } = chart.anchor;
    frames +=
      `<xdr:oneCellAnchor><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>${pixelsToEmu(dx)}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${pixelsToEmu(dy)}</xdr:rowOff></xdr:from>` +
      element('xdr:ext', { cx: pixelsToEmu(width), cy: pixelsToEmu(height) }) +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr${attributes({ id: count + 1, name: `Chart ${count}`, descr: chart.alt })}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      `<a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" xmlns:r="${NS.r}" r:id="${id}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`;
  }
  if (count === 0) return;
  const xml = element('xdr:wsDr', { 'xmlns:xdr': NS.xdr, 'xmlns:a': NS.a }, frames);
  await pkg.add(path, 'application/vnd.openxmlformats-officedocument.drawing+xml', xml);
  target.related.push(xml, ...parts);
  target.element('drawing', element('drawing', { 'r:id': target.relate('drawing', path) }));
}
