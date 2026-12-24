/** `xl/metadata.xml`: tells dynamic array formulas from the array formulas of older versions of Excel. */
import { type XmlNode, child, children, descend, indexAttr } from './xml.js';

/** What of `<metadata>` is read */
export const METADATA = ['metadataTypes', 'futureMetadata', 'cellMetadata'];

/** The values of `cm` that mark a dynamic array formula. */
export function dynamicMetadata(root: XmlNode | null): Set<number> {
  const out = new Set<number>();
  if (!root) return out;
  const type = children(child(root, 'metadataTypes'), 'metadataType').findIndex((t) => t.attrs.name === 'XLDAPR') + 1;
  if (type === 0) return out;
  const future = children(root, 'futureMetadata').find((f) => f.attrs.name === 'XLDAPR');
  const dynamic = children(future, 'bk').map((bk) => descend(bk, 'extLst', 'ext', 'dynamicArrayProperties')?.attrs.fDynamic === '1');
  children(child(root, 'cellMetadata'), 'bk').forEach((bk, i) => {
    const mark = children(bk, 'rc').find((rc) => indexAttr(rc.attrs.t) === type);
    if (mark && dynamic[indexAttr(mark.attrs.v) ?? -1]) out.add(i + 1);
  });
  return out;
}
