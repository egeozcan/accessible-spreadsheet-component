/** `xl/metadata.xml`: tells dynamic array formulas from the array formulas of older versions of Excel. */
import { NS } from './package.js';
import { type XmlNode, child, children, descend, indexAttr } from './xml.js';

const DYNAMIC_ARRAY = '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}';
const XDA = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';

/** The metadata of a file with nothing in it but dynamic arrays: cells of theirs say `cm="1"`. */
export const METADATA_XML =
  `<metadata xmlns="${NS.main}" xmlns:xda="${XDA}"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>` +
  `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="${DYNAMIC_ARRAY}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>` +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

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
