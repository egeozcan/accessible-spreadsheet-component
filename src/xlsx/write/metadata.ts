/** `xl/metadata.xml`: marks dynamic array formulas. */
import { NS } from './package.js';

const DYNAMIC_ARRAY = '{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}';
const XDA = 'http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray';

/** The metadata of a file with nothing in it but dynamic arrays: cells of theirs say `cm="1"`. */
export const METADATA_XML =
  `<metadata xmlns="${NS.main}" xmlns:xda="${XDA}"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>` +
  `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="${DYNAMIC_ARRAY}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>` +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';
