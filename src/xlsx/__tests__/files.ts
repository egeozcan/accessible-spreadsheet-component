/** Files taken apart and put together again, for tests. */
import { decodeText, encodeUtf8 } from '../platform.js';
import { ZipReader } from '../read/zip.js';
import { ZipWriter } from '../write/zip.js';

const LIMITS = { entries: 1000, unpackedBytes: 1 << 28, ratio: 2000 };

/** The parts of a file as text, by path. */
export async function unpack(bytes: Uint8Array): Promise<Record<string, string>> {
  const zip = new ZipReader(bytes, LIMITS);
  const out: Record<string, string> = {};
  for (const name of zip.names) out[name] = decodeText((await zip.read(name))!);
  return out;
}

export async function pack(parts: Record<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new ZipWriter();
  for (const [name, content] of Object.entries(parts)) await zip.add(name, typeof content === 'string' ? encodeUtf8(content) : content);
  return zip.finish();
}

/** A file with parts changed, or left out where the change gives null. */
export async function changed(bytes: Uint8Array, change: (name: string, text: string) => string | null): Promise<Uint8Array> {
  const parts: Record<string, string> = {};
  for (const [name, text] of Object.entries(await unpack(bytes))) {
    const next = change(name, text);
    if (next !== null) parts[name] = next;
  }
  return pack(parts);
}

/** A file as if another program had written it: without what only we read. */
export function withoutMemo(bytes: Uint8Array): Promise<Uint8Array> {
  return changed(bytes, (name, text) => (name.startsWith('customXml/') ? null : name === 'xl/_rels/workbook.xml.rels' ? text.replace(/<Relationship [^>]*customXml[^>]*\/>/, '') : text));
}

const TYPES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

export interface SmallFile {
  /** Content of `<worksheet>`, one for each sheet */
  sheets: string[];
  /** Attributes and content of `<workbook>` after its sheets */
  workbook?: string;
  /** What comes before the sheets */
  before?: string;
  styles?: string;
  strings?: string;
  /** Parts related to the first sheet: type, path, content */
  related?: Array<[type: string, path: string, xml: string]>;
  /** Other parts by path, and relations of the workbook to them by type */
  parts?: Record<string, string>;
  relations?: Array<[type: string, path: string]>;
}

/** The least that is an Excel file, with XML of a test's own. */
export function smallFile({ sheets, workbook = '', before = '', styles, strings, related = [], parts = {}, relations = [] }: SmallFile): Promise<Uint8Array> {
  const relation = (id: string, type: string, target: string) => `<Relationship Id="${id}" Type="${type.includes('/') ? type : `${TYPES}/${type}`}" Target="/${target}"/>`;
  const list = (items: string[]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`;
  const out: Record<string, string> = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
    '_rels/.rels': list([relation('rId1', 'officeDocument', 'xl/workbook.xml')]),
    'xl/workbook.xml': `<workbook ${MAIN}>${before}<sheets>${sheets.map((_, i) => `<sheet name="Sheet${i + 1}" sheetId="${i + 1}" r:id="s${i + 1}"/>`).join('')}</sheets>${workbook}</workbook>`,
  };
  const book = sheets.map((_, i) => relation(`s${i + 1}`, 'worksheet', `xl/worksheets/sheet${i + 1}.xml`));
  sheets.forEach((xml, i) => (out[`xl/worksheets/sheet${i + 1}.xml`] = `<worksheet ${MAIN}>${xml}</worksheet>`));
  if (styles !== undefined) {
    out['xl/styles.xml'] = `<styleSheet ${MAIN}>${styles}</styleSheet>`;
    book.push(relation('st', 'styles', 'xl/styles.xml'));
  }
  if (strings !== undefined) {
    out['xl/sharedStrings.xml'] = `<sst ${MAIN}>${strings}</sst>`;
    book.push(relation('ss', 'sharedStrings', 'xl/sharedStrings.xml'));
  }
  relations.forEach(([type, path], i) => book.push(relation(`x${i + 1}`, type, path)));
  out['xl/_rels/workbook.xml.rels'] = list(book);
  if (related.length > 0) out['xl/worksheets/_rels/sheet1.xml.rels'] = list(related.map(([type, path], i) => relation(`rId${i + 1}`, type, path)));
  for (const [, path, xml] of related) out[path] = xml;
  return pack({ ...out, ...parts });
}
