/** Writes the parts of an Office file and the relationships between them. */
import type { Pace } from '../pace.js';
import { XML_HEADER, element } from '../xml.js';
import { encodeUtf8 } from '../platform.js';
import { relationsPath } from '../package.js';
import type { FileBytes } from '../zip.js';
import type { ZipWriter } from './zip.js';

const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const NS = {
  main: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  r: RELATIONSHIPS,
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
  xm: 'http://schemas.microsoft.com/office/excel/2006/main',
} as const;

export class PackageWriter {
  private readonly _types = new Map<string, string>();
  private readonly _relations = new Map<string, string[]>();
  private readonly _counts = new Map<string, number>();

  constructor(
    private readonly _zip: ZipWriter,
    private readonly _pace: Pace
  ) {}

  /** The next free path for a kind of part: `xl/tables/table3.xml` for `xl/tables/table#.xml`. */
  path(pattern: string): string {
    const n = (this._counts.get(pattern) ?? 0) + 1;
    this._counts.set(pattern, n);
    return pattern.replace('#', String(n));
  }

  /**
   * Relate a part (`''`: the package) to another one.
   *
   * @param type - The relationship's type: its last part, or all of it when it isn't one of ECMA-376's
   * @returns The relationship's id
   */
  relate(from: string, type: string, target: string): string {
    const list = this._relations.get(from) ?? [];
    this._relations.set(from, list);
    const id = `rId${list.length + 1}`;
    list.push(element('Relationship', { Id: id, Type: type.includes('/') ? type : `${RELATIONSHIPS}/${type}`, Target: `/${target}` }));
    return id;
  }

  async add(path: string, contentType: string, xml: string, header = XML_HEADER): Promise<void> {
    this._types.set(path, contentType);
    await this._zip.add(path, encodeUtf8(header + xml));
    if (this._pace.due) await this._pace.pause();
  }

  /** The relationships and content types, once every part is in. */
  async finish(): Promise<FileBytes> {
    for (const [part, list] of this._relations) {
      const xml = element('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' }, list.join(''));
      await this._zip.add(relationsPath(part), encodeUtf8(XML_HEADER + xml));
    }
    const types =
      element('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' }) +
      element('Default', { Extension: 'xml', ContentType: 'application/xml' }) +
      [...this._types].map(([path, ContentType]) => element('Override', { PartName: `/${path}`, ContentType })).join('');
    await this._zip.add('[Content_Types].xml', encodeUtf8(XML_HEADER + element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, types)), true);
    return this._zip.finish();
  }
}
