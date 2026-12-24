/** The parts of an Office file: their types and the relationships between them, reading and writing. */
import type { Pace } from './pace.js';
import { encodeUtf8 } from './platform.js';
import { XML_HEADER, type XmlNode, children, element, parseXml, xmlText } from './xml.js';
import type { ZipReader, ZipWriter } from './zip.js';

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

/** A relationship of a part to another, `target` as the path in the archive. */
export interface Relation {
  id: string;
  /** The last part of its type: `worksheet`, `styles`, `table`, … */
  type: string;
  target: string;
  external: boolean;
}

/** `../tables/table1.xml` seen from `xl/worksheets/sheet1.xml` */
export function resolvePath(from: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  for (const part of target.split('/')) {
    if (part === '..') parts.pop();
    else if (part !== '.' && part !== '') parts.push(part);
  }
  return parts.join('/');
}

function relationsPath(part: string): string {
  const cut = part.lastIndexOf('/') + 1;
  return `${part.slice(0, cut)}_rels/${part.slice(cut)}.rels`;
}

export class PackageReader {
  /** Parts that were read or are known not to matter; the others are reported */
  readonly seen = new Set<string>();
  private readonly _relations = new Map<string, Promise<Relation[]>>();

  constructor(readonly zip: ZipReader) {}

  /** Say that a part was dealt with. */
  mark(path: string): void {
    this.seen.add(path.toLowerCase());
  }

  /** The text of an XML part, or null when there is none. */
  async text(path: string): Promise<string | null> {
    this.mark(path);
    const bytes = await this.zip.read(path);
    return bytes && xmlText(bytes);
  }

  async xml(path: string): Promise<XmlNode | null> {
    const text = await this.text(path);
    return text === null ? null : parseXml(text);
  }

  /** The relationships of a part; of the package itself for `''`. */
  relations(part: string): Promise<Relation[]> {
    let found = this._relations.get(part);
    if (!found) this._relations.set(part, (found = this._readRelations(part)));
    return found;
  }

  private async _readRelations(part: string): Promise<Relation[]> {
    const root = await this.xml(relationsPath(part));
    return children(root ?? undefined, 'Relationship').flatMap(({ attrs }) => {
      const external = attrs.TargetMode === 'External';
      if (attrs.Id === undefined || attrs.Target === undefined) return [];
      const type = attrs.Type ?? '';
      return [{ id: attrs.Id, type: type.slice(type.lastIndexOf('/') + 1), target: external ? attrs.Target : resolvePath(part, attrs.Target), external }];
    });
  }

  /** Parts nobody asked for. */
  unseen(): string[] {
    return this.zip.names.filter((name) => !this.seen.has(name.toLowerCase()));
  }
}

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

  async add(path: string, contentType: string, xml: string): Promise<void> {
    this._types.set(path, contentType);
    await this._zip.add(path, encodeUtf8(XML_HEADER + xml));
    if (this._pace.due) await this._pace.pause();
  }

  /** The relationships and content types, once every part is in. */
  async finish(): Promise<Uint8Array> {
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
