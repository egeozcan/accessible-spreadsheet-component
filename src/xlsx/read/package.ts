/** Reads the parts of an Office file and the relationships between them. */
import { relationsPath } from '../package.js';
import type { ZipReader } from './zip.js';
import { Budget, COST } from './budget.js';
import { type XmlNode, children, parseXml, xmlText } from './xml.js';

/** A relationship of a part to another, `target` as the path in the archive. */
export interface Relation {
  id: string;
  /** The last part of its type: `worksheet`, `styles`, `table`, … */
  type: string;
  target: string;
  external: boolean;
}

const byId = new WeakMap<readonly Relation[], Map<string, Relation>>();

/** The relationship to a part of the file with an id. */
export function relationById(relations: readonly Relation[], id: string | undefined): Relation | undefined {
  if (id === undefined) return undefined;
  let ids = byId.get(relations);
  if (!ids) {
    byId.set(relations, (ids = new Map()));
    for (const relation of relations) if (!relation.external && !ids.has(relation.id)) ids.set(relation.id, relation);
  }
  return ids.get(id);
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

export class PackageReader {
  /** Parts that were read or are known not to matter; the others are reported */
  readonly seen = new Set<string>();
  /** One for all parts */
  readonly budget = new Budget();
  private readonly _relations = new Map<string, Promise<Relation[]>>();

  constructor(readonly zip: ZipReader) {}

  /** Say that a part was dealt with. */
  mark(path: string): void {
    this.seen.add(path.toLowerCase());
  }

  /** Say so of a part and of what belongs to it. */
  async markAll(path: string, depth = 0): Promise<void> {
    this.mark(path);
    if (depth > 4) return;
    for (const { target, external } of await this.relations(path)) if (!external && !this.seen.has(target.toLowerCase())) await this.markAll(target, depth + 1);
  }

  /** The text of an XML part, or null when there is none. */
  async text(path: string): Promise<string | null> {
    this.mark(path);
    const bytes = await this.zip.read(path);
    return bytes && xmlText(bytes);
  }

  /** The document element of an XML part, or null when there is none. For `only` see `XmlReader.node()`. */
  async xml(path: string, only?: readonly string[]): Promise<XmlNode | null> {
    const text = await this.text(path);
    return text === null ? null : this.parse(text, only);
  }

  parse(text: string, only?: readonly string[]): XmlNode {
    return parseXml(text, this.budget, only);
  }

  /** The relationships of a part; of the package itself for `''`. */
  relations(part: string): Promise<Relation[]> {
    let found = this._relations.get(part);
    if (!found) this._relations.set(part, (found = this._readRelations(part)));
    return found;
  }

  private async _readRelations(part: string): Promise<Relation[]> {
    const root = await this.xml(relationsPath(part), []);
    return children(root ?? undefined, 'Relationship').flatMap(({ attrs }) => {
      const external = attrs.TargetMode === 'External';
      if (attrs.Id === undefined || attrs.Target === undefined) return [];
      this.budget.spend(COST.item);
      const type = attrs.Type ?? '';
      return [{ id: attrs.Id, type: type.slice(type.lastIndexOf('/') + 1), target: external ? attrs.Target : resolvePath(part, attrs.Target), external }];
    });
  }

  /** Parts nobody asked for. */
  unseen(): string[] {
    return this.zip.names.filter((name) => !this.seen.has(name.toLowerCase()));
  }
}
