/** Reads the parts of an Office file and the relationships between them. */
import { relationsPath } from '../package.js';
import type { Pace } from '../pace.js';
import type { ZipReader } from './zip.js';
import { COST, WORK } from '../budget.js';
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
    // Bound: once over relationships that were counted when they were read
    for (const relation of relations) if (!relation.external && !ids.has(relation.id)) ids.set(relation.id, relation);
  }
  return ids.get(id);
}

/** `../tables/table1.xml` seen from `xl/worksheets/sheet1.xml` */
export function resolvePath(from: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = from.split('/').slice(0, -1);
  // Bound: the length of an attribute
  for (const part of target.split('/')) {
    if (part === '..') parts.pop();
    else if (part !== '.' && part !== '') parts.push(part);
  }
  return parts.join('/');
}

export class PackageReader {
  /** Parts that were read or are known not to matter; the others are reported */
  readonly seen = new Set<string>();
  /** Those whose relationships were gone through by `markAll()` */
  private readonly _walked = new Set<string>();
  private readonly _relations = new Map<string, Promise<Relation[]>>();

  constructor(
    readonly zip: ZipReader,
    readonly pace: Pace
  ) {}

  /** Say that a part was dealt with. */
  mark(path: string): void {
    this.seen.add(path.toLowerCase());
  }

  /** Say so of a part and of what belongs to it, but for what is dealt with elsewhere. `visit` is told of each relationship first. */
  async markAll(path: string, visit?: (relation: Relation) => Promise<void>): Promise<void> {
    this.mark(path);
    // After the first time there is nothing left to mark, though a file can name the same part over and over
    if (this._walked.has(path)) return;
    this._walked.add(path);
    const next = [path];
    // Bound: each part once, as what was marked is not asked again
    for (let part = next.pop(); part !== undefined; part = next.pop()) {
      await this.pace.each(await this.relations(part), async (relation) => {
        const { target, external } = relation;
        if (external || this.seen.has(target.toLowerCase())) return;
        await visit?.(relation);
        this.mark(target);
        next.push(target);
      });
    }
  }

  /** The text of an XML part, or null when there is none. */
  async text(path: string): Promise<string | null> {
    const { pace } = this;
    this.mark(path);
    if (!this.zip.has(path)) return null;
    // The same small one can be asked for over and over
    if (pace.step(WORK.part)) await pace.pause();
    const bytes = (await this.zip.read(path, pace))!;
    const text = xmlText(bytes);
    // Whatever is cut out of it keeps all of it in memory; what isn't Latin takes two bytes for each character
    pace.budget.spend(text.length * (text.length === bytes.length ? 1 : 2));
    return text;
  }

  /** The document element of an XML part, or null when there is none. For `only` see `XmlReader.node()`. */
  async xml(path: string, only?: readonly string[]): Promise<XmlNode | null> {
    const text = await this.text(path);
    return text === null ? null : this.parse(text, only);
  }

  parse(text: string, only?: readonly string[]): Promise<XmlNode> {
    return parseXml(text, this.pace, only);
  }

  /** The relationships of a part; of the package itself for `''`. */
  relations(part: string): Promise<Relation[]> {
    let found = this._relations.get(part);
    if (!found) this._relations.set(part, (found = this._readRelations(part)));
    return found;
  }

  private async _readRelations(part: string): Promise<Relation[]> {
    const root = await this.xml(relationsPath(part), []);
    const out: Relation[] = [];
    // The folder of the part is in each path
    const folder = part.length;
    await this.pace.each(
      children(root ?? undefined, 'Relationship'),
      ({ attrs }) => {
        const external = attrs.TargetMode === 'External';
        if (attrs.Id === undefined || attrs.Target === undefined) return;
        this.pace.budget.spend(COST.item + 2 * (folder + attrs.Target.length));
        const type = attrs.Type ?? '';
        out.push({ id: attrs.Id, type: type.slice(type.lastIndexOf('/') + 1), target: external ? attrs.Target : resolvePath(part, attrs.Target), external });
      },
      1 + folder / 32
    );
    return out;
  }

  /** Parts nobody asked for. */
  unseen(): string[] {
    return this.zip.names.filter((name) => !this.seen.has(name.toLowerCase()));
  }
}
