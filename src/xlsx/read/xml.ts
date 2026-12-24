/**
 * Reads XML as Office files use it: a pull tokenizer over a string. No DTD
 * (a file with one is refused, so there are no entities to expand but the
 * five built-in ones and character references), and no namespace
 * resolution: Office writes the same local names whatever prefix a producer
 * picks, so elements are known by their local name.
 */
import { damaged, tooLarge } from '../errors.js';
import { decodeText } from '../platform.js';
import type { Pace } from '../pace.js';
import { type Budget, COST } from './budget.js';

/** Attributes by name, with the prefix as written. Has no prototype, so any name is just a name. */
export type XmlAttributes = Readonly<Record<string, string>>;

/** An element read as a whole. */
export interface XmlNode {
  /** Without its prefix */
  readonly name: string;
  readonly attrs: XmlAttributes;
  readonly children: readonly XmlNode[];
  /** The text directly in it */
  readonly text: string;
}

const MAX_DEPTH = 256;
/** No element of Office has a tenth of them */
const MAX_ATTRIBUTES = 1000;
const NOTHING: readonly XmlNode[] = [];
const NO_ATTRIBUTES: XmlAttributes = Object.freeze(Object.create(null) as Record<string, string>);
const ENTITIES: ReadonlyMap<string, string> = new Map([['lt', '<'], ['gt', '>'], ['amp', '&'], ['quot', '"'], ['apos', "'"]]);

const isSpace = (code: number) => code === 32 || code === 10 || code === 13 || code === 9;

/** A text put together from any number of pieces, without holding them all: one that grows by a character at a time takes many times its length. */
class Pieces {
  private readonly _done: string[] = [];
  private _last: string[] = [];

  add(...pieces: string[]): void {
    if (this._last.push(...pieces) < 4096) return;
    this._done.push(this._last.join(''));
    this._last = [];
  }

  join(): string {
    return this._done.join('') + this._last.join('');
  }
}

function unescape(text: string): string {
  let at = text.indexOf('&');
  if (at < 0) return text;
  const out = new Pieces();
  let last = 0;
  while (at >= 0) {
    const end = text.indexOf(';', at);
    if (end < 0 || end - at > 12) throw damaged('its XML has a "&" that starts nothing');
    const name = text.slice(at + 1, end);
    let value = ENTITIES.get(name);
    if (value === undefined && name.startsWith('#')) {
      const code = /^#x[0-9a-fA-F]+$/.test(name) ? parseInt(name.slice(2), 16) : /^#[0-9]+$/.test(name) ? parseInt(name.slice(1), 10) : -1;
      if (code > 0 && code <= 0x10ffff) value = String.fromCodePoint(code);
    }
    if (value === undefined) throw damaged(`its XML has an unknown entity "${name}"`);
    out.add(text.slice(last, at), value);
    last = end + 1;
    at = text.indexOf('&', last);
  }
  out.add(text.slice(last));
  return out.join();
}

function lineEnds(text: string): string {
  let at = text.indexOf('\r');
  if (at < 0) return text;
  const out = new Pieces();
  let last = 0;
  for (; at >= 0; at = text.indexOf('\r', last)) {
    out.add(text.slice(last, at), '\n');
    last = text.charCodeAt(at + 1) === 10 ? at + 2 : at + 1;
  }
  out.add(text.slice(last));
  return out.join();
}

function localName(name: string): string {
  return name.slice(name.indexOf(':') + 1);
}

/** The text of an XML part, by its byte order mark, else UTF-8 (the only two encodings Office reads). */
export function xmlText(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return decodeText(bytes, 'utf-16le');
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return decodeText(bytes, 'utf-16be');
  return decodeText(bytes);
}

export type XmlEvent = 'open' | 'close' | 'text' | 'end';

/**
 * Reads XML from start to end, one tag or text at a time, in one pass. An
 * element without content gives `open` and then `close`, like any other.
 */
export class XmlReader {
  /** The local name of the tag at hand */
  name = '';
  attrs: XmlAttributes = NO_ATTRIBUTES;
  /** The text at hand, entities resolved */
  text = '';
  /** Offset of what is next, for telling how far it is */
  at = 0;
  private readonly _open: string[] = [];
  private _closing = false;
  /** Whether what is read is of no use: no text and no attributes are made then */
  private _bare = false;
  /** What the attributes at hand take */
  private _weight = 0;

  /** @param _budget - What elements that are kept (`node()`) are counted in */
  constructor(
    readonly source: string,
    private readonly _budget: Budget
  ) {
    // A byte order mark that decoding left
    if (source.charCodeAt(0) === 0xfeff) this.at = 1;
  }

  /** How many elements are open. */
  get depth(): number {
    return this._open.length;
  }

  next(): XmlEvent {
    if (this._closing) {
      this._closing = false;
      return this._close(this._open[this._open.length - 1]);
    }
    const { source } = this;
    for (;;) {
      if (this.at >= source.length) {
        if (this._open.length > 0) throw damaged('its XML ends early');
        return 'end';
      }
      const tag = source.indexOf('<', this.at);
      if (tag !== this.at) {
        const end = tag < 0 ? source.length : tag;
        const raw = source.slice(this.at, end);
        this.at = end;
        if (this._open.length === 0) {
          if (raw.trim() !== '') throw damaged('its XML has text outside of an element');
          continue;
        }
        this.text = this._bare ? '' : unescape(lineEnds(raw));
        return 'text';
      }
      const next = source.charCodeAt(tag + 1);
      if (next === 63 /* ? */) this.at = this._after('?>', tag + 2);
      else if (next === 33 /* ! */) {
        if (source.startsWith('<!--', tag)) this.at = this._after('-->', tag + 4);
        else if (source.startsWith('<![CDATA[', tag)) {
          const end = this._after(']]>', tag + 9);
          this.text = this._bare ? '' : lineEnds(source.slice(tag + 9, end - 3));
          this.at = end;
          return 'text';
        } else throw damaged('its XML has a document type, which is not allowed');
      } else if (next === 47 /* / */) {
        const end = source.indexOf('>', tag);
        if (end < 0) throw damaged('its XML ends early');
        const name = source.slice(tag + 2, end).trim();
        this.at = end + 1;
        return this._close(name);
      } else {
        this._readTag(tag + 1);
        return 'open';
      }
    }
  }

  private _after(mark: string, from: number): number {
    const end = this.source.indexOf(mark, from);
    if (end < 0) throw damaged('its XML ends early');
    return end + mark.length;
  }

  private _close(name: string): XmlEvent {
    if (this._open.pop() !== name) throw damaged('its XML has tags that don\'t match');
    this.name = localName(name);
    return 'close';
  }

  private _readTag(start: number): void {
    const { source } = this;
    let at = start;
    const word = (): string => {
      const from = at;
      for (; at < source.length; at++) {
        const c = source.charCodeAt(at);
        // > / = or space
        if (c === 62 || c === 47 || c === 61 || isSpace(c)) break;
      }
      return source.slice(from, at);
    };
    const name = word();
    if (name === '') throw damaged('its XML has a "<" that starts nothing');
    let attrs: Record<string, string> | null = null;
    let count = 0;
    let closing = false;
    for (;;) {
      while (isSpace(source.charCodeAt(at))) at++;
      const c = source.charCodeAt(at);
      if (c === 62) {
        at++;
        break;
      }
      if (c === 47 && source.charCodeAt(at + 1) === 62) {
        at += 2;
        closing = true;
        break;
      }
      const key = word();
      while (isSpace(source.charCodeAt(at))) at++;
      if (key === '' || source.charCodeAt(at) !== 61) throw damaged(at >= source.length ? 'its XML ends early' : 'its XML has a tag that is not valid');
      at++;
      while (isSpace(source.charCodeAt(at))) at++;
      const quote = source[at];
      const end = quote === '"' || quote === "'" ? source.indexOf(quote, at + 1) : -1;
      if (end < 0) throw damaged('its XML has a tag that is not valid');
      if (++count > MAX_ATTRIBUTES) throw tooLarge(`a tag "${name.slice(0, 100)}" with more than ${MAX_ATTRIBUTES} attributes`);
      if (!this._bare) {
        attrs ??= Object.create(null) as Record<string, string>;
        attrs[key] = unescape(source.slice(at + 1, end));
      }
      at = end + 1;
    }
    this.at = at;
    this.name = localName(name);
    this.attrs = attrs ?? NO_ATTRIBUTES;
    this._weight = attrs ? COST.attributes + count * COST.attribute + at - start : 0;
    if (this._open.push(name) > MAX_DEPTH) throw damaged('its XML is nested too deeply');
    this._closing = closing;
  }

  /**
   * The element whose `open` was just read, with everything in it.
   *
   * @param only - Which elements in it are of use: of the others there is no more than their names and attributes
   */
  node(only?: readonly string[]): XmlNode {
    const { name, attrs } = this;
    this._budget.spend(COST.node + this._weight);
    let children: XmlNode[] | undefined;
    let text = '';
    for (;;) {
      const event = this.next();
      if (event === 'close') break;
      if (event === 'text') text = this.append(text);
      else (children ??= []).push(only && !only.includes(this.name) && this.name !== 'AlternateContent' ? this.outline() : this.node());
    }
    this._budget.spend(text.length);
    return { name, attrs, children: !children ? NOTHING : children.some((c) => c.name === 'AlternateContent') ? children.flatMap(alternative) : children, text };
  }

  /** The element whose `open` was just read, without what is in it. */
  outline(): XmlNode {
    const { name, attrs } = this;
    this._budget.spend(COST.node + this._weight);
    this.skip();
    return { name, attrs, children: NOTHING, text: '' };
  }

  /** The text at hand after what is there already: comments and the like can cut one into any number of pieces. */
  append(before: string): string {
    if (before === '') return this.text;
    this._budget.spend(COST.text + this.text.length);
    return before + this.text;
  }

  /** Go past the element whose `open` was just read. */
  skip(): void {
    this._pass(this.depth - 1, Infinity);
  }

  /** The same for one that may be as large as the file. */
  async leave(pace: Pace): Promise<void> {
    const depth = this.depth - 1;
    while (!this._pass(depth, 10_000)) if (pace.due) await pace.pause();
  }

  /** Go through the elements in the one whose `open` was just read. `visit` is called at the `open` of each, and has to read or leave it. */
  async inside(pace: Pace, visit: () => Promise<void> | void): Promise<void> {
    const { depth } = this;
    for (;;) {
      const event = this.next();
      if (this.depth < depth) return;
      if (event !== 'open') continue;
      await visit();
      if (pace.due) await pace.pause();
    }
  }

  /** Read on, but no more than so many tags and texts. Whether so few elements are open then. */
  private _pass(depth: number, most: number): boolean {
    this._bare = true;
    for (let i = 0; i < most && this.depth > depth; i++) this.next();
    this._bare = false;
    return this.depth <= depth;
  }
}

/**
 * Of `mc:AlternateContent`, what is written for newer versions, without
 * asking for which: where we can't read it, what it is gets reported.
 */
export function alternative(node: XmlNode): readonly XmlNode[] {
  if (node.name !== 'AlternateContent') return [node];
  return (child(node, 'Choice') ?? child(node, 'Fallback'))?.children ?? [];
}

/** The document element of an XML part. For `only` see `XmlReader.node()`. */
export function parseXml(text: string, budget: Budget, only?: readonly string[]): XmlNode {
  const reader = new XmlReader(text, budget);
  if (reader.next() !== 'open') throw damaged('a part of it is empty');
  const root = reader.node(only);
  if (reader.next() !== 'end') throw damaged('its XML has more than one root');
  return root;
}

/** Of elements with many others in them, those by name: the same one can be asked over and over */
const byName = new WeakMap<XmlNode, Map<string, XmlNode[]>>();

function index(node: XmlNode): Map<string, XmlNode[]> {
  let names = byName.get(node);
  if (!names) {
    byName.set(node, (names = new Map()));
    for (const c of node.children) {
      const same = names.get(c.name);
      if (same) same.push(c);
      else names.set(c.name, [c]);
    }
  }
  return names;
}

export function child(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined;
  return node.children.length > 50 ? index(node).get(name)?.[0] : node.children.find((c) => c.name === name);
}

export function children(node: XmlNode | undefined, name: string): readonly XmlNode[] {
  if (!node) return NOTHING;
  return node.children.length > 50 ? (index(node).get(name) ?? NOTHING) : node.children.filter((c) => c.name === name);
}

/** The descendant along a path of names. */
export function descend(node: XmlNode | undefined, ...path: string[]): XmlNode | undefined {
  return path.reduce<XmlNode | undefined>((at, name) => child(at, name), node);
}

/** An attribute of the relationships namespace (`r:id`), whatever its prefix. */
export function relationAttr(attrs: XmlAttributes, name = 'id'): string | undefined {
  for (const key in attrs) if (key.includes(':') && !key.startsWith('xml') && localName(key) === name) return attrs[key];
  return undefined;
}

export function boolAttr(value: string | undefined, fallback = false): boolean {
  return value === undefined ? fallback : value === '1' || value === 'true' || value === 'on';
}

export function numberAttr(value: string | undefined): number | undefined {
  if (value === undefined || value.trim() === '') return undefined;
  const n = Number(value);
  return Number.isFinite(n) ? n : undefined;
}

/** A whole number from 0, or undefined. */
export function indexAttr(value: string | undefined): number | undefined {
  const n = numberAttr(value);
  return n !== undefined && Number.isInteger(n) && n >= 0 ? n : undefined;
}

/** Characters XML can't hold are written `_x0007_`, and so is an underscore that would look like it. */
export function decodeXString(text: string): string {
  let at = text.indexOf('_x');
  if (at < 0) return text;
  const out = new Pieces();
  let last = 0;
  while (at >= 0) {
    const hex = /^_x([0-9A-Fa-f]{4})_/.exec(text.slice(at, at + 7))?.[1];
    if (hex !== undefined) {
      out.add(text.slice(last, at), String.fromCharCode(parseInt(hex, 16)));
      last = at + 7;
    }
    at = text.indexOf('_x', hex === undefined ? at + 2 : last);
  }
  if (last === 0) return text;
  out.add(text.slice(last));
  return out.join();
}
