/**
 * XML as Office files use it: a pull tokenizer over a string and an escaping
 * writer. No DTD (a file with one is refused, so there are no entities to
 * expand but the five built-in ones and character references), and no
 * namespace resolution: Office writes the same local names whatever prefix
 * a producer picks, so elements are known by their local name.
 */
import { damaged } from './errors.js';
import { decodeText } from './platform.js';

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
const NO_ATTRIBUTES: XmlAttributes = Object.freeze(Object.create(null) as Record<string, string>);
const ENTITIES: ReadonlyMap<string, string> = new Map([['lt', '<'], ['gt', '>'], ['amp', '&'], ['quot', '"'], ['apos', "'"]]);

const isSpace = (code: number) => code === 32 || code === 10 || code === 13 || code === 9;

function unescape(text: string): string {
  let at = text.indexOf('&');
  if (at < 0) return text;
  let out = '';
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
    out += text.slice(last, at) + value;
    last = end + 1;
    at = text.indexOf('&', last);
  }
  return out + text.slice(last);
}

const lineEnds = (text: string) => (text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text);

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

  constructor(readonly source: string) {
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
        this.text = unescape(lineEnds(raw));
        return 'text';
      }
      const next = source.charCodeAt(tag + 1);
      if (next === 63 /* ? */) this.at = this._after('?>', tag + 2);
      else if (next === 33 /* ! */) {
        if (source.startsWith('<!--', tag)) this.at = this._after('-->', tag + 4);
        else if (source.startsWith('<![CDATA[', tag)) {
          const end = this._after(']]>', tag + 9);
          this.text = lineEnds(source.slice(tag + 9, end - 3));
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
      attrs ??= Object.create(null) as Record<string, string>;
      attrs[key] = unescape(source.slice(at + 1, end));
      at = end + 1;
    }
    this.at = at;
    this.name = localName(name);
    this.attrs = attrs ?? NO_ATTRIBUTES;
    this._open.push(name);
    this._closing = closing;
  }

  /** The element whose `open` was just read, with everything in it. */
  node(): XmlNode {
    return this._node(0);
  }

  private _node(depth: number): XmlNode {
    if (depth > MAX_DEPTH) throw damaged('its XML is nested too deeply');
    const { name, attrs } = this;
    const children: XmlNode[] = [];
    let text = '';
    for (;;) {
      const event = this.next();
      if (event === 'close') break;
      if (event === 'text') text += this.text;
      else children.push(this._node(depth + 1));
    }
    return { name, attrs, children: children.some((c) => c.name === 'AlternateContent') ? children.flatMap(alternative) : children, text };
  }

  /** Go past the element whose `open` was just read. */
  skip(): void {
    const depth = this.depth - 1;
    while (this.depth > depth) this.next();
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

/** The document element of an XML part. */
export function parseXml(text: string): XmlNode {
  const reader = new XmlReader(text);
  if (reader.next() !== 'open') throw damaged('a part of it is empty');
  const root = reader.node();
  if (reader.next() !== 'end') throw damaged('its XML has more than one root');
  return root;
}

export function child(node: XmlNode | undefined, name: string): XmlNode | undefined {
  return node?.children.find((c) => c.name === name);
}

export function children(node: XmlNode | undefined, name: string): XmlNode[] {
  return node?.children.filter((c) => c.name === name) ?? [];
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

// ─── Text in Office files (ST_Xstring) ──────────────────

/** Characters XML can't hold are written `_x0007_`, and so is an underscore that would look like it. */
export function decodeXString(text: string): string {
  return text.includes('_x') ? text.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))) : text;
}

const NOT_XML = /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]|_(?=x[0-9A-Fa-f]{4}_)/g;

export function encodeXString(text: string): string {
  return text.replace(NOT_XML, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);
}

// ─── Writing ────────────────────────────────────────────

/** Text as XML content; characters XML can't have are left out (use `encodeXString` first to keep them). */
export function escapeText(text: string): string {
  if (!/[&<>\r\u0000-\u0008\u000b-\u001f\ufffe\uffff\ud800-\udfff]/.test(text)) return text;
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\r/g, '&#13;')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, '');
}

export function escapeAttribute(text: string): string {
  return escapeText(text).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
}

/** What an element may be given: attributes that are undefined are left out, true and false are 1 and 0. */
export type AttributeValues = Record<string, string | number | boolean | undefined>;

export function attributes(values: AttributeValues): string {
  let out = '';
  for (const key in values) {
    const value = values[key];
    if (value === undefined) continue;
    out += ` ${key}="${typeof value === 'string' ? escapeAttribute(value) : typeof value === 'boolean' ? (value ? 1 : 0) : value}"`;
  }
  return out;
}

/** An element; `content` is XML, not text. */
export function element(name: string, attrs: AttributeValues = {}, content = ''): string {
  return content === '' ? `<${name}${attributes(attrs)}/>` : `<${name}${attributes(attrs)}>${content}</${name}>`;
}

/** An element with text in it, its spaces kept. */
export function textElement(name: string, text: string, attrs: AttributeValues = {}): string {
  const space = /^\s|\s$|\n/.test(text) ? { 'xml:space': 'preserve' } : {};
  return `<${name}${attributes({ ...attrs, ...space })}>${escapeText(text)}</${name}>`;
}

export const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
