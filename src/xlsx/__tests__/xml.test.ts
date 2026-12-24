import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { XlsxError } from '../errors.js';
import { Pace } from '../pace.js';
import { XmlReader, child, decodeXString, parseXml as parse, relationAttr, xmlText } from '../read/xml.js';
import { encodeXString, textElement } from '../write/xml.js';
import { element, escapeText } from '../xml.js';

const parseXml = (text: string) => parse(text, new Pace());

describe('reading XML', () => {
  it('gives tags, attributes and text by local name', async () => {
    const root = await parseXml('\ufeff<?xml version="1.0"?>\n<!-- a > b --><x:a xmlns:x="u" one = "1" x:two=\'"2"\'>\r\n t&lt;&#65;&#x42;<b/><![CDATA[<&]]></x:a>\n');
    expect(root).toMatchObject({ name: 'a', attrs: { one: '1', 'x:two': '"2"' }, text: '\n t<AB<&', children: [{ name: 'b' }] });
    expect(relationAttr((await parseXml('<a xmlns:q="u" id="1" q:id="rId4"/>')).attrs)).toBe('rId4');
  });

  it('has no names that mean something to JavaScript', async () => {
    const { attrs } = await parseXml('<a __proto__="1" constructor="2"/>');
    expect(Object.getPrototypeOf(attrs)).toBeNull();
    expect(attrs.constructor).toBe('2');
  });

  it('takes what is written for newer versions, else the fallback', async () => {
    const choice = '<a><mc:AlternateContent><mc:Choice Requires="x"><b/></mc:Choice><mc:Fallback><c/></mc:Fallback></mc:AlternateContent></a>';
    expect((await parseXml(choice)).children.map((c) => c.name)).toEqual(['b']);
    expect((await parseXml('<a><mc:AlternateContent><mc:Fallback><c/></mc:Fallback></mc:AlternateContent></a>')).children.map((c) => c.name)).toEqual(['c']);
  });

  it('skips an element', async () => {
    const reader = new XmlReader('<a><b><c>x</c></b><d/></a>', new Pace());
    reader.next();
    reader.next();
    await reader.leave();
    expect([reader.next(), reader.name]).toEqual(['open', 'd']);
  });

  it.each([
    '', '<a>', '<a></b>', '<a><b></a></b>', '<a b></a>', '<a b=c/>', '<a b="1/>', 'text', '<a/>text', '<a/><b/>', '<a>&unknown;</a>', '<a>& </a>', '<a>&#0;</a>', '<a>&#x110000;</a>',
    '<!DOCTYPE a [<!ENTITY b "c">]><a>&b;</a>', '<!DOCTYPE a><a/>', '<a><!-- </a>', '< a/>', `${'<a>'.repeat(300)}${'</a>'.repeat(300)}`,
  ])('refuses %j', async (text) => {
    await expect(parseXml(text)).rejects.toThrow(XlsxError);
  });

  it('reads UTF-16', async () => {
    const text = '<a>ş</a>';
    const bytes = new Uint8Array([0xff, 0xfe, ...[...text].flatMap((c) => [c.charCodeAt(0) & 255, c.charCodeAt(0) >> 8])]);
    expect((await parseXml(xmlText(bytes))).text).toBe('ş');
  });

  it('takes time in proportion to the length', async () => {
    const bad = ['<a>'.repeat(200) + '&'.repeat(200_000), `<a ${'b '.repeat(100_000)}`, `<a>${'&#1'.repeat(100_000)}`, '<'.repeat(200_000), `<a>${'<![CDATA['.repeat(50_000)}`];
    const start = Date.now();
    for (const text of bad) await expect(parseXml(text)).rejects.toThrow(XlsxError);
    expect(Date.now() - start).toBeLessThan(1000);
  });
});

describe('writing XML', () => {
  it('gives back any text', async () => {
    await fc.assert(
      fc.asyncProperty(fc.fullUnicodeString(), async (text) => {
        const xml = element('a', { b: encodeXString(text) }, textElement('c', encodeXString(text)));
        const root = await parseXml(xml);
        expect(decodeXString(root.attrs.b)).toBe(text);
        expect(decodeXString(child(root, 'c')!.text)).toBe(text);
      })
    );
  });

  it('keeps characters XML cannot have, and text that looks like it does', () => {
    expect(encodeXString('a\u0007b_x0007_\r')).toBe('a_x0007_b_x005F_x0007__x000D_');
    expect(decodeXString('a_x0007_b_x005F_x0007_')).toBe('a\u0007b_x0007_');
    expect(encodeXString('\ud800x\udc00')).toBe('_xD800_x_xDC00_');
    expect(escapeText('a\u0001\ud800<')).toBe('a&lt;');
  });

  it('writes attributes that are there', () => {
    expect(element('a', { b: undefined, c: true, d: 0, e: '"\n' })).toBe('<a c="1" d="0" e="&quot;&#10;"/>');
    expect(textElement('t', ' x')).toBe('<t xml:space="preserve"> x</t>');
  });
});
