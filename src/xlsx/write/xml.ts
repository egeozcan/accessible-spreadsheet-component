/** Text in Office files (ST_Xstring), and elements with text. */
import { type AttributeValues, attributes, escapeText } from '../xml.js';

const NOT_XML = /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]|_(?=x[0-9A-Fa-f]{4}_)/g;

export function encodeXString(text: string): string {
  return text.replace(NOT_XML, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);
}

/** An element with text in it, its spaces kept. */
export function textElement(name: string, text: string, attrs: AttributeValues = {}): string {
  const space = /^\s|\s$|\n/.test(text) ? { 'xml:space': 'preserve' } : {};
  return `<${name}${attributes({ ...attrs, ...space })}>${escapeText(text)}</${name}>`;
}
