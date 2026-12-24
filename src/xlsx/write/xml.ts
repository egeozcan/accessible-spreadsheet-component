/** Elements as XML text, and text in Office files (ST_Xstring). */

/** Text as XML content; characters XML can't have are left out (use `encodeXString` first to keep them). */
export function escapeText(text: string): string {
  if (!/[&<>\r\u0000-\u0008\u000b-\u001f\ufffe\uffff\ud800-\udfff]/.test(text)) return text;
  return text
    .replace(/&/g, () => '&amp;')
    .replace(/</g, () => '&lt;')
    .replace(/>/g, () => '&gt;')
    .replace(/\r/g, () => '&#13;')
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, () => '');
}

export function escapeAttribute(text: string): string {
  return escapeText(text).replace(/"/g, () => '&quot;').replace(/\n/g, () => '&#10;').replace(/\t/g, () => '&#9;');
}

/** What an element may be given: attributes that are undefined are left out, true and false are 1 and 0. */
export type AttributeValues = Record<string, string | number | boolean | undefined>;

export function attributes(values: AttributeValues): string {
  let out = '';
  // Bound: the attributes the code gives an element by name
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

const NOT_XML = /[\u0000-\u0008\u000b-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]|_(?=x[0-9A-Fa-f]{4}_)/g;

export function encodeXString(text: string): string {
  return text.replace(NOT_XML, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);
}

/** An element with text in it, its spaces kept. */
export function textElement(name: string, text: string, attrs: AttributeValues = {}): string {
  const space = /^\s|\s$|\n/.test(text) ? { 'xml:space': 'preserve' } : {};
  return `<${name}${attributes({ ...attrs, ...space })}>${escapeText(text)}</${name}>`;
}
