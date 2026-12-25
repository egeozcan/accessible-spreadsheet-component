/** The language a format code names in `[$-41F]`, `[$€-407]` or `[$-tr-TR]`. */

/** Windows language ids Excel writes, by their low 10 bits (the language without its region). */
const LANGUAGES: Readonly<Record<number, string>> = {
  0x01: 'ar', 0x02: 'bg', 0x03: 'ca', 0x04: 'zh', 0x05: 'cs', 0x06: 'da', 0x07: 'de', 0x08: 'el', 0x09: 'en', 0x0a: 'es',
  0x0b: 'fi', 0x0c: 'fr', 0x0d: 'he', 0x0e: 'hu', 0x0f: 'is', 0x10: 'it', 0x11: 'ja', 0x12: 'ko', 0x13: 'nl', 0x14: 'no',
  0x15: 'pl', 0x16: 'pt', 0x18: 'ro', 0x19: 'ru', 0x1a: 'hr', 0x1b: 'sk', 0x1c: 'sq', 0x1d: 'sv', 0x1e: 'th', 0x1f: 'tr',
  0x20: 'ur', 0x21: 'id', 0x22: 'uk', 0x23: 'be', 0x24: 'sl', 0x25: 'et', 0x26: 'lv', 0x27: 'lt', 0x29: 'fa', 0x2a: 'vi',
  0x2b: 'hy', 0x2c: 'az', 0x2d: 'eu', 0x2f: 'mk', 0x36: 'af', 0x37: 'ka', 0x38: 'fo', 0x39: 'hi', 0x3e: 'ms', 0x3f: 'kk',
};

/**
 * The language tag of what follows the `-` in a `[$…]` part: a Windows
 * language id in hexadecimal (its high bits, for digits and calendars, are
 * ignored) or a BCP-47 tag. Undefined for the ids that mean the reader's own
 * settings (`F800`, `F400`, `x-sysdate`) and for ones not known.
 */
export function languageOf(id: string): string | undefined {
  const text = id.split(',')[0].trim();
  if (/^[0-9a-f]{1,8}$/i.test(text)) {
    const lcid = parseInt(text, 16) & 0xffff;
    return lcid >= 0xf000 ? undefined : LANGUAGES[lcid & 0x3ff];
  }
  return /^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i.test(text) ? text : undefined;
}
