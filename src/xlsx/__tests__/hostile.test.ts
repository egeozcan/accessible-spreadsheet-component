/** Files that are not what they should be: always an `XlsxError`, soon, and nothing else. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { XlsxError, readXlsx, writeXlsx } from '../../xlsx.js';
import { encodeUtf8 } from '../platform.js';
import { changed, pack, smallFile, unpack } from './files.js';
import { richWorkbook } from './rich.js';

/** Each takes a second at most on its own; the machine may have other work */
const SLOW = 10_000;
const MORE = Number((globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env.FC_MORE) || 1;

/** The error of reading, or null when it could be read. Anything but an `XlsxError` without a cause fails. */
async function problem(bytes: Uint8Array, options = {}): Promise<XlsxError | null> {
  const start = Date.now();
  try {
    await readXlsx(bytes, options);
    return null;
  } catch (error) {
    if (!(error instanceof XlsxError)) throw error;
    // A mistake of ours, dressed up for the user
    if (error.code === 'damaged' && error.cause) throw error.cause;
    return error;
  } finally {
    expect(Date.now() - start).toBeLessThan(SLOW);
  }
}
const codeOf = async (bytes: Uint8Array, options = {}) => (await problem(bytes, options))?.code ?? null;

describe('files that are something else', () => {
  it('are told apart', async () => {
    expect(await codeOf(new Uint8Array(0))).toBe('not-a-zip');
    expect(await codeOf(encodeUtf8('a,b\n1,2'))).toBe('not-a-zip');
    expect(await codeOf(await pack({ 'word/document.xml': '<document/>' }))).toBe('not-xlsx');
    const compound = new Uint8Array(4096);
    compound.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    expect(await codeOf(compound)).toBe('xls');
    [...'EncryptedPackage'].forEach((c, i) => (compound[1024 + 2 * i] = c.charCodeAt(0)));
    expect(await codeOf(compound)).toBe('encrypted');
    const relation = (target: string) => `<Relationships><Relationship Id="a" Type="x/officeDocument" Target="${target}"/></Relationships>`;
    expect(await codeOf(await pack({ '_rels/.rels': relation('xl/workbook.bin'), 'xl/workbook.bin': 'x' }))).toBe('xlsb');
    expect(await codeOf(await pack({ '_rels/.rels': relation('word/document.xml'), 'word/document.xml': '<document/>' }))).toBe('not-xlsx');
  });

  it('say what is wrong in the language of the reader', async () => {
    const [en, tr] = [await problem(new Uint8Array(3)), await problem(new Uint8Array(3), { locale: 'tr' })];
    expect(en!.message).toBe('This is not an .xlsx file');
    expect(tr!.message).not.toBe(en!.message);
    expect(tr!.detail).toBe(en!.detail);
  });
});

describe('broken files', () => {
  it('give an error or a workbook, never anything else', async () => {
    const { bytes } = await writeXlsx(richWorkbook());
    await fc.assert(
      fc.asyncProperty(fc.uint8Array({ maxLength: 400 }), async (random) => void (await problem(random))),
      { numRuns: 200 * MORE }
    );
    await fc.assert(
      fc.asyncProperty(fc.nat(bytes.length - 1), async (length) => void expect(await codeOf(bytes.slice(0, length))).not.toBeNull()),
      { numRuns: 60 * MORE }
    );
    await fc.assert(
      fc.asyncProperty(fc.array(fc.tuple(fc.nat(bytes.length - 1), fc.integer({ min: 1, max: 255 })), { minLength: 1, maxLength: 3 }), async (flips) => {
        const copy = bytes.slice();
        for (const [at, by] of flips) copy[at] ^= by;
        await problem(copy);
      }),
      { numRuns: 200 * MORE }
    );
  }, 120_000);

  it('of valid archives with nonsense in their XML too', async () => {
    const parts = await unpack((await writeXlsx(richWorkbook())).bytes);
    const names = Object.keys(parts).filter((name) => !name.startsWith('customXml'));
    const nonsense = fc.constantFrom('', '-1', '1e999', 'NaN', '99999999999', 'XFE1', 'A0', 'A1:ZZZ9999999', '__proto__', 'constructor', '&lt;', '1', '0', 'true', '=', '#REF!', '\u0660');
    await fc.assert(
      fc.asyncProperty(fc.constantFrom(...names), fc.nat(), nonsense, fc.constantFrom('attribute', 'text', 'element'), async (name, pick, value, what) => {
        const pattern = what === 'attribute' ? /="[^"]*"/g : what === 'text' ? />[^<]+</g : /<([\w:]+)[^>]*\/>/g;
        const places = [...parts[name].matchAll(pattern)];
        if (places.length === 0) return;
        const place = places[pick % places.length];
        const text = what === 'attribute' ? `="${value}"` : what === 'text' ? `>${value}<` : '';
        await problem(await pack({ ...parts, [name]: parts[name].slice(0, place.index) + text + parts[name].slice(place.index + place[0].length) }));
      }),
      { numRuns: 500 * MORE }
    );
  }, 120_000);
});

describe('files that want too much', () => {
  it('are stopped while unpacking', async () => {
    const zeros = await smallFile({ sheets: [`<sheetData/>${' '.repeat(40_000_000)}`] });
    expect(zeros.length).toBeLessThan(100_000);
    expect(await codeOf(zeros)).toBe('too-large');
    expect(await codeOf(await smallFile({ sheets: ['<sheetData/>'] }), { limits: { unpackedBytes: 500 } })).toBe('too-large');
    expect(await codeOf(await smallFile({ sheets: ['<sheetData/>'] }), { limits: { entries: 2 } })).toBe('too-large');
  });

  it('are held to the limits of a workbook', async () => {
    const rows = Array.from({ length: 30 }, (_, r) => `<row r="${r + 1}"><c r="A${r + 1}"><v>${r}</v></c></row>`).join('');
    const file = await smallFile({ sheets: [`<sheetData>${rows}</sheetData>`, '<sheetData/>'] });
    expect(await codeOf(file)).toBeNull();
    expect(await codeOf(file, { limits: { cells: 20 } })).toBe('too-large');
    expect(await codeOf(file, { limits: { rows: 10 } })).toBe('too-large');
    expect(await codeOf(file, { limits: { sheets: 1 } })).toBe('too-large');
  });

  it('cannot fill the memory with a few elements', async () => {
    const all = 'A1:XFD1048576';
    const file = await smallFile({
      sheets: [
        `<cols><col min="1" max="16384" width="20" customWidth="1" style="0"/></cols><sheetData><row r="1048576"><c r="XFD1048576"><f t="array" ref="${all}">1</f><v>1</v></c></row></sheetData>` +
          `<mergeCells><mergeCell ref="${all}"/></mergeCells><conditionalFormatting sqref="${`${all} `.repeat(3000)}"><cfRule type="expression" priority="1"><formula>A1</formula></cfRule></conditionalFormatting>`,
      ],
    });
    const { workbook, report } = await readXlsx(file);
    expect(workbook.sheets[0].conditionalFormats).toBeUndefined();
    expect(report.map((r) => r.code)).toContain('conditional-formats');
  });

  it('cannot take long with names, strings and shared formulas', async () => {
    const names = Array.from({ length: 5000 }, (_, i) => `<definedName name="n${i}" localSheetId="0">Sheet1!$A$1+n${i + 1}</definedName>`).join('');
    const formula = `<c r="A1"><f t="shared" si="0" ref="A1:A20000">${'SUM(B1,'.repeat(50)}1${')'.repeat(50)}</f></c>`;
    const rows = Array.from({ length: 20_000 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}"><f t="shared" si="0"/></c></row>`).join('');
    const file = await smallFile({ sheets: [`<sheetData><row r="1">${formula}</row>${rows}</sheetData>`], workbook: `<definedNames>${names}</definedNames>`, strings: `<si><t>${'_x0041'.repeat(100_000)}</t></si>` });
    expect(await codeOf(file)).toBeNull();
  });
});

describe('names of the language', () => {
  it('are only names', async () => {
    const file = await smallFile({
      sheets: ['<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>__proto__</t></is></c><c r="B1" t="constructor"><v>1</v></c></row></sheetData><constructor/><conditionalFormatting sqref="A1"><cfRule type="constructor" priority="1"/><cfRule type="iconSet" priority="2"><iconSet iconSet="toString"/></cfRule></conditionalFormatting>'],
      workbook: '<definedNames><definedName name="constructor">1</definedName><definedName name="__proto__">2</definedName></definedNames>',
    });
    const { workbook, report } = await readXlsx(file);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(workbook.sheets[0].cells['0:0'].rawValue).toBe('__proto__');
    expect(workbook.names!.map((n) => n.name).sort()).toEqual(['__proto__', 'constructor']);
    expect(report.find((r) => r.code === 'unknown')!.message).toContain('constructor');
  });

  it('do not get through the part only we write', async () => {
    const { bytes } = await writeXlsx(richWorkbook());
    const evil = await changed(bytes, (name, text) => (name === 'customXml/item1.xml' ? text.replace(/>\{.*\}</s, '>{"__proto__":{"polluted":1},"calcLocale":{"a":1},"sheets":{"__proto__":{"rows":-1},"Main":{"id":"../x","rows":1e99,"cols":"9","tables":5,"pivots":[null,{"cell":null}],"charts":[1]}}}<') : text));
    const { workbook } = await readXlsx(evil);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(workbook.sheets[0]).toMatchObject({ id: 'sheet1', name: 'Main' });
  });
});
