/** Files that are not what they should be: always an `XlsxError`, soon, and nothing else. */
import fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { type ReadXlsxOptions, XlsxError, readXlsx, writeXlsx } from '../../xlsx.js';
import { encodeUtf8 } from '../platform.js';
import type { WorkbookSheet } from '../../engine/workbook.js';
import { type SmallFile, changed, pack, smallFile, unpack } from './files.js';
import { richWorkbook } from './rich.js';

/** Each takes a second at most on its own; the machine may have other work */
const SLOW = 10_000;
const MORE = Number((globalThis as { process?: { env: Record<string, string | undefined> } }).process?.env.FC_MORE) || 1;

/** The error of reading, or null when it could be read. Anything but an `XlsxError` without a cause fails. */
async function problem(bytes: Uint8Array, options = {}, most = SLOW): Promise<XlsxError | null> {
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
    expect(Date.now() - start).toBeLessThan(most);
  }
}
const codeOf = async (bytes: Uint8Array, options = {}, most = SLOW) => (await problem(bytes, options, most))?.code ?? null;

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

  it('say which limit they are over, and what it is', async () => {
    const rows = Array.from({ length: 30 }, (_, r) => `<row r="${r + 1}"><c r="A${r + 1}"><v>${r}</v></c></row>`).join('');
    const file = await smallFile({ sheets: [`<sheetData>${rows}</sheetData>`, `<sheetData>${rows}</sheetData>`] });
    const said = async (limits: object, locale?: string) => {
      const { code, message, limit } = (await problem(file, { limits, locale }))!;
      expect(code).toBe('too-large');
      return [message, limit];
    };
    expect(await said({ cells: 40 })).toEqual(['This file is too large: it has more than 40 cells', { name: 'cells', most: 40 }]);
    expect(await said({ cellsPerSheet: 20 })).toEqual(['This file is too large: a sheet has more than 20 cells', { name: 'cellsPerSheet', most: 20 }]);
    expect((await said({ rows: 10 }))[0]).toBe('This file is too large: a sheet has more than 10 rows');
    expect((await said({ sheets: 1 }))[0]).toBe('This file is too large: it has more than 1 sheet');
    expect((await said({ entries: 2 }))[0]).toBe('This file is too large: it is made of more than 2 parts');
    expect((await said({ unpackedBytes: 524_288 / 512 }))[0]).toMatch(/^This file is too large: unpacked it takes more than [\d.]+ MB$/);
    expect(await said({ cells: 40 }, 'tr')).toEqual(['Bu dosya çok büyük: 40 hücreden fazlası var', { name: 'cells', most: 40 }]);
    const many = await smallFile({ sheets: Array.from({ length: 1 }, () => `<sheetData>${Array.from({ length: 2501 }, (_, r) => `<row r="${r + 1}">${'<c><v>1</v></c>'.repeat(100)}</row>`).join('')}</sheetData>`) });
    expect((await problem(many))!.message).toBe('This file is too large: a sheet has more than 250,000 cells');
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
    const names = Array.from({ length: 5000 }, (_, i) => `<definedName name="name_${i}" localSheetId="0">Sheet1!$A$1+name_${i + 1}</definedName>`).join('');
    const formula = `<c r="A1"><f t="shared" si="0" ref="A1:A20000">${'SUM(B1,'.repeat(50)}1${')'.repeat(50)}</f></c>`;
    const rows = Array.from({ length: 20_000 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}"><f t="shared" si="0"/></c></row>`).join('');
    const file = await smallFile({ sheets: [`<sheetData><row r="1">${formula}</row>${rows}</sheetData>`], workbook: `<definedNames>${names}</definedNames>`, strings: `<si><t>${'_x0041'.repeat(100_000)}</t></si>` });
    expect(await codeOf(file)).toBeNull();
  });
});

describe('many small things on a sheet', () => {
  /** Milliseconds to read a file, which has to work */
  async function time(file: SmallFile): Promise<{ took: number; codes: string[] }> {
    const bytes = await smallFile(file);
    const started = Date.now();
    const { report } = await readXlsx(bytes);
    return { took: Date.now() - started, codes: report.map((r) => r.code) };
  }
  const many = (count: number, one: (i: number) => string) => Array.from({ length: count }, (_, i) => one(i)).join('');
  const N = 60_000;

  it('take time as their number grows, not faster, and what is too much is told of', async () => {
    const all = 'A1:XFD1048576';
    const files: Array<[name: string, file: SmallFile, code?: string]> = [
      ['columns', { sheets: [`<cols>${many(N, (i) => `<col min="${i % 7}" max="16384" width="${i % 300}" customWidth="1" hidden="${i % 2}"/>`)}</cols><sheetData/>`] }],
      ['rows', { sheets: [`<sheetFormatPr zeroHeight="1"/><sheetData>${many(N, (i) => `<row r="${i * 2 + 1}" ht="${i % 400}" customHeight="1" hidden="${i % 3 ? 1 : 0}"/>`)}</sheetData><autoFilter ref="${all}"><filterColumn colId="0"><filters/></filterColumn><filterColumn colId="1"><top10/></filterColumn></autoFilter>`] }],
      ['merges', { sheets: [`<sheetData/><mergeCells>${many(N, (i) => `<mergeCell ref="A${i + 1}:B${i + 3}"/>`)}${many(1000, () => `<mergeCell ref="${all}"/>`)}</mergeCells>`] }, 'merges'],
      ['rules', { sheets: [`<sheetData/><dataValidations>${many(N, (i) => `<dataValidation type="list" sqref="${all} A${i + 1}"><formula1>"a,b"</formula1></dataValidation>`)}</dataValidations>`] }, 'validations'],
      ['ranges of a rule', { sheets: [`<sheetData/><dataValidations><dataValidation type="custom" showErrorMessage="1" allowBlank="1" sqref="${many(N, (i) => `A${i * 2 + 1} `)}"><formula1>A1&gt;1</formula1></dataValidation></dataValidations>`] }],
      ['scenarios', { sheets: [`<sheetData/><scenarios>${many(N, (i) => `<scenario name="s">${many(3, (c) => `<inputCells r="A${i + c + 1}" val="1"/>`)}</scenario>`)}</scenarios>`] }, 'scenarios'],
      [
        'comments',
        {
          sheets: ['<sheetData/>'],
          related: [
            ['comments', 'xl/comments1.xml', `<comments><authors>${many(N, (i) => `<author>${i}</author>`)}</authors><commentList>${many(N, (i) => `<comment ref="A1" authorId="${i}"><text>${'<r><t>x</t></r>'.repeat(3)}</text></comment>`)}</commentList></comments>`],
            ['threadedComment', 'xl/threads.xml', `<ThreadedComments>${many(N, (i) => `<threadedComment ref="B1" id="c${i}" parentId="c${i - 1}" dT="${i}" personId="p"><text>x</text></threadedComment>`)}</ThreadedComments>`],
          ],
        },
        'comments',
      ],
      [
        'slicers',
        {
          sheets: ['<sheetData/><extLst><ext uri="{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}"><slicerList/></ext></extLst>'],
          related: [['slicer', 'xl/slicer1.xml', `<slicers>${many(N, (i) => `<slicer name="s${i}" cache="c"/>`)}</slicers>`]],
          parts: { 'xl/cache.xml': `<slicerCacheDefinition name="c">${' '.repeat(100_000)}<extLst><ext><tableSlicerCache tableId="1" column="1"/></ext></extLst></slicerCacheDefinition>` },
          relations: [['slicerCache', 'xl/cache.xml']],
        },
        'slicers',
      ],
    ];
    for (const [name, file, code] of files) {
      const { took, codes } = await time(file);
      expect(took, name).toBeLessThan(10_000);
      if (code) expect(codes, name).toContain(code);
    }
  }, 120_000);

  it('do not become much more than they are where cells share them', async () => {
    const cells = (count: number, cell: (ref: string, i: number) => string) =>
      `<sheetData>${many(count / 100, (r) => `<row r="${r + 1}">${many(100, (c) => cell(`${String.fromCharCode(65 + Math.floor(c / 26))}${String.fromCharCode(65 + (c % 26))}${r + 1}`, r * 100 + c))}</row>`)}</sheetData>`;
    const limits = { ratio: 1e9 };
    const { process } = globalThis as unknown as { process: { memoryUsage(): { heapUsed: number } } };
    const before = process.memoryUsage().heapUsed;
    // One text that starts like a formula, in many cells
    const text = await readXlsx(await smallFile({ sheets: [cells(200_000, (r) => `<c r="${r}" t="s"><v>0</v></c>`)], strings: `<si><t>=${'x"'.repeat(3900)}</t></si>` }), { limits });
    expect(Object.keys(text.workbook.sheets[0].cells)).toHaveLength(200_000);
    expect(text.workbook.sheets[0].cells['1999:99'].rawValue.length).toBeGreaterThan(6000);
    expect(process.memoryUsage().heapUsed - before).toBeLessThan(500e6);
    // One formula for many cells: short ones are fine, but not when they would take more than any file may
    const shared = (count: number, formula: string) => smallFile({ sheets: [cells(count, (r, i) => `<c r="${r}"><f t="shared" si="0"${i ? '/>' : ` ref="AA1:DV9999">${formula}</f>`}</c>`)] });
    expect(await codeOf(await shared(200_000, '$A1+$B$2*2'), { limits })).toBeNull();
    expect(await codeOf(await shared(200_000, `SUM(${many(1300, () => '$A1,')}1)`), { limits }, 60_000)).toBe('too-large');
  }, 120_000);

  it('take time as their number grows where there are many sheets, names or parts', async () => {
    const list = (items: string) => `<Relationships>${items}</Relationships>`;
    const bookOf = async (count: number, sheet: (i: number) => string, relation: (i: number) => string, more = '') =>
      changed(await smallFile({ sheets: ['<sheetData/>'], workbook: more }), (name, text) =>
        name === 'xl/workbook.xml' ? text.replace('<sheets>', `<sheets>${many(count, sheet)}`) : name === 'xl/_rels/workbook.xml.rels' ? text.replace('<Relationship ', `${many(count, relation)}<Relationship `) : text
      );
    const relation = (i: number, type: string) => `<Relationship Id="q${i}" Type="x/${type}" Target="worksheets/w${i}.xml"/>`;
    const names = `<definedNames>${many(N, (i) => `<definedName name="name_${i}" localSheetId="${N}">Sheet1!A${i + 1}</definedName>`)}</definedNames>`;
    const files: Array<[name: string, bytes: Uint8Array, code: string | null, options?: ReadXlsxOptions]> = [
      ['sheets', await bookOf(2 * N, (i) => `<sheet name="${i}" r:id="q${i}"/>`, (i) => relation(i, 'worksheet')), 'too-large'],
      ['sheets that are left out', await bookOf(2 * N, (i) => `<sheet name="${i}" state="hidden" r:id="q${i % 2 ? i : 0}"/>`, (i) => relation(i, 'worksheet')), null, { hiddenSheets: 'skip' }],
      ['names beside sheets that are left out', await bookOf(N, (i) => `<sheet name="${i}" state="hidden" r:id="q0"/>`, (i) => relation(i, 'worksheet'), names), 'invalid-workbook', { hiddenSheets: 'skip' }],
      [
        'drawings',
        await smallFile({
          sheets: ['<sheetData/><drawing r:id="rId1"/>'],
          related: [['drawing', 'xl/drawings/d.xml', `<wsDr>${many(N, (i) => `<oneCellAnchor><graphicFrame><graphic><graphicData><chart r:id="c${N - i}"/></graphicData></graphic></graphicFrame></oneCellAnchor>`)}</wsDr>`]],
          parts: { 'xl/drawings/_rels/d.xml.rels': list(many(N, (i) => `<Relationship Id="c${i}" Type="x/chart" Target="no${i}.xml"/>`)) },
        }),
        null,
      ],
      ['lists of rules', await smallFile({ sheets: [`<sheetData/>${many(N, (i) => `<dataValidations><dataValidation type="list" sqref="A${i + 1}"><formula1>"a"</formula1></dataValidation></dataValidations>`)}`] }), null],
      [
        'conditional formats over many ranges',
        await smallFile({ sheets: [`<sheetData/><conditionalFormatting sqref="${many(N, (i) => `A${2 * i + 1} `)}">${many(N, (i) => `<cfRule type="expression" priority="${i}"><formula>A1=${i}</formula></cfRule>`)}</conditionalFormatting>`] }),
        null,
      ],
      [
        'one chart in many places',
        await smallFile({
          sheets: ['<sheetData/><drawing r:id="rId1"/>'],
          related: [['drawing', 'xl/drawings/d.xml', `<wsDr>${many(N, () => '<oneCellAnchor><from><col>1</col><row>1</row></from><ext cx="1" cy="1"/><graphicFrame><graphic><graphicData><chart r:id="c"/></graphicData></graphic></graphicFrame></oneCellAnchor>')}</wsDr>`]],
          parts: { 'xl/drawings/_rels/d.xml.rels': list('<Relationship Id="c" Type="x/chart" Target="chart.xml"/>'), 'xl/drawings/chart.xml': `<chartSpace><chart><plotArea>${'<x/>'.repeat(50_000)}</plotArea></chart></chartSpace>` },
        }),
        null,
      ],
      ['the author of notes', await smallFile({ sheets: ['<sheetData/>'], related: [['comments', 'xl/c.xml', `<comments><authors><author>${'_x0041_'.repeat(100_000)}</author></authors><commentList>${many(20_000, (i) => `<comment ref="A${i + 1}" authorId="0"><text><t>x</t></text></comment>`)}</commentList></comments>`]] }), null],
    ];
    for (const [name, bytes, code, options] of files) {
      const started = Date.now();
      expect(await codeOf(bytes, options), name).toBe(code);
      expect(Date.now() - started, name).toBeLessThan(5000);
    }
  }, 300_000);

  it('stop when they are asked to, whatever they are at', async () => {
    const long = 'SUM(A1,'.repeat(60) + '1+A1'.repeat(2100) + ')'.repeat(60);
    const ROWS = 5000;
    const files: Array<[name: string, file: SmallFile]> = [
      ['conditional formats that come to nothing', { sheets: [`<sheetData/><conditionalFormatting sqref="A1:B2">${many(ROWS, (i) => `<cfRule type="cellIs" operator="none" priority="${i}"><formula>${i}+${long}</formula></cfRule>`)}</conditionalFormatting>`] }],
      ['rules that come to nothing', { sheets: [`<sheetData/><dataValidations>${many(ROWS, (i) => `<dataValidation type="whole" sqref="A1:B2"><formula1>${i}+${long}</formula1><formula2>)</formula2></dataValidation>`)}</dataValidations>`] }],
      ['names', { sheets: ['<sheetData/>'], workbook: `<definedNames>${many(ROWS, (i) => `<definedName name="n_${i}">${i}+${long}</definedName>`)}</definedNames>` }],
      ['formulas in one row', { sheets: [`<sheetData><row r="1">${many(ROWS, (i) => `<c r="A1"><f>${i}+${long}</f></c>`)}</row></sheetData>`] }],
    ];
    for (const [name, file] of files) {
      const bytes = await smallFile(file);
      const stop = new AbortController();
      const started = Date.now();
      setTimeout(() => stop.abort(), 500);
      await expect(readXlsx(bytes, { signal: stop.signal, limits: { ratio: 1e9 } }), name).rejects.toThrow(/abort/i);
      expect(Date.now() - started, name).toBeLessThan(3000);
    }
  }, 120_000);

  it('are not tried without end when they come to nothing', async () => {
    const long = '1+A1'.repeat(500);
    const { workbook, report } = await readXlsx(
      await smallFile({
        sheets: [
          `<sheetData/><conditionalFormatting sqref="A1">${many(5000, (i) => `<cfRule type="cellIs" operator="none" priority="${i}"><formula>${long}</formula></cfRule>`)}<cfRule type="expression" priority="9999"><formula>A1</formula></cfRule></conditionalFormatting>` +
            `<dataValidations>${many(9000, () => `<dataValidation type="whole" sqref="A1"><formula1>${long}</formula1></dataValidation>`)}<dataValidation type="whole" operator="equal" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations>`,
        ],
      }),
      { limits: { ratio: 1e9 } }
    );
    expect(workbook.sheets[0].conditionalFormats ?? workbook.sheets[0].validations).toBeUndefined();
    expect(report.map((r) => [r.code, r.count])).toEqual([['conditional-formats', 5001], ['validations', 9001]]);
  }, 60_000);

  it('are held by a file, however large they are', async () => {
    const values = 'x'.repeat(30_000);
    const { workbook, report } = await readXlsx(
      await smallFile({
        sheets: [`<sheetData/><dataValidations><dataValidation type="list" showErrorMessage="1" allowBlank="1" sqref="A1" prompt="${values}" showInputMessage="1"><formula1>"${values},${'a,'.repeat(5000)}"</formula1></dataValidation></dataValidations><scenarios><scenario name="${values}" comment="${values}">${many(50, (i) => `<inputCells r="A${i + 1}" val="${values}"/>`)}</scenario></scenarios>`],
        related: [['comments', 'xl/comments1.xml', `<comments><authors><author>${values}</author></authors><commentList><comment ref="A1" authorId="0"><text><t>${values}${values}</t></text></comment></commentList></comments>`]],
      }),
      { limits: { ratio: 10_000 } }
    );
    const [{ validations: [rule], scenarios: [scenario], comments: [comment] }] = workbook.sheets as unknown as Array<Required<WorkbookSheet>>;
    expect([rule.values!.length, rule.values![0].length, rule.prompt!.text.length]).toEqual([1000, 1024, 2000]);
    expect([scenario.name.length, scenario.comment!.length, scenario.cells.length]).toEqual([255, 2000, 32]);
    expect([comment.author.name.length, comment.text.length]).toEqual([255, 32_767]);
    expect(report.map((r) => r.code).sort()).toEqual(['comment-details', 'notes', 'scenario-details', 'validation-details']);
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
    const evil = await changed(bytes, (name, text) => (name === 'customXml/item1.xml' ? text.replace(/>\{.*\}</s, '>{"__proto__":{"polluted":1},"calcLocale":{"a":1},"formats":{"__proto__":{"type":"date"},"0":5,"164":{"type":true,"decimals":1e99}},"tables":[5,{"a":1}],"names":[null,"x",1e9],"sheets":[{"id":"../x","rows":1e99,"cols":"9","pivots":[null,{"cell":null},{"cell":{"row":9,"col":1},"name":5}],"ids":{"charts":["__proto__",1],"merges":"x"},"lists":{"charts":[1]},"comments":[1]},null,{"id":"__proto__","ids":5,"lists":[]}]}<') : text));
    const { workbook } = await readXlsx(evil);
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
    expect(workbook.sheets[0]).toMatchObject({ id: 'sheet1', name: 'Main' });
  });
});
