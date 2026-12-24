// @vitest-environment node
/**
 * Small files that become large: read by the built converter in a program
 * of its own with 1000 MB of memory. An error is
 * fine, running out of memory can't be caught and takes the program along.
 */
import { build } from 'vite';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import type { ReadXlsxOptions } from '../../xlsx.js';
import { type SmallFile, smallFile } from './files.js';

type Done = (error: { signal?: string } | null, stdout: string, stderr: string) => void;
interface Node {
  env: Record<string, string | undefined>;
  execPath: string;
  getBuiltinModule(name: 'node:child_process'): { execFile(file: string, args: string[], options: object, done: Done): void };
  getBuiltinModule(name: 'node:fs/promises'): { mkdtemp(prefix: string): Promise<string>; writeFile(path: string, data: string | Uint8Array): Promise<void>; rm(path: string, options: object): Promise<void> };
  getBuiltinModule(name: 'node:os'): { tmpdir(): string };
}
const { process } = globalThis as unknown as { process: Node };
const { execFile } = process.getBuiltinModule('node:child_process');
const { mkdtemp, writeFile, rm } = process.getBuiltinModule('node:fs/promises');

interface Answer {
  /** The code of the error, with what it is about */
  code?: string;
  detail?: string;
  /** The codes of the report */
  report?: string[];
  took: number;
}

let folder = '';

beforeAll(async () => {
  const entry = `
    import { readFile } from 'node:fs/promises';
    import { readXlsx } from ${JSON.stringify(new URL('../../xlsx.ts', import.meta.url).pathname)};
    const [, , file, options] = process.argv;
    const bytes = await readFile(file);
    const start = Date.now();
    const answer = await readXlsx(bytes, JSON.parse(options)).then(({ report }) => ({ report: report.map((r) => r.code) }), ({ code, detail, message }) => ({ code: code ?? message, detail }));
    console.log(JSON.stringify({ ...answer, took: Date.now() - start }));`;
  const out = await build({
    configFile: false,
    logLevel: 'silent',
    plugins: [{ name: 'entry', resolveId: (id) => (id === 'virtual:entry' ? id : null), load: (id) => (id === 'virtual:entry' ? entry : null) }],
    build: { write: false, minify: false, target: 'es2022', rollupOptions: { input: 'virtual:entry', external: [/^node:/], output: { format: 'es', codeSplitting: false } } },
  });
  const [bundle] = (Array.isArray(out) ? out : [out]) as Array<{ output: Array<{ code: string }> }>;
  folder = await mkdtemp(`${process.getBuiltinModule('node:os').tmpdir()}/xlsx-memory-`);
  await writeFile(`${folder}/read.mjs`, bundle.output[0].code);
}, 120_000);

afterAll(() => rm(folder, { recursive: true, force: true }));

/** Read a file in a program of its own; fails when that runs out of memory. */
async function read(bytes: Uint8Array, options: ReadXlsxOptions = {}): Promise<Answer> {
  await writeFile(`${folder}/file.xlsx`, bytes);
  const args = ['--max-old-space-size=1000', `${folder}/read.mjs`, `${folder}/file.xlsx`, JSON.stringify({ ...options, limits: { ratio: 1e9, ...options.limits } })];
  return new Promise((resolve, reject) =>
    execFile(process.execPath, args, { env: { ...process.env, NODE_OPTIONS: '' } }, (error, stdout, stderr) =>
      error ? reject(new Error(`${error.signal ?? 'stopped'}: ${/FATAL[^\n]*/.exec(stderr)?.[0] ?? stderr.slice(-500)}`)) : resolve(JSON.parse(stdout) as Answer)
    )
  );
}

const MANY = 15_000_000;
const x = '<x/>'.repeat(MANY);
const SHEET = '<sheetData/>';
const root = (name: string, content: string) => `<${name} xmlns:r="r">${content}</${name}>`;
const cells = (content: string) => `<sheetData><row r="1">${content}</row></sheetData>`;
/** A sheet with one part related to it */
const related = (type: string, content: string, sheet = SHEET): SmallFile => ({ sheets: [sheet], related: [[type, 'xl/part.xml', content]] });
/** A workbook with one part related to it */
const beside = (type: string, content: string, sheet = SHEET): SmallFile => ({ sheets: [sheet], parts: { 'xl/part.xml': content }, relations: [[type, 'xl/part.xml']] });
const DRAWING = `${SHEET}<drawing r:id="rId1"/>`;
const ANCHOR = '<twoCellAnchor><from><col>1</col><row>1</row></from><to><col>5</col><row>9</row></to><graphicFrame><graphic><graphicData><chart r:id="c"/></graphicData></graphic></graphicFrame></twoCellAnchor>';
const chart = (content: string): SmallFile => ({
  ...related('drawing', root('wsDr', ANCHOR), DRAWING),
  parts: { 'xl/chart.xml': root('chartSpace', `<chart><plotArea>${content}</plotArea></chart>`), 'xl/_rels/part.xml.rels': '<Relationships><Relationship Id="c" Type="x/chart" Target="chart.xml"/></Relationships>' },
});

/** What is said of each: that it is too large, or what a report says of what nobody needs to put together */
const FILES: ReadonlyArray<[name: string, file: () => SmallFile, said: string]> = [
  ['sheet: what is in an unknown element', () => ({ sheets: [`${SHEET}<novelty>${x}</novelty>`] }), 'unknown'],
  ['sheet: unknown elements', () => ({ sheets: [SHEET + '<x/>'.repeat(3e6)] }), 'unknown'],
  ['sheet: an unknown extension', () => ({ sheets: [`${SHEET}<extLst><ext uri="{1}"><y>${x}</y></ext></extLst>`] }), 'unknown'],
  ['sheet: a choice', () => ({ sheets: [`${SHEET}<AlternateContent><Choice><y>${x}</y></Choice><Fallback>${x}</Fallback></AlternateContent>`] }), 'unknown'],
  ['sheet: links', () => ({ sheets: [`${SHEET}<hyperlinks>${'<hyperlink ref="A1"/>'.repeat(5e6)}</hyperlinks>`] }), 'hyperlinks'],
  ['sheet: what is in an element that is read', () => ({ sheets: [`${SHEET}<mergeCells>${x}</mergeCells>`] }), 'too-large'],
  ['sheet: ranges of a rule', () => ({ sheets: [`${SHEET}<conditionalFormatting sqref="${'A1 '.repeat(MANY)}"><cfRule type="expression"/></conditionalFormatting>`] }), 'too-large'],
  ['sheet: a list', () => ({ sheets: [`${SHEET}<dataValidations><dataValidation type="list" sqref="A1"><formula1>"${'abc,'.repeat(MANY * 2)}a"</formula1></dataValidation></dataValidations>`] }), 'too-large'],
  ['sheet: attributes', () => ({ sheets: [`<sheetData${Array.from({ length: 5e6 }, (_, i) => ` a${i}=""`).join('')}/>`] }), 'too-large'],
  ['sheet: elements in each other', () => ({ sheets: ['<abcdefghijklmno>'.repeat(MANY)] }), 'damaged'],
  ['cells: what is not one', () => ({ sheets: [`<sheetData>${x}<row>${x}<c>${x}</c></row></sheetData>`] }), ''],
  ['cells: the same one', () => ({ sheets: [cells('<c r="A1"/>'.repeat(MANY / 2))] }), ''],
  [
    'cells: values of an array formula',
    () => ({ sheets: [`<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:XFD9999">1</f></c></row>${Array.from({ length: 9000 }, (_, r) => `<row r="${r + 2}">${'<c><v>1</v></c>'.repeat(1200)}</row>`).join('')}</sheetData>`] }),
    'too-large',
  ],
  ['cells: shared formulas that are not carried over', () => ({ sheets: [cells(Array.from({ length: 5e6 }, (_, i) => `<c r="A1"><f t="shared" si="${i}">[1]A!A1</f></c>`).join(''))] }), 'too-large'],
  ['cells: a text in pieces', () => ({ sheets: [cells(`<c t="str"><v>${'x<!---->'.repeat(MANY * 2)}</v></c>`)] }), 'too-large'],
  ['cells: a text of entities', () => ({ sheets: [cells(`<c t="str"><v>${'&lt;'.repeat(MANY * 2)}</v></c>`)] }), 'long-text'],
  ['cells: a text of characters by number', () => ({ sheets: [cells(`<c t="str"><v>${'_x0041_'.repeat(MANY * 2)}</v></c>`)] }), 'long-text'],
  ['cells: line ends', () => ({ sheets: [cells(`<c t="str"><v>${'\r'.repeat(MANY * 5)}</v></c>`)] }), 'long-text'],
  ['strings', () => ({ sheets: [SHEET], strings: '<si/>'.repeat(MANY * 2) }), 'too-large'],
  ['strings: runs of one', () => ({ sheets: [SHEET], strings: `<si>${'<r><t>abc</t></r>'.repeat(MANY)}</si>` }), 'too-large'],
  ['styles', () => ({ sheets: [SHEET], styles: `<cellXfs>${'<xf/>'.repeat(MANY)}</cellXfs>` }), 'too-large'],
  ['styles: what is not read', () => ({ sheets: [SHEET], styles: `<tableStyles>${x}</tableStyles>` }), ''],
  ['workbook: names', () => ({ sheets: [SHEET], workbook: `<definedNames>${Array.from({ length: 3e6 }, (_, i) => `<definedName name="n${i}">1</definedName>`).join('')}</definedNames>` }), 'too-large'],
  ['workbook: what is in an unknown element', () => ({ sheets: [SHEET], workbook: `<novelty>${x}</novelty>` }), 'unknown'],
  ['relationships', () => ({ sheets: [SHEET], parts: { 'xl/worksheets/_rels/sheet1.xml.rels': root('Relationships', '<Relationship Id="a" Type="b" Target="c"/>'.repeat(3e6)) } }), 'too-large'],
  ['theme', () => beside('theme', root('theme', `<themeElements>${x}</themeElements>`)), 'too-large'],
  ['metadata', () => beside('sheetMetadata', root('metadata', `<cellMetadata>${x}</cellMetadata>`)), 'too-large'],
  ['properties', () => ({ sheets: [SHEET], parts: { '_rels/.rels': '<Relationships><Relationship Id="a" Type="x/officeDocument" Target="xl/workbook.xml"/><Relationship Id="b" Type="x/core-properties" Target="core.xml"/></Relationships>', 'core.xml': root('coreProperties', x) } }), 'too-large'],
  ['the private part', () => beside('customXml', `<w xmlns="urn:y11n-spreadsheet:workbook">[${'[],'.repeat(MANY * 2)}[]]</w>`), 'too-large'],
  ['comments', () => related('comments', root('comments', `<authors>${x}</authors>`)), 'too-large'],
  ['threads', () => related('threadedComment', root('ThreadedComments', x)), 'too-large'],
  ['people', () => ({ ...beside('person', root('personList', x)), related: [['threadedComment', 'xl/t.xml', '<ThreadedComments/>']] }), 'too-large'],
  ['drawings of notes', () => ({ sheets: [SHEET], related: [['comments', 'xl/c.xml', '<comments><commentList><comment ref="A1"><text><t>x</t></text></comment></commentList></comments>'], ['vmlDrawing', 'xl/v.xml', '<x:Visible/>'.repeat(MANY)]] }), 'comment-details'],
  ['tables', () => related('table', `<table ref="A1:B2" name="t"><tableColumns>${x}</tableColumns></table>`), 'too-large'],
  ['drawings', () => related('drawing', root('wsDr', x), DRAWING), 'too-large'],
  ['charts', () => chart(x), 'too-large'],
  ['slicers', () => related('slicer', root('slicers', x)), 'too-large'],
  ['slicer caches', () => ({ ...beside('slicerCache', root('slicerCacheDefinition', `<extLst>${x}</extLst>`)), related: [['slicer', 'xl/s.xml', '<slicers/>']] }), 'too-large'],
  ['pivot tables', () => related('pivotTable', root('pivotTableDefinition', `<rowItems>${x}</rowItems>`)), 'pivot-tables'],
  ['timelines', () => related('timeline', root('timelines', x)), 'too-large'],
];

describe('a small file of many million things', () => {
  it.each(FILES)('%s', async (_name, file, said) => {
    const answer = await read(await smallFile(file()));
    if (said === '') expect(answer).toMatchObject({ report: expect.any(Array) });
    else expect(answer.code ? [answer.code] : answer.report, answer.detail).toContain(said);
  }, 60_000);
});
