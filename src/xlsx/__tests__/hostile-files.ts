/**
 * Small files that become large, for `memory.test.ts`: some written by hand,
 * each an attack that once worked or could, and random ones, which put
 * together what a file can have and multiply its counts, the length of its
 * texts and how deep it goes.
 */
import fc from 'fast-check';
import { FormulaEngine } from '../../engine.js';
import type { SmallFile } from './files.js';

/**
 * How large the files are, and with them the budgets they are read with: 1
 * is what the default limits are for. `npm test` uses a sixteenth, since what is
 * counted is the same; `XLSX_SCALE=1` runs all of it with 1000 MB of memory.
 */
export const SCALE = Number((globalThis as unknown as { process: { env: Record<string, string | undefined> } }).process.env.XLSX_SCALE ?? 1 / 16);
const scaled = (count: number) => Math.round(count * SCALE);
const MANY = scaled(15_000_000);
const x = '<x/>'.repeat(MANY);
const SHEET = '<sheetData/>';
const root = (name: string, content: string) => `<${name} xmlns:r="r">${content}</${name}>`;
const cells = (content: string) => `<sheetData><row r="1">${content}</row></sheetData>`;
const list = <T>(count: number, make: (i: number) => T) => Array.from({ length: count }, (_, i) => make(i));
/** A sheet with one part related to it */
const related = (type: string, content: string, sheet = SHEET): SmallFile => ({ sheets: [sheet], related: [[type, 'xl/part.xml', content]] });
/** A workbook with one part related to it */
const beside = (type: string, content: string, sheet = SHEET): SmallFile => ({ sheets: [sheet], parts: { 'xl/part.xml': content }, relations: [[type, 'xl/part.xml']] });
const DRAWING = `${SHEET}<drawing r:id="rId1"/>`;
const PLACE = '<from><col>1</col><row>1</row></from><to><col>5</col><row>9</row></to>';
const FRAME = '<graphicFrame><graphic><graphicData><chart r:id="c"/></graphicData></graphic></graphicFrame>';
const ANCHOR = `<twoCellAnchor>${PLACE}${FRAME}</twoCellAnchor>`;
const chart = (content: string): SmallFile => ({
  ...related('drawing', root('wsDr', ANCHOR), DRAWING),
  parts: { 'xl/chart.xml': root('chartSpace', `<chart><plotArea>${content}</plotArea></chart>`), 'xl/_rels/part.xml.rels': '<Relationships><Relationship Id="c" Type="x/chart" Target="chart.xml"/></Relationships>' },
});
const relationships = (count: number, one: (i: number) => string) => root('Relationships', list(count, one).join(''));
const BOLD = '<fonts><font/><font><b/></font></fonts><cellXfs><xf/><xf fontId="1"/></cellXfs>';
/** Number formats that make a long text of any number */
const LONG_FORMATS = ['0'.repeat(250), `0.${'0'.repeat(240)}`, `${'#,'.repeat(100)}0`, `0${'\\x'.repeat(120)}`, `${'0/'.repeat(100)}0`, `${'yyyy'.repeat(60)}`];
const formatted = (codes: readonly string[]) => `<numFmts>${codes.map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${code}"/>`).join('')}</numFmts><cellXfs>${codes.map((_, i) => `<xf numFmtId="${164 + i}"/>`).join('')}</cellXfs>`;
/** Variables in each other: `LET(a0,1,LET(a1,1,...a0))` */
const nested = (count: number, name = 'LET') => `${list(count, (i) => (name === 'LET' ? `LET(a${i},1,` : `LAMBDA(a${i},`)).join('')}a0${')'.repeat(count)}`;
const escaped = (formula: string) => formula.replace(/&/g, () => '&amp;').replace(/"/g, () => '&quot;').replace(/>/g, () => '&gt;');
/** Formulas that hold several arrays of `size` values, `depth` of them or so deep in each other, all needed until the end. */
const HOLDING: ReadonlyArray<(size: number, depth: number, i: number) => string> = [
  (size, depth, i) => `LET(x_0,SEQUENCE(${size})+${i},${list(depth, (k) => `x_${k + 1},x_0/${k + 3},`).join('')}${list(depth, (k) => `ROWS(x_${k + 1})`).join('+')})`,
  (size, depth, i) => `LET(x_0,SEQUENCE(${size})+${i},${list(depth, (k) => `x_${k + 1},x_0&"abcdefghijklmnop${k}",`).join('')}${list(depth, (k) => `ROWS(x_${k + 1})`).join('+')})`,
  (size, depth, i) => `LET(x_0,SEQUENCE(${size})/7,${list(depth, (k) => `x_${k + 1},x_${k}+${i},`).join('')}SUM(x_${depth}))`,
  // Functions keep what they were made with
  (size, depth, i) => `LET(${list(depth, (k) => `f_${k},LET(a,SEQUENCE(${size})/${k + 3},LAMBDA(b,SUM(a)+b)),`).join('')}${list(depth, (k) => `f_${k}(${i})`).join('+')})`,
  // Each call has its own, inside the one before
  (size, depth, i) => `${list(depth, (k) => `SUM(MAP(SEQUENCE(2),LAMBDA(a${k},LET(y${k},SEQUENCE(${size})/3+a${k},`).join('')}${i}${list(depth, (k) => `+SUM(y${depth - 1 - k})))))`).join('')}`,
  // Arrays in an array, and one that grows
  (size, depth, i) => `ROWS(MAP(SEQUENCE(${depth * 10}),LAMBDA(a,TRANSPOSE(SEQUENCE(${Math.ceil(size / 10)})/7)+a+${i})))`,
  (size, depth, i) => `SUM(REDUCE(${i},SEQUENCE(${depth}),LAMBDA(a,b,VSTACK(a,SEQUENCE(${size})/b))))`,
  (size, depth, i) => `REDUCE("${i}",SEQUENCE(${depth}),LAMBDA(a,b,CONCAT(a,REPT("abc",9000))&SUM(SEQUENCE(${size})/b)))`,
  (size, depth, i) => `ROWS(UNIQUE(SEQUENCE(${size})&"abcdefghijkl${i}"))+${depth}`,
  (size, depth, i) => `SUM(${list(depth, (k) => `SEQUENCE(${size})/${k + 2 + i}`).join()})`,
  (size, depth, i) => `ROWS(SORT(VSTACK(${list(depth, (k) => `SEQUENCE(${Math.ceil(size / depth)})/${k + 2 + i}`).join()})))`,
  (size, depth, i) => `ROWS(GROUPBY(SEQUENCE(${size}),SEQUENCE(${size})+${i},SUM))+${depth}`,
  (size, depth, i) => `SUM(BYROW(SEQUENCE(${Math.ceil(size / 10)},10)/${i + 3},LAMBDA(r,SUM(SCAN(0,r,LAMBDA(a,b,a+b))))))+${depth}`,
];
const same = (count: number, f: string) => `<sheetData>${list(count, (i) => `<row><c><f t="array" ref="A${i + 1}">${f}</f></c></row>`).join('')}</sheetData>`;
const SHEET_RELATIONS = 'xl/worksheets/_rels/sheet1.xml.rels';

export interface Case {
  name: string;
  file: () => SmallFile;
  /** The code of the error or one of the report; empty when nothing need be said */
  said: string;
  /** What writing it says, for those that are worth it */
  written?: string;
}
const one = (name: string, file: () => SmallFile, said: string, written?: string): Case => ({ name, file, said, written });

/** What is said of each: that it is too large, or what a report says of what nobody needs to put together */
export const FILES: readonly Case[] = [
  one('sheet: what is in an unknown element', () => ({ sheets: [`${SHEET}<novelty>${x}</novelty>`] }), 'unknown'),
  one('sheet: unknown elements', () => ({ sheets: [SHEET + '<x/>'.repeat(scaled(3e6))] }), 'unknown'),
  one('sheet: an unknown extension', () => ({ sheets: [`${SHEET}<extLst><ext uri="{1}"><y>${x}</y></ext></extLst>`] }), 'unknown'),
  one('sheet: a choice', () => ({ sheets: [`${SHEET}<AlternateContent><Choice><y>${x}</y></Choice><Fallback>${x}</Fallback></AlternateContent>`] }), 'unknown'),
  one('sheet: links', () => ({ sheets: [`${SHEET}<hyperlinks>${'<hyperlink ref="A1"/>'.repeat(scaled(5e6))}</hyperlinks>`] }), 'hyperlinks'),
  one('sheet: what is in an element that is read', () => ({ sheets: [`${SHEET}<mergeCells>${x}</mergeCells>`] }), 'too-large'),
  one('sheet: ranges of a rule', () => ({ sheets: [`${SHEET}<conditionalFormatting sqref="${'A1 '.repeat(MANY)}"><cfRule type="expression"/></conditionalFormatting>`] }), 'too-large'),
  one('sheet: a list', () => ({ sheets: [`${SHEET}<dataValidations><dataValidation type="list" sqref="A1"><formula1>"${'abc,'.repeat(MANY * 2)}a"</formula1></dataValidation></dataValidations>`] }), 'too-large'),
  one('sheet: attributes', () => ({ sheets: [`<sheetData${Array.from({ length: 5e6 }, (_, i) => ` a${i}=""`).join('')}/>`] }), 'too-large'),
  one('sheet: elements in each other', () => ({ sheets: ['<abcdefghijklmno>'.repeat(MANY)] }), 'damaged'),
  one('cells: what is not one', () => ({ sheets: [`<sheetData>${x}<row>${x}<c>${x}</c></row></sheetData>`] }), ''),
  one('cells: the same one', () => ({ sheets: [cells('<c r="A1"/>'.repeat(MANY / 2))] }), ''),
  one(
    'cells: values of an array formula',
    () => ({ sheets: [`<sheetData><row r="1"><c r="A1"><f t="array" ref="A1:XFD9999">1</f></c></row>${Array.from({ length: scaled(9000) }, (_, r) => `<row r="${r + 2}">${'<c><v>1</v></c>'.repeat(1200)}</row>`).join('')}</sheetData>`] }),
    'too-large'
  ),
  one('cells: shared formulas that are not carried over', () => ({ sheets: [cells(Array.from({ length: scaled(5e6) }, (_, i) => `<c r="A1"><f t="shared" si="${i}">[1]A!A1</f></c>`).join(''))] }), 'too-large'),
  // Found by the random files: what a text takes when its quotes are doubled, and a range as it is stored and copied
  one('cells: texts of many quotes', () => ({ sheets: [`<sheetData>${`<row><c t="inlineStr"><is><t>${'=x"'.repeat(2100)}</t></is></c></row>`.repeat(scaled(30_000))}</sheetData>`] }), ''),
  one(
    'validation: a million ranges and more',
    () => {
      const sqref = list(scaled(56_000), (i) => `B${2 * i + 1}:C${2 * i + 1}`).join(' ');
      return { sheets: [`${SHEET}<dataValidations>${`<dataValidation type="whole" sqref="${sqref}"><formula1>1</formula1><formula2>9</formula2></dataValidation>`.repeat(33)}</dataValidations>`] };
    },
    'too-large'
  ),
  one('cells: a text in pieces', () => ({ sheets: [cells(`<c t="str"><v>${'x<!---->'.repeat(MANY * 2)}</v></c>`)] }), 'long-text'),
  one('cells: a text of entities', () => ({ sheets: [cells(`<c t="str"><v>${'&lt;'.repeat(MANY * 2)}</v></c>`)] }), 'long-text'),
  one('cells: a text of characters by number', () => ({ sheets: [cells(`<c t="str"><v>${'_x0041_'.repeat(MANY * 2)}</v></c>`)] }), 'long-text'),
  one('cells: line ends', () => ({ sheets: [cells(`<c t="str"><v>${'\r'.repeat(MANY * 5)}</v></c>`)] }), 'long-text'),
  one('strings', () => ({ sheets: [SHEET], strings: '<si/>'.repeat(MANY * 2) }), 'too-large'),
  one('strings: runs of one', () => ({ sheets: [SHEET], strings: `<si>${'<r><t>abc</t></r>'.repeat(MANY)}</si>` }), ''),
  one('styles', () => ({ sheets: [SHEET], styles: `<cellXfs>${'<xf/>'.repeat(MANY)}</cellXfs>` }), 'too-large'),
  one('styles: what is not read', () => ({ sheets: [SHEET], styles: `<tableStyles>${x}</tableStyles>` }), ''),
  one('workbook: names', () => ({ sheets: [SHEET], workbook: `<definedNames>${Array.from({ length: scaled(3e6) }, (_, i) => `<definedName name="n${i}">1</definedName>`).join('')}</definedNames>` }), 'too-large'),
  one('workbook: what is in an unknown element', () => ({ sheets: [SHEET], workbook: `<novelty>${x}</novelty>` }), 'unknown'),
  one('relationships', () => ({ sheets: [SHEET], parts: { 'xl/worksheets/_rels/sheet1.xml.rels': root('Relationships', '<Relationship Id="a" Type="b" Target="c"/>'.repeat(scaled(3e6))) } }), 'too-large'),
  one('theme', () => beside('theme', root('theme', `<themeElements>${x}</themeElements>`)), 'too-large'),
  one('metadata', () => beside('sheetMetadata', root('metadata', `<cellMetadata>${x}</cellMetadata>`)), 'too-large'),
  one('properties', () => ({ sheets: [SHEET], parts: { '_rels/.rels': '<Relationships><Relationship Id="a" Type="x/officeDocument" Target="xl/workbook.xml"/><Relationship Id="b" Type="x/core-properties" Target="core.xml"/></Relationships>', 'core.xml': root('coreProperties', x) } }), 'too-large'),
  one('the private part', () => beside('customXml', `<w xmlns="urn:y11n-spreadsheet:workbook">[${'[],'.repeat(MANY * 2)}[]]</w>`), 'too-large'),
  one('comments', () => related('comments', root('comments', `<authors>${x}</authors>`)), 'too-large'),
  one('threads', () => related('threadedComment', root('ThreadedComments', x)), 'too-large'),
  one('people', () => ({ ...beside('person', root('personList', x)), related: [['threadedComment', 'xl/t.xml', '<ThreadedComments/>']] }), 'too-large'),
  one('drawings of notes', () => ({ sheets: [SHEET], related: [['comments', 'xl/c.xml', '<comments><commentList><comment ref="A1"><text><t>x</t></text></comment></commentList></comments>'], ['vmlDrawing', 'xl/v.xml', '<x:Visible/>'.repeat(MANY)]] }), 'comment-details'),
  one('tables', () => related('table', `<table ref="A1:B2" name="t"><tableColumns>${x}</tableColumns></table>`), 'too-large'),
  one('drawings', () => related('drawing', root('wsDr', x), DRAWING), 'too-large'),
  one('charts', () => chart(x), 'too-large'),
  one('slicers', () => related('slicer', root('slicers', x)), 'too-large'),
  one('slicer caches', () => ({ ...beside('slicerCache', root('slicerCacheDefinition', `<extLst>${x}</extLst>`)), related: [['slicer', 'xl/s.xml', '<slicers/>']] }), 'too-large'),
  one('pivot tables', () => related('pivotTable', root('pivotTableDefinition', `<rowItems>${x}</rowItems>`)), 'pivot-tables'),
  one('timelines', () => related('timeline', root('timelines', x)), 'too-large'),
  // A rule's formulas for each of its ranges, on every sheet
  one(
    'rules: long formulas over many ranges',
    () => {
      const formula = `<formula>${`A1&amp;"${'x'.repeat(250)}"&amp;`.repeat(30)}1</formula>`;
      const rule = `<conditionalFormatting sqref="${list(1000, (i) => `B${2 * i + 1}`).join(' ')}"><cfRule type="cellIs" operator="between" priority="1">${formula}${formula}</cfRule></conditionalFormatting>`;
      return { sheets: list(Math.max(1, scaled(64)), () => SHEET + rule) };
    },
    'too-large'
  ),
  one(
    'rules: many that can not be, beside many cells',
    () => {
      const row = `<row>${'<c s="1"/>'.repeat(100)}</row>`;
      const rules = `<conditionalFormatting sqref="A1:A9">${list(scaled(1000), (i) => `<cfRule type="containsText" priority="${i}" operator="containsText" text=""/>`).join('')}</conditionalFormatting>`;
      return { sheets: list(4, () => `<sheetData>${row.repeat(scaled(2500))}</sheetData>${rules}`), styles: BOLD };
    },
    'conditional-formats',
    ''
  ),
  one('cells: a million with nothing but a format', () => ({ sheets: list(4, () => `<sheetData>${`<row>${'<c s="1"/>'.repeat(100)}</row>`.repeat(scaled(2500))}</sheetData>`), styles: BOLD }), '', ''),
  one('formats: long ones of many numbers', () => ({ sheets: [`<sheetData>${`<row>${'<c><v>1</v></c>'.repeat(100)}</row>`.repeat(scaled(2500))}</sheetData>`], styles: formatted(LONG_FORMATS) }), '', ''),
  one(
    'formats: long ones of filtered numbers',
    () => {
      const columns = list(10, (i) => `<filterColumn colId="${i}"><filters><filter val="1"/></filters></filterColumn>`).join('');
      return { sheets: [`<sheetData>${`<row>${list(10, (i) => `<c><v>${i}</v></c>`).join('')}</row>`.repeat(scaled(25_000))}</sheetData><autoFilter ref="A1:J${scaled(25_000)}">${columns}</autoFilter>`], styles: formatted(LONG_FORMATS) };
    },
    '',
    ''
  ),
  one('formulas: variables in each other', () => ({ sheets: [`<sheetData>${`<row><c><f>${nested(600)}</f></c></row>`.repeat(scaled(12_000))}</sheetData>`] }), ''),
  one('formulas: interest of a million periods', () => ({ sheets: [same(scaled(15_000), 'CUMIPMT(0.01,1000000,1000,1,1000000,0)')] }), '', ''),
  one('formulas: numbers as long texts', () => ({ sheets: [same(scaled(1500), 'SUM(LEN(TEXT(SEQUENCE(20000),REPT("0",250))))')] }), ''),
  // Each reads all those below it, which would all wait for the last one with their values
  one('formulas: ranges read for each other', () => ({ sheets: [`<sheetData>${list(100, (i) => `<row r="${i + 1}"><c r="A${i + 1}"><f>SUM(A${i + 2}:J${scaled(900_000)})</f></c></row>`).join('')}<row r="${scaled(900_000)}"><c><v>1</v></c></row></sheetData>`] }), ''),
  ...HOLDING.map((make, i) => one(`formulas: arrays held at once (${i + 1})`, () => ({ sheets: [`<sheetData><row><c><f>${escaped(make(scaled(10_000_000), 40, i))}</f></c></row></sheetData>`] }), '')),
  ...(['comments', 'pivotTable', 'slicer', 'table'] as const).map((type) =>
    one(`relationships: of ${type}`, () => ({ sheets: [SHEET], parts: { [SHEET_RELATIONS]: relationships(scaled(400_000), (i) => `<Relationship Id="a${i}" Type="x/${type}" Target="${i}.xml"/>`) } }), type === 'pivotTable' ? 'pivot-tables' : '')
  ),
];

/** What random files are made of: how often things are there, how long texts are and how deep they go. */
interface Sizes {
  /** Two counts whose product says how much there is */
  n: number;
  m: number;
  /** How many sheets have it */
  sheets: number;
  length: number;
  depth: number;
  /** Which of several forms */
  form: number;
}

/** What one kind of thing adds to a file. `id()` names a relation of the sheet to a part. */
interface Part {
  cells?: string;
  /** Elements of the sheet after its cells */
  sheet?: string;
  workbook?: string;
  styles?: string;
  strings?: string;
  related?: Array<[type: string, path: string, xml: string]>;
  parts?: Record<string, string>;
  relations?: Array<[type: string, path: string]>;
}

/** Characters one kind of thing may have in a file: many times what a small file holds */
const LONGEST = scaled(30_000_000);
/** The same thing over and over, up to `LONGEST` characters. */
function repeated(count: number, make: (i: number) => string, most = LONGEST): string {
  const out: string[] = [];
  let length = 0;
  for (let i = 0; i < count && length < most; i++) {
    const text = make(i);
    out.push(text);
    length += text.length;
  }
  return out.join('');
}
const letters = (col: number): string => (col >= 26 ? letters(Math.floor(col / 26) - 1) : '') + String.fromCharCode(65 + (col % 26));
const ref = (i: number, cols = 100) => `${letters(i % cols)}${1 + Math.floor(i / cols)}`;
/** A text of about a length, cut only between two of what it is made of */
const long = (text: string, length: number) => text.repeat(Math.ceil(length / text.length));
/** Formulas of a length and depth, some of which ask for much when they are computed */
const FORMULAS: ReadonlyArray<(s: Sizes, i: number) => string> = [
  (_, i) => `A${i + 1}*2+$B$1`,
  ({ length }) => `${long('A1+', length)}1`,
  ({ length }) => `${long(`LEN("${'x'.repeat(200)}")+`, length)}1`,
  ({ depth }) => `${'('.repeat(depth)}A1${')'.repeat(depth)}`,
  ({ depth }) => `${'IF(A1,'.repeat(depth % 60)}1${')'.repeat(depth % 60)}`,
  (_, i) => `SUM(${ref(i % 5000)}:Z9999)`,
  () => 'SEQUENCE(400,500)',
  (_, i) => `REPT("x",${32000 - (i % 9)})`,
  (_, i) => `COUNTIF($A$1:$Z$9999,"*${i}*")`,
  () => 'SUM(A:A)',
  (_, i) => `OFFSET(A1,0,0,${1 + (i % 500)},20)`,
  (_, i) => `MMULT(SEQUENCE(400,400),SEQUENCE(400,400)+${i})`,
  (_, i) => `REDUCE(0,SEQUENCE(9999),LAMBDA(a,b,a+b*${i}))`,
  (_, i) => `[1]Other!A${i}`,
  ({ length }) => `"${long('ab ', Math.min(length, 250))}"&A1`,
  (_, i) => `VLOOKUP("*${i}*",$A$1:$Z$9999,2,FALSE)`,
  (_, i) => `T1[[#This Row],[c0]]*${i}`,
  (_, i) => `A${i + 2}`,
  (_, i) => `INDIRECT("A"&${i + 2})`,
  () => 'a b c(',
  ({ length }) => nested(length % 800),
  ({ length }) => nested(length % 800, 'LAMBDA'),
  ({ length }, i) => `TEXT(SEQUENCE(${(length * 7) % 30_000}),"${LONG_FORMATS[i % LONG_FORMATS.length]}")`,
  (_, i) => `SUM(A${i + 2}:J${900_000 + (i % 7)})`,
  ({ n, m, depth, length }, i) => HOLDING[(length + i) % HOLDING.length](1 + ((n * m) % 10_000_000), 1 + Math.floor(depth / 4), i),
  (s, i) => extreme(s, i),
  (s, i) => extreme({ ...s, depth: s.depth + 1 }, i),
];
/** A built-in function with arguments that ask for much, each time others */
const FUNCTIONS = new FormulaEngine().functionNames();
const ARGUMENTS = ['0', '1', '2', '0.01', '1000000', '999999', '1E9', '1E15', '-1', '45000', '5E-324', '$A$1:$Z$9999', '$A$1:$A$20000', 'SEQUENCE(1000)', 'SEQUENCE(1000000)', 'REPT("a",32767)', '"*a*?b"', '"&gt;5"', 'TRUE', 'LAMBDA(a,b,a+b)', ''];
function extreme({ n, m, length, depth }: Sizes, i: number): string {
  const name = FUNCTIONS[(length + i * 7) % FUNCTIONS.length];
  return `${name}(${list(1 + (depth % 6), (k) => ARGUMENTS[(n + m * (k + 1) + i * (k + 3) + k * k) % ARGUMENTS.length]).join()})`.replace(/&gt;/g, '>');
}
const formula = (s: Sizes, i: number): string => escaped(FORMULAS[s.form % FORMULAS.length](s, i));
/** Many ranges, or few large ones, some over each other */
const ranges = ({ m, form }: Sizes, i = 0): string => repeated(m, (k) => (form % 3 === 0 ? `${ref(2 * k + i)} ` : form % 3 === 1 ? `A${1 + k}:XFD${9999 - (k % 5000)} ` : `B${1 + k * 2}:C${1 + k * 2} `), LONGEST / 10).trim();
const TABLE_STYLE = '<tableStyleInfo name="TableStyleMedium2"/>';
const threads = 'http://schemas.microsoft.com/office/2017/10/relationships';

const PARTS: Readonly<Record<string, (s: Sizes) => Part>> = {
  cells: (s) => {
    const kinds: Array<(i: number) => string> = [
      (i) => `<v>${i}</v>`, () => '', (i) => `<f>${formula(s, i)}</f><v>1</v>`, (i) => (i ? '<f t="shared" si="0"/>' : `<f t="shared" si="0" ref="A1:XFD9999">${formula(s, 0)}</f>`), () => `<f t="array" ref="A1:C3">${formula(s, 0)}</f>`,
      (i) => `<f t="shared" si="${i}" ref="A1:C9">${formula(s, i)}</f>`,
    ];
    const kind = kinds[s.form % kinds.length];
    const types = ['', ' s="1"', ' t="s"', ' t="str"', ' t="d"', ' t="b"', ' t="e"'];
    const cols = 1 + (s.m % 200);
    const text = types[s.length % types.length] === ' t="s"';
    let i = 0;
    return { strings: '<si><t>x</t></si>', cells: repeated(s.n, () => `<row>${repeated(cols, () => `<c${types[s.length % types.length]}>${text ? '<v>0</v>' : kind(i++)}</c>`)}</row>`) };
  },
  formats: (s) => {
    const codes = [...LONG_FORMATS, long(LONG_FORMATS[s.form % LONG_FORMATS.length], s.length % 5000), '0.0%', '[Red]#,##0.00;"none"'.replace(/"/g, '&quot;')];
    const cols = 1 + (s.m % 200);
    const columns = repeated(Math.min(cols, s.depth), (i) => `<filterColumn colId="${i}"><filters>${repeated(1 + (s.length % 50), (k) => `<filter val="${k}"/>`)}</filters></filterColumn>`);
    return {
      styles: formatted(codes),
      cells: repeated(s.n, (i) => `<row r="${1 + i}"${s.form % 5 ? '' : ' hidden="1"'}>${repeated(cols, (c) => `<c s="${(c + s.form) % codes.length}">${s.form % 4 === 1 ? `<f>${ref(c)}+1</f>` : ''}<v>${s.form % 2 ? i : (i * c) / 7}</v></c>`)}</row>`),
      sheet: s.form % 3 ? `<autoFilter ref="A1:${letters(cols - 1)}${s.n + 1}">${columns}</autoFilter>` : '',
    };
  },
  texts: (s) => ({ cells: repeated(s.n, (i) => `<row r="${5000 + i}"><c t="inlineStr"><is>${repeated(1 + (s.m % 50), () => `<r><t>${long(['=x"', 'ab ', '_x0041_', '&lt;', '\n'][s.form % 5], s.length)}</t></r>`)}</is></c></row>`) }),
  strings: (s) => ({
    strings: repeated(s.m, () => `<si><t>${long(['=x"', 'ab ', '_x0041_', '&lt;'][s.form % 4], s.length)}</t></si>`),
    cells: repeated(s.n, (i) => `<row r="${5000 + i}">${repeated(100, (c) => `<c t="s"><v>${(i + c) % Math.min(s.m, Math.ceil(LONGEST / (s.length + 50)))}</v></c>`)}</row>`),
  }),
  styles: (s) => ({
    styles:
      `<numFmts>${repeated(s.n, (i) => `<numFmt numFmtId="${164 + i}" formatCode="${long(['0.0&quot;x&quot;', '#,##0', '[Red]0', 'yyyy'][s.form % 4], s.length % 300)}"/>`)}</numFmts><fonts>${repeated(s.m, (i) => `<font><sz val="${i % 99}"/><name val="${long('Font', s.length % 5000)}"/></font>`)}</fonts>` +
      `<cellXfs>${repeated(s.n, (i) => `<xf numFmtId="${164 + i}" fontId="${i % s.m}"/>`)}</cellXfs><dxfs>${repeated(s.m, () => '<dxf><font><b/></font></dxf>')}</dxfs>`,
    cells: repeated(s.n, (i) => `<row r="${5000 + i}">${repeated(100, (c) => `<c s="${(i * 100 + c) % s.n}"/>`)}</row>`),
  }),
  conditional: (s) => ({
    sheet: repeated(s.n, (i) => {
      const f = `<formula>${formula(s, i)}</formula>`;
      const kinds = [
        `<cfRule type="cellIs" operator="between" priority="${i}">${f}${f}</cfRule>`, `<cfRule type="expression" priority="${i}" dxfId="${i % 5}">${f}</cfRule>`, `<cfRule type="containsText" operator="containsText" text="${long('ab', s.length % 300)}" priority="1">${f}</cfRule>`,
        `<cfRule type="colorScale" priority="1"><colorScale>${repeated(s.depth, () => '<cfvo type="min"/><color rgb="FF00FF00"/>')}</colorScale></cfRule>`, '<cfRule type="containsText" text=""/>', `<cfRule type="top10" rank="${i}"/>`,
      ];
      return `<conditionalFormatting sqref="${ranges(s, i)}">${repeated(1 + (s.depth % 20), () => kinds[s.length % kinds.length])}</conditionalFormatting>`;
    }),
  }),
  validation: (s) => ({
    sheet: `<dataValidations>${repeated(s.n, (i) => `<dataValidation type="${['list', 'whole', 'custom', 'textLength'][s.length % 4]}" sqref="${ranges(s, i)}"><formula1>${s.length % 8 < 4 ? `"${long('abc,', s.length)}"` : formula(s, i)}</formula1><formula2>${formula(s, i)}</formula2></dataValidation>`)}</dataValidations>`,
  }),
  merges: (s) => ({ sheet: `<mergeCells>${repeated(s.n * s.m, (i) => `<mergeCell ref="${[`A${2 * i + 1}:B${2 * i + 1}`, `A1:B${i + 2}`, `${ref(i)}:XFD1048576`, `${ref(3 * i, 300)}:${ref(3 * i + 1, 300)}`][s.form % 4]}"/>`)}</mergeCells>` }),
  lines: (s) => ({
    sheet: `<cols>${repeated(s.n, (i) => `<col min="${1 + (s.form % 2 ? i : 0)}" max="16384" width="${i % 99}" customWidth="1" hidden="${i % 2}"/>`)}</cols>`,
    cells: repeated(s.n * s.m, (i) => `<row r="${1 + ((2 * i) % 1_048_576)}" ht="${1 + (i % 400)}" customHeight="1" hidden="${s.form % 2}"/>`),
  }),
  filter: (s) => ({
    sheet: `<autoFilter ref="A1:${letters(s.m % 16384)}${[9, 9999, 1048576][s.form % 3]}">${repeated(s.m, (i) => `<filterColumn colId="${i}"><filters>${repeated(s.n, (k) => `<filter val="${s.form % 2 ? k : long('x', s.length % 200)}"/>`)}</filters></filterColumn>`)}</autoFilter>`,
  }),
  scenarios: (s) => ({ sheet: `<scenarios>${repeated(s.n, (i) => `<scenario name="${s.form % 2 ? i : 'same'}" comment="${long('c', s.length)}">${repeated(s.m, (k) => `<inputCells r="${ref(k)}" val="${long('=1+', s.length % 9000)}"/>`)}</scenario>`)}</scenarios>` }),
  sparklines: (s) => ({
    sheet: `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><sparklineGroups>${repeated(s.n, () => `<sparklineGroup><sparklines>${repeated(s.m, (k) => `<sparkline><f>${s.form % 2 ? formula(s, k) : `Sheet1!A${k + 1}:Z${k + 1}`}</f><sqref>${s.form % 3 ? `AA${k + 1}` : `A1:XFD${k + 1}`}</sqref></sparkline>`)}</sparklines></sparklineGroup>`)}</sparklineGroups></ext></extLst>`,
  }),
  tables: (s) => {
    const paths = list(Math.min(s.n, 3000), (i) => `xl/tables/t${s.form % 2 ? i : 0}.xml`);
    const table = (i: number) =>
      `<table id="${i}" name="T${i}" displayName="T${i}" ref="A${1 + 3 * i}:${letters(s.m - 1)}${2 + 3 * i}"><autoFilter ref="A${1 + 3 * i}:${letters(s.m - 1)}${2 + 3 * i}"/><tableColumns>${repeated(s.m, (k) => `<tableColumn id="${k}" name="${s.form % 3 ? `c${k}` : 'same'}"><calculatedColumnFormula>${formula(s, k)}</calculatedColumnFormula></tableColumn>`, LONGEST / paths.length)}</tableColumns>${TABLE_STYLE}</table>`;
    return { related: paths.map((path, i) => ['table', path, table(i)]) };
  },
  comments: (s) => ({
    related: [
      ['comments', 'xl/c.xml', root('comments', `<authors>${repeated(s.m, () => `<author>${long('Ann', s.length % 3000)}</author>`)}</authors><commentList>${repeated(s.n, (i) => `<comment ref="${s.form % 2 ? 'A1' : ref(i)}" authorId="${i % s.m}"><text><t>${long('Text ', s.length)}</t></text></comment>`)}</commentList>`)],
      [`${threads}/threadedComment`, 'xl/t.xml', root('ThreadedComments', repeated(s.n, (i) => `<threadedComment ref="${s.form % 2 ? 'A1' : ref(i)}" id="{${i}}" ${s.form % 3 ? `parentId="{${s.form % 2 ? 0 : i - 1}}"` : ''} personId="{${i % s.m}}"><text>${long('Text ', s.length)}</text></threadedComment>`))],
    ],
    parts: { 'xl/p.xml': root('personList', repeated(s.m, (i) => `<person id="{${i}}" displayName="${long('Ann', s.length % 3000)}"/>`)) },
    relations: [[`${threads}/person`, 'xl/p.xml']],
  }),
  drawings: (s) => ({
    related: [['drawing', 'xl/d.xml', root('wsDr', repeated(s.n, (i) => `<twoCellAnchor><from><col>${s.form % 2 ? 1 : 16000}</col><row>${s.form % 3 ? i : 1048000}</row></from><to><col>16383</col><row>1048575</row></to>${FRAME}</twoCellAnchor>`))]],
    parts: {
      'xl/_rels/d.xml.rels': '<Relationships><Relationship Id="c" Type="x/chart" Target="chart.xml"/></Relationships>',
      'xl/chart.xml': root(
        'chartSpace',
        `<chart><title><tx><rich>${repeated(s.depth, () => `<p><r><t>${long('Title', s.length % 9000)}</t></r></p>`)}</rich></tx></title><plotArea><barChart>${repeated(s.m, (i) => `<ser><cat><strRef><f>Sheet1!$A$1:$A$9999</f></strRef></cat><val><numRef><f>${s.form % 4 ? `Sheet1!$${letters(1 + (i % 200))}$1:$${letters(1 + (i % 200))}$9999` : formula(s, i)}</f></numRef></val></ser>`, LONGEST / 4)}</barChart></plotArea></chart>`
      ),
    },
    sheet: '<drawing r:id="rId1"/>',
  }),
  slicers: (s) => ({
    related: [
      ['slicer', 'xl/slicers/s.xml', root('slicers', repeated(s.n, (i) => `<slicer name="S${s.form % 2 ? i : 0}" cache="C${i % s.m}" caption="${long('S', s.length % 3000)}"/>`))],
      ['drawing', 'xl/d.xml', root('wsDr', repeated(s.n, (i) => `<twoCellAnchor>${PLACE}<graphicFrame><graphic><graphicData><slicer name="S${i}"/></graphicData></graphic></graphicFrame></twoCellAnchor>`))],
    ],
    workbook: repeated(s.m, (i) => `<slicerCaches><slicerCache r:id="x${i + 1}"/></slicerCaches>`),
    parts: { 'xl/cache.xml': '<slicerCacheDefinition name="C0" sourceName="c0"><extLst><ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"><tableSlicerCache tableId="0" column="0"/></ext></extLst></slicerCacheDefinition>' },
    relations: list(Math.min(s.m, 30_000), () => ['slicerCache', 'xl/cache.xml'] as [string, string]),
  }),
  names: (s) => ({
    workbook: `<definedNames>${repeated(s.n * s.m, (i) => `<definedName name="${s.form % 3 ? `n${i}` : 'same'}"${s.form % 4 ? '' : ` localSheetId="${i % 5}"`}>${s.depth % 3 === 0 ? `n${i + 1}+n${i + 2}` : s.depth % 3 === 1 ? `n${i - 1}*2` : formula(s, i)}</definedName>`)}</definedNames>`,
    cells: `<row r="9000">${repeated(100, (i) => `<c><f>n${i}+SUM(n1)</f></c>`)}</row>`,
  }),
  arrays: (s) => ({
    cells: repeated(Math.min(s.sheets * 3, 100), (i) => `<row r="${1 + i}"><c><f>${escaped(HOLDING[(s.form + i) % HOLDING.length](1 + ((s.n * s.m) % 10_000_000), 1 + (s.depth % 40), i))}</f></c>${s.form % 2 ? `<c><f>SUM(A${2 + i}:J${1 + ((s.n * 7) % 1_000_000)})</f></c>` : ''}</row>`),
  }),
  relationships: (s) => ({ parts: { [SHEET_RELATIONS]: root('Relationships', repeated(s.n * s.m, (i) => `<Relationship Id="r${s.form % 2 ? i : 0}" Type="x/${['comments', 'drawing', 'table', 'slicer', 'pivotTable', 'threadedComment', 'vmlDrawing', 'hyperlink'][s.length % 8]}" Target="../../xl/worksheets/sheet1.xml"${s.form % 5 ? '' : ' TargetMode="External"'}/>`)) } }),
  unknown: (s) => ({ sheet: repeated(s.n, () => `<novelty a="${long('x', s.length)}">${'<y>'.repeat(s.depth)}${repeated(s.m, () => '<z/>', 1e5)}${'</y>'.repeat(s.depth)}</novelty>`) }),
  memo: (s) => ({
    parts: { 'xl/memo.xml': `<w xmlns="urn:y11n-spreadsheet:workbook" version="1">{"sheets":[{"id":"a","ids":{"merges":[${repeated(s.n, (i) => `["m${s.form % 2 ? i : 0}","A1"],`, LONGEST / 4)}["x","A1"]],"pivots":[${repeated(s.m, (i) => `["p${i}","${ref(i)}"],`, LONGEST / 4)}["p","A1"]]},"comments":[${repeated(s.n, (i) => `"c${i}",`, LONGEST / 4)}"c"]${s.form % 3 ? '' : `,"kept":{"hash":"x","sheet":${'{"a":'.repeat(s.depth)}1${'}'.repeat(s.depth)}}`}}]}</w>` },
    relations: [['customXml', 'xl/memo.xml']],
  }),
};

/** Counts from 1 up, small ones as likely as large ones */
const upTo = (most: number) => fc.noBias(fc.integer({ min: 0, max: 1000 })).map((share) => Math.round(most ** (share / 1000)));
const sizes: fc.Arbitrary<Sizes> = fc.record({ n: upTo(scaled(1e6)), m: upTo(scaled(1e5)), sheets: fc.oneof({ weight: 3, arbitrary: fc.constant(1) }, upTo(64)), length: upTo(40_000), depth: upTo(200), form: fc.noBias(fc.nat(59)) });

/** The parts of a random file, by kind and size: as text it says how to make it again. */
export const recipe = fc.array(fc.tuple(fc.constantFrom(...Object.keys(PARTS)), sizes), { minLength: 1, maxLength: 3 });
export type Recipe = Array<[kind: string, sizes: Sizes]>;

export function cook(made: Recipe): SmallFile {
  const all = made.map(([kind, of]) => PARTS[kind](of));
  const join = (key: 'cells' | 'sheet' | 'workbook' | 'styles' | 'strings') => all.map((part) => part[key] ?? '').join('');
  const sheet = `<sheetData>${join('cells')}</sheetData>${join('sheet')}`;
  // The first one has all, the others what fits
  const most = Math.max(1, Math.min(...made.map(([, of]) => of.sheets), Math.floor((2 * LONGEST) / sheet.length)));
  return {
    sheets: list(most, () => sheet),
    ...(join('workbook') ? { workbook: join('workbook') } : {}),
    ...(join('styles') ? { styles: join('styles') } : {}),
    ...(join('strings') ? { strings: join('strings') } : {}),
    related: all.flatMap((part) => part.related ?? []),
    parts: Object.assign({}, ...all.map((part) => part.parts ?? {})),
    relations: all.flatMap((part) => part.relations ?? []),
  };
}
