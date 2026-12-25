/** Formula text of files as the grid has it (`../formulas.ts` says what differs). */
import { type Token, MAX_FORMULA_LENGTH, formatStruct, isValidName, parseFormula, sheetPrefix, tokenizeFormula } from '../../engine/parser.js';
import { foldCase } from '../../engine/values.js';
import { type Segment, Analysis, PREFIX, Rewriter, isIntersection, plainFunction, words } from '../formulas.js';

/** What is known of the workbook when its formulas are read. A `sheet` is where a name is used, as the file calls it; null for a name as it is here. */
export interface ReadNames {
  /** Whether a function exists, by its name in upper case */
  hasFunction(name: string): boolean;
  /** Whether a defined name stands for several cells */
  isMany(name: string, sheet: string | null): boolean;
  /** Whether there is a defined name (a LAMBDA can be called by it) */
  hasName(name: string, sheet: string | null): boolean;
  /** Whether a name or a table is in the file but not here, so that nothing can be worked out with it */
  isGone(name: string, sheet: string | null): boolean;
  /** Functions there are none of in what a name stands for */
  unknownIn(name: string, sheet: string | null): readonly string[];
  /** Whether a cell is in a pivot table of the file, which is only its values here; for null, whether there are any */
  isPivot(sheet: string, cell: { row: number; col: number } | null): boolean;
  /** What a name is called here, as read on a sheet (or with one in front); null when it is the same */
  nameFor(name: string, sheet: string): string | null;
  /** What a sheet is called here; null when it is the same, undefined when there is none */
  sheetFor(name: string): string | null | undefined;
}

/** Where a formula is, and how the file says it is to be evaluated. */
export interface ReadPlace {
  sheet: string;
  /** The table the cell is in, by name */
  table?: string;
  /** `plain`: gives one value; `array`: calculates with arrays; `cell`: does so too, but shows only the first value */
  as: 'plain' | 'array' | 'cell';
}

export type ReadFormula =
  | { formula: string; unknown: string[] }
  /** It can't be a formula here: it reads another file or source, or a pivot table by its fields, or has something the parser doesn't know */
  | { formula: null; reason: 'external' | 'pivot' | 'unsupported' };

const UNSUPPORTED: ReadFormula = { formula: null, reason: 'unsupported' };
const PIVOT: ReadFormula = { formula: null, reason: 'pivot' };
const EXTERNAL: ReadFormula = { formula: null, reason: 'external' };
/** Functions that ask a server or another program: nothing in the workbook gives their values. (A host can register one of its own.) */
const OUTSIDE = words(`
  CALL COPILOT CUBEKPIMEMBER CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE DETECTLANGUAGE PY REGISTER.ID RTD SQL.REQUEST STOCKHISTORY TRANSLATE WEBSERVICE`);
const QUOTED_SHEET = /'((?:[^']|'')+)'!/y;
const SHEET = /([\p{L}_][\p{L}\p{N}_.]*)!/uy;
const NAME = /[\p{L}_\\][\p{L}\p{N}_.\\?]*/uy;

/** `Sales!Rate` and `[0]!Rate` by the name the workbook has for it now, and where those of a sheet are; null when that isn't it. */
function unscopeNames(body: string, names: ReadNames): { body: string; known: Set<number> } | null {
  const known = new Set<number>();
  let out = '';
  let changed = false;
  // Bound, here and below: the length of a formula, counted by who has it read (`BookNames.read()`)
  for (let i = 0; i < body.length; ) {
    const c = body[i];
    if (c === '"') {
      const end = body.indexOf('"', i + 1);
      if (end < 0) return null;
      out += body.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (body.startsWith('[0]!', i)) {
      i += 4;
      changed = true;
      continue;
    }
    QUOTED_SHEET.lastIndex = SHEET.lastIndex = i;
    const m = c === "'" ? QUOTED_SHEET.exec(body) : SHEET.exec(body);
    if (!m && c === "'") return null;
    if (m) {
      const at = i + m[0].length;
      const sheet = m[1].replace(/''/g, () => "'");
      NAME.lastIndex = at;
      const name = NAME.exec(body)?.[0];
      if (name && isValidName(name) && body[at + name.length] !== ':') {
        if (names.sheetFor(sheet) === undefined || names.isGone(name, sheet)) return null;
        known.add(out.length);
        out += names.nameFor(name, sheet) ?? name;
        i = at + name.length;
        changed = true;
      } else {
        out += m[0];
        i = at;
      }
      continue;
    }
    NAME.lastIndex = i;
    const word = NAME.exec(body)?.[0] ?? c;
    out += word;
    i += word.length;
  }
  return changed ? { body: out, known } : null;
}

/**
 * A formula of a file (without `=`) as the grid has it.
 */
export function readFormula(text: string, place: ReadPlace, names: ReadNames): ReadFormula {
  let body = text.replace(/^\s*=/, '');
  if (body.trim() === '' || body.length > MAX_FORMULA_LENGTH * 2) return UNSUPPORTED;
  let tokens: Token[];
  let analysis: Analysis;
  let known: ReadonlySet<number> = new Set();
  /** Where a name is looked up from */
  const from = (token: Token) => (known.has(token.start) ? null : place.sheet);
  try {
    try {
      tokens = tokenizeFormula(body);
    } catch (e) {
      const unscoped = body.includes('!') ? unscopeNames(body, names) : null;
      if (unscoped === null) return /\[\d+\][^"]*!/.test(body.slice(0, 1000)) ? EXTERNAL : UNSUPPORTED;
      ({ body, known } = unscoped);
      tokens = tokenizeFormula(body);
    }
    if (readsAnotherFile(tokens)) return EXTERNAL;
    if (spansSheets(tokens)) return UNSUPPORTED;
    analysis = new Analysis(tokens, (name, token) => names.isMany(name, from(token)));
  } catch {
    return UNSUPPORTED;
  }
  const out = new Rewriter(body, tokens);
  const unknown = new Set<string>();
  // Bound: the tokens
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    if (token.type === 'FUNC') {
      const name = plainFunction(token.value);
      const source = out.source(i).replace(PREFIX, '');
      if (name === 'ANCHORARRAY' || name === 'SINGLE') {
        const { close, segments } = analysis.brackets.get(i + 1)!;
        const [inner] = segments;
        out.replaced.set(i, name === 'SINGLE' ? '@' : '');
        const one = isOneOperand(tokens, inner, analysis);
        if (name === 'ANCHORARRAY' || one) {
          out.replaced.set(i + 1, '');
          out.replaced.set(close, name === 'SINGLE' ? '' : '#');
        }
      } else if (/^_xlpm\./i.test(source)) out.replaced.set(i, source.slice(6));
      else {
        const sheet = from(token);
        const variable = analysis.variables.has(i);
        if (!variable && !names.hasFunction(name) && names.isGone(source, sheet)) return UNSUPPORTED;
        const renamed = sheet === null ? null : names.nameFor(source, sheet);
        const named = names.hasName(source, sheet);
        if (!variable && !named) {
          if (OUTSIDE.has(name) && !names.hasFunction(name)) return EXTERNAL;
          if (name === 'GETPIVOTDATA' && readsPivot(tokens, analysis.brackets.get(i + 1)?.segments[1], place, names)) return PIVOT;
        }
        // Bound: `unknownIn()` counts them
        if (named && !variable) for (const f of names.unknownIn(source, sheet)) unknown.add(f);
        out.replaced.set(i, variable ? source : renamed ?? (named ? source : name));
        if (!named && !variable && !names.hasFunction(name)) unknown.add(name);
      }
    } else if (token.type === 'NAME') {
      const plain = token.value.replace(/^(?:_xlpm|_xleta)\./i, '');
      const struct = tokens[i + 1]?.type === 'STRUCT';
      if (plain !== token.value) out.replaced.set(i, plain);
      else if (!analysis.variables.has(i)) {
        const sheet = from(token);
        if (names.isGone(token.value, sheet)) return UNSUPPORTED;
        // Bound: the same
        if (!struct) for (const f of names.unknownIn(token.value, sheet)) unknown.add(f);
        const renamed = struct || sheet === null ? null : names.nameFor(token.value, sheet);
        if (renamed !== null) out.replaced.set(i, renamed);
      }
    } else if (token.type === 'STRUCT') {
      const struct = { ...token.struct! };
      // A line break in a heading is a space in the column's name
      if (struct.from !== undefined) struct.from = struct.from.replace(/\r?\n/g, () => ' ');
      if (struct.to !== undefined) struct.to = struct.to.replace(/\r?\n/g, () => ' ');
      const table = tokens[i - 1]?.type === 'NAME' ? tokens[i - 1].value : null;
      const own = table !== null && place.table !== undefined && foldCase(table) === foldCase(place.table) && struct.items.length === 1 && struct.items[0] === 'row';
      if (own) out.replaced.set(i - 1, '');
      out.replaced.set(i, table !== null && struct.items.length === 0 && struct.from === undefined ? '' : formatStruct(struct));
    } else if (token.type === 'REF' && token.ref!.sheet !== undefined) {
      const sheet = names.sheetFor(token.ref!.sheet);
      if (sheet === undefined) return UNSUPPORTED;
      if (sheet !== null) out.replaced.set(i, sheetPrefix(sheet) + body.slice(token.refStart, token.end));
    }
  }
  if (place.as === 'plain') {
    // Bound: the tokens
    for (const { from, kind } of analysis.findings) {
      // `ANCHORARRAY(…)` and the like go away: `@` goes in front of what was in it
      if (kind === 'one' && !isIntersection(tokens[from - 1])) out.before.set(from, '@');
    }
  }
  let formula = out.text();
  const several = analysis.findings.some((f) => (place.as === 'cell' ? f.shown && f.kind !== 'dynamic' : place.as === 'plain' && f.kind === 'constant'));
  if (several && !isIntersection(tokens[0])) formula = `@(${formula})`;
  try {
    parseFormula(formula);
  } catch {
    return UNSUPPORTED;
  }
  return { formula: `=${formula}`, unknown: [...unknown] };
}

/** Whether what is in parentheses means the same without them after `@`. */
function isOneOperand(tokens: Token[], { from, to, operator }: Segment, analysis: Analysis): boolean {
  if (operator || from >= to || isIntersection(tokens[from])) return false;
  const last = analysis.brackets.get(tokens[from].type === 'FUNC' ? from + 1 : from)?.close ?? from;
  return to === last + 1 || (to === from + 2 && (tokens[from + 1].type === 'STRUCT' || tokens[from + 1].type === 'HASH'));
}

/** Whether an argument says a cell of a pivot table; what only a calculation tells may be one. */
function readsPivot(tokens: Token[], argument: Segment | undefined, place: ReadPlace, names: ReadNames): boolean {
  if (!argument) return false;
  const { type, ref } = tokens[argument.from];
  const known = type === 'REF' && !argument.operator && ref?.kind !== 'cols' && ref?.kind !== 'rows';
  return names.isPivot(ref?.sheet ?? place.sheet, known ? { row: ref!.start.row, col: ref!.start.col } : null);
}

/** `[1]Sheet1!A1`, `'[1]My sheet'!A1`, `[1]!Name` */
function readsAnotherFile(tokens: Token[]): boolean {
  return tokens.some((token, i) => {
    if (token.ref?.sheet?.includes('[')) return true;
    return token.type === 'STRUCT' && tokens[i - 1]?.type !== 'NAME' && /^\[\d+\]$/.test(token.value);
  });
}

/** `Sheet1:Sheet3!A1`, `'Q1:Q4'!A1` */
function spansSheets(tokens: Token[]): boolean {
  return tokens.some((token, i) => {
    if (token.ref?.sheet === undefined) return false;
    if (token.ref.sheet.includes(':')) return true;
    const before = tokens[i - 2];
    return tokens[i - 1]?.type === 'COLON' && (before.type === 'NAME' || before.type === 'NUMBER' || (before.type === 'REF' && before.ref!.sheet === undefined));
  });
}
