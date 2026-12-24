/**
 * Formula text as files have it and as the grid has it, both ways. The
 * language is the same; what differs:
 *
 * - functions newer than Excel 2007 have a prefix (`_xlfn.`, `_xlfn._xlws.`),
 *   as do variables of LET and LAMBDA (`_xlpm.`) and functions passed as
 *   values (`_xleta.`);
 * - `A1#` is `ANCHORARRAY(A1)`, `@x` is `SINGLE(x)`, `[@Price]` is
 *   `Sales[[#This Row],[Price]]`, a table on its own is `Sales[]`;
 * - an ordinary `<f>` never gives more than one value: where a range stands
 *   for a single value, the cell on the formula's row or column is meant.
 *   The grid, like Excel's formula bar, shows that as `@`. A formula that
 *   may give several is written as a dynamic array formula instead.
 *
 * Both directions work on the tokens, so everything else stays as written.
 */
import { registerPureBuiltins } from '../engine/functions.js';
import { type Token, tokenizeFormula } from '../engine/parser.js';
import { foldCase } from '../engine/values.js';

export const words = (text: string): ReadonlySet<string> => new Set(text.trim().split(/\s+/));

/** Functions that take and give arrays, and that came with them: a formula with one is a dynamic array formula. */
const DYNAMIC = words(`
  BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER GROUPBY HSTACK LAMBDA LET MAKEARRAY MAP PIVOTBY RANDARRAY REDUCE REGEXEXTRACT SCAN SEQUENCE SORT SORTBY STOCKHISTORY TAKE
  TEXTSPLIT TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS XLOOKUP`);
/** Older functions that can give several values. */
const MANY = words('ANCHORARRAY COLUMN FREQUENCY GROWTH INDEX INDIRECT LINEST LOGEST MINVERSE MMULT MODE.MULT MUNIT OFFSET ROW TRANSPOSE TREND');
/** Functions that have always calculated with whole arrays in all their arguments, without being asked to. */
const ARRAY_ARGUMENTS = words(`
  CHISQ.TEST CHITEST CORREL COVAR COVARIANCE.P COVARIANCE.S F.TEST FREQUENCY FTEST INTERCEPT MDETERM MINVERSE MMULT MODE MODE.MULT MODE.SNGL PEARSON RSQ SLOPE STEYX SUMPRODUCT
  SUMX2MY2 SUMX2PY2 SUMXMY2 TRANSPOSE`);
const NO_ARGUMENTS = words('COLUMN FALSE NA NOW PI RAND RANDARRAY ROW SHEET SHEETS TODAY TRUE');

/**
 * How an argument, or a formula, takes a range: as itself (`ref`; but as one
 * value when it is calculated with), as a whole in any case (`array`), as
 * one value (`value`), or as whatever the call stands for does (`inherit`).
 */
type Takes = 'value' | 'ref' | 'array' | 'inherit';

/** The functions the engine evaluates itself, which are not registered with kinds */
const SPECIAL: Readonly<Record<string, readonly Takes[]>> = {
  IF: ['value', 'inherit'],
  IFERROR: ['inherit'],
  IFNA: ['inherit'],
  IFS: ['inherit'],
  CHOOSE: ['value', 'inherit'],
  SWITCH: ['value', 'inherit'],
  // An expression too: `INDEX((A1:A9=1)*(B1:B9=2),0)` is how arrays are made where only it takes them
  INDEX: ['array', 'value'],
  OFFSET: ['ref', 'value'],
  INDIRECT: ['value'],
  SINGLE: ['ref'],
};

/** Those that do so in some of their arguments; the last goes on. */
const MIXED: Readonly<Record<string, readonly Takes[]>> = {
  AGGREGATE: ['value', 'value', 'array', 'ref'],
  FORECAST: ['value', 'array'],
  'FORECAST.LINEAR': ['value', 'array'],
  LOOKUP: ['value', 'array'],
  PROB: ['array', 'array', 'value'],
  'T.TEST': ['array', 'array', 'value'],
  TTEST: ['array', 'array', 'value'],
  XLOOKUP: ['value', 'array', 'array', 'ref', 'value'],
  XMATCH: ['value', 'array', 'value'],
};

interface Signature {
  /** The first arguments */
  takes: readonly Takes[];
  /** Those after them, over and over */
  rest: readonly Takes[];
  arity?: readonly [number, number];
}

let signatures: Map<string, Signature> | null = null;

function signatureOf(name: string): Signature | undefined {
  if (!signatures) {
    const map = (signatures = new Map<string, Signature>());
    registerPureBuiltins(
      {
        def: (fn, kinds, _run, options) => {
          const [first, rest] = kinds.split('|').map((part) => [...part].map((k): Takes => ('ntv'.includes(k) ? 'value' : 'ref')));
          map.set(fn, { takes: first, rest: rest ?? (first.length > 0 ? first.slice(-1) : ['ref']), arity: options?.arity });
        },
        agg: (fn) => void map.set(fn, { takes: [], rest: ['ref'], arity: [1, 255] }),
      },
      () => 0
    );
    for (const [fn, takes] of [...Object.entries(SPECIAL), ...Object.entries(MIXED)]) map.set(fn, { takes, rest: takes.slice(-1), arity: map.get(fn)?.arity });
  }
  return signatures.get(name);
}

function argumentTakes(name: string, index: number): Takes {
  if ((DYNAMIC.has(name) && name !== 'XLOOKUP') || ARRAY_ARGUMENTS.has(name)) return 'array';
  const signature = signatureOf(name);
  if (!signature) return 'ref';
  const { takes, rest } = signature;
  return takes[index] ?? rest[(index - takes.length) % rest.length] ?? 'ref';
}

/** A run of tokens `[from, to)`: a formula, an argument, what is in parentheses. */
export interface Segment {
  from: number;
  to: number;
  /** Whether something is calculated in it, outside of its parentheses */
  operator: boolean;
}

interface Bracket {
  close: number;
  segments: Segment[];
}

/** A place where a range, or something that may give one, stands for a single value. */
interface Finding {
  /** The operand's tokens `[from, to)` */
  from: number;
  to: number;
  /**
   * `one`: an ordinary formula takes one value of it.
   * `dynamic`: it says itself that the formula may give several.
   * `constant`: an array constant whose values all reach the result.
   */
  kind: 'one' | 'dynamic' | 'constant';
  /** Whether several values here would be several in the result */
  shown: boolean;
}

/** Goes through a formula's tokens once, knowing what every operand is used for. */
export class Analysis {
  readonly brackets = new Map<number, Bracket>();
  readonly root: Segment;
  readonly findings: Finding[] = [];
  /** Tokens that name a variable of LET or LAMBDA */
  readonly variables = new Set<number>();
  /** Calls with a number of arguments the function doesn't take, arrays with something else than constants */
  invalid = false;

  constructor(
    readonly tokens: Token[],
    /** Whether a defined name stands for several cells */
    private readonly _nameIsMany: (name: string, token: Token) => boolean
  ) {
    this.root = { from: 0, to: tokens.length - 1, operator: false };
    this._pair();
    this._walk(this.root, 'value', true, new Set());
  }

  private _pair(): void {
    const open: Array<{ at: number; segment: Segment; segments: Segment[] }> = [];
    let segment = this.root;
    this.tokens.forEach((token, i) => {
      switch (token.type) {
        case 'LPAREN':
        case 'LBRACE': {
          const inner = { from: i + 1, to: i + 1, operator: false };
          open.push({ at: i, segment, segments: [inner] });
          segment = inner;
          break;
        }
        case 'RPAREN':
        case 'RBRACE': {
          const bracket = open.pop();
          if (!bracket) throw new Error('Unbalanced parentheses');
          segment.to = i;
          this.brackets.set(bracket.at, { close: i, segments: bracket.segments });
          segment = bracket.segment;
          break;
        }
        case 'COMMA': {
          const bracket = open[open.length - 1];
          if (!bracket) throw new Error('Unexpected comma');
          segment.to = i;
          bracket.segments.push((segment = { from: i + 1, to: i + 1, operator: false }));
          break;
        }
        case 'OPERATOR':
          if (token.value !== '@') segment.operator = true;
          break;
      }
    });
    if (open.length > 0) throw new Error('Unbalanced parentheses');
  }

  /** @param shown - Whether every value of an array here would reach the formula's result */
  private _walk(segment: Segment, takes: Exclude<Takes, 'inherit'>, shown: boolean, scope: ReadonlySet<string>): void {
    const here = takes === 'ref' && segment.operator ? 'value' : takes;
    let i = segment.from;
    while (i < segment.to) {
      if (this.tokens[i].type === 'OPERATOR') {
        i++;
        continue;
      }
      const from = i;
      let many = false;
      for (;;) {
        const [next, several] = this._operand(i, here, shown, scope);
        i = next;
        many ||= several;
        if (this.tokens[i]?.type !== 'COLON' || i >= segment.to) break;
        many = true;
        i++;
      }
      if (many && here === 'value') this.findings.push({ from, to: i, kind: 'one', shown });
    }
  }

  /** One operand at `i`: where the next token is, and whether it may be several values. */
  private _operand(i: number, here: 'value' | 'ref' | 'array', shown: boolean, scope: ReadonlySet<string>): [number, boolean] {
    const { tokens } = this;
    const token = tokens[i];
    const next = tokens[i + 1]?.type;
    switch (token.type) {
      case 'REF': {
        if (next === 'HASH') return [i + 2, true];
        const { kind, start, end } = token.ref!;
        return [i + 1, kind === 'cols' || kind === 'rows' || (kind === 'range' && (start.row !== end.row || start.col !== end.col))];
      }
      case 'NAME': {
        if (next === 'STRUCT') return [i + 2, severalCells(tokens[i + 1])];
        if (scope.has(foldCase(token.value))) {
          this.variables.add(i);
          return [i + 1, false];
        }
        return [i + 1, this._nameIsMany(token.value, token)];
      }
      case 'STRUCT':
        return [i + 1, severalCells(token)];
      case 'LBRACE': {
        const { close, segments } = this.brackets.get(i)!;
        if (segments.some((s) => !constants(tokens, s))) this.invalid = true;
        if (shown && close > i + 2) this.findings.push({ from: i, to: close + 1, kind: 'constant', shown });
        return [close + 1, false];
      }
      case 'LPAREN': {
        const { close, segments } = this.brackets.get(i)!;
        this._walk(segments[0], here, shown, scope);
        return [this._invocations(close + 1, scope), false];
      }
      case 'FUNC': {
        const { close, segments } = this.brackets.get(i + 1)!;
        const many = this._call(i, segments, here, shown, scope);
        return [this._invocations(close + 1, scope), many];
      }
      default:
        return [i + 1, false];
    }
  }

  /** `LAMBDA(x, x + 1)(2)`: the arguments of what was called */
  private _invocations(i: number, scope: ReadonlySet<string>): number {
    while (this.tokens[i]?.type === 'LPAREN') {
      const { close, segments } = this.brackets.get(i)!;
      for (const s of segments) this._walk(s, 'array', false, scope);
      i = close + 1;
    }
    return i;
  }

  private _call(i: number, segments: Segment[], here: 'value' | 'ref' | 'array', shown: boolean, outer: ReadonlySet<string>): boolean {
    const { tokens } = this;
    const name = plainFunction(tokens[i].value);
    const count = segments.length === 1 && segments[0].from === segments[0].to ? 0 : segments.length;
    let scope = outer;
    if (scope.has(foldCase(tokens[i].value))) this.variables.add(i);
    else {
      const arity = signatureOf(name)?.arity;
      if (count === 0 ? !!signatureOf(name) && !NO_ARGUMENTS.has(name) : arity && (count < arity[0] || count > arity[1])) this.invalid = true;
    }
    if (name === 'LET' || name === 'LAMBDA') {
      const bound = segments.slice(0, -1).filter((s, at) => s.to === s.from + 1 && tokens[s.from].type === 'NAME' && (name === 'LAMBDA' || at % 2 === 0));
      scope = new Set([...outer, ...bound.map((s) => foldCase(tokens[s.from].value))]);
    }
    segments.forEach((s, at) => {
      // Only the functions of AGGREGATE that take arrays (14 to 19) have a number after them
      const nth = name === 'AGGREGATE' && at === 3 && /^1[4-9]$/.test(tokens[segments[0].from].value);
      const takes = nth ? 'value' : argumentTakes(name, at);
      const passed = takes === 'inherit' ? here : here === 'array' ? 'array' : takes;
      this._walk(s, passed, shown && (takes === 'inherit' || takes === 'value'), scope);
    });
    if (name === 'LET' || name === 'LAMBDA') {
      this.findings.push({ from: i, to: i + 1, kind: 'dynamic', shown });
      return false;
    }
    if (!DYNAMIC.has(name)) return MANY.has(name) && !this._givesOne(name, segments);
    if (name === 'XLOOKUP' && this._line(segments[2])) return false;
    if (here !== 'value') this.findings.push({ from: i, to: i + 1, kind: 'dynamic', shown });
    return true;
  }

  /** Calls of functions that can give several values, but with these arguments don't. */
  private _givesOne(name: string, segments: Segment[]): boolean {
    const { tokens } = this;
    if (name === 'ROW' || name === 'COLUMN') {
      const [arg] = segments;
      return arg.to === arg.from || (arg.to === arg.from + 1 && tokens[arg.from].ref?.kind === 'cell');
    }
    if (name === 'OFFSET') return segments.length === 3 && segments[0].to === segments[0].from + 1 && tokens[segments[0].from].ref?.kind === 'cell';
    if (name !== 'INDEX') return false;
    // One cell, unless a row or column number is missing or could be 0
    const positions = segments.slice(1, 3);
    const certain = positions.every((s) => {
      const first = tokens[s.from];
      if (first.type === 'NUMBER') return s.to === s.from + 1 && Number(first.value) >= 1;
      return first.type === 'FUNC' && /^X?MATCH$/.test(plainFunction(first.value)) && this.brackets.get(s.from + 1)!.close === s.to - 1;
    });
    return certain && (positions.length === 2 || (positions.length === 1 && this._line(segments[0])));
  }

  /** Whether an argument is plainly one row or one column. */
  private _line(segment: Segment | undefined): boolean {
    if (!segment) return false;
    const first = this.tokens[segment.from];
    if (segment.to === segment.from + 2 && first.type === 'NAME') {
      const { struct } = this.tokens[segment.from + 1];
      return !!struct && struct.from !== undefined && struct.from === struct.to;
    }
    if (segment.to !== segment.from + 1 || !first.ref) return false;
    const { kind, start, end } = first.ref;
    return kind === 'cell' || (kind !== 'rows' && start.col === end.col) || (kind !== 'cols' && start.row === end.row);
  }
}

/** Whether a structured reference can be more than one cell. */
function severalCells({ struct }: Token): boolean {
  return !(struct!.items.length === 1 && struct!.items[0] === 'row' && struct!.from !== undefined && struct!.from === struct!.to);
}

/** Whether part of an array is constants only, as files want it. */
function constants(tokens: Token[], { from, to }: Segment): boolean {
  for (let i = from; i < to; i++) {
    const { type, value } = tokens[i];
    if (type === 'OPERATOR' ? value !== '-' && value !== '+' : !['NUMBER', 'STRING', 'BOOLEAN', 'ERROR', 'SEMICOLON'].includes(type)) return false;
  }
  return true;
}

export const PREFIX = /^(?:_xlfn\.|_xlws\.|_xludf\.|_xll\.)+/i;

export function plainFunction(name: string): string {
  return name.replace(PREFIX, '');
}

/** What a formula is made of again: each token as it was, but for what was replaced or put around it. */
export class Rewriter {
  readonly replaced = new Map<number, string>();
  readonly before = new Map<number, string>();
  readonly after = new Map<number, string>();

  constructor(
    private readonly _body: string,
    private readonly _tokens: Token[]
  ) {}

  source(i: number): string {
    return this._body.slice(this._tokens[i].start, this._tokens[i].end);
  }

  text(): string {
    let out = '';
    let last = 0;
    this._tokens.forEach((token, i) => {
      // Between a function and its parenthesis there may be no space, and there are no no-break spaces
      if (this._tokens[i - 1]?.type !== 'FUNC') out += this._body.slice(last, token.start).replace(/\u00a0/g, ' ');
      out += (this.before.get(i) ?? '') + (this.replaced.get(i) ?? this.source(i)) + (this.after.get(i) ?? '');
      last = token.end;
    });
    return out;
  }
}

export const isIntersection = (token: Token | undefined) => token?.type === 'OPERATOR' && token.value === '@';

/** Whether what a name stands for is several cells or values, and so not one wherever one is wanted. */
export function standsForMany(formula: string, isMany: (name: string) => boolean): boolean {
  try {
    return new Analysis(tokenizeFormula(formula.replace(/^=/, '')), isMany).findings.some((f) => f.shown && f.kind !== 'dynamic');
  } catch {
    return false;
  }
}
