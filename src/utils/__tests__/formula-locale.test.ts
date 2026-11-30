/// <reference types="vite/client" />
import { describe, expect, it } from 'vitest';
import { parseFormula } from '../../engine/parser.js';
import { CANONICAL_FORMULA_SYNTAX, EN_US, TR_TR, type FormulaSyntax } from '../../locale/locale.js';
import { canonicalizeFormula, localizeFormula } from '../formula-locale.js';

const tr = (f: string) => localizeFormula(f, TR_TR);
const canon = (t: string) => canonicalizeFormula(t, TR_TR);
const parses = (f: string): boolean => {
  try {
    parseFormula(f.slice(1));
    return true;
  } catch {
    return false;
  }
};

describe('localizeFormula / canonicalizeFormula in tr', () => {
  const table: Array<[string, string]> = [
    ['=SUM(A1,B1*1.5)', '=SUM(A1;B1*1,5)'],
    ['={1,2;3,4}', '={1\\2;3\\4}'],
    ['={1.5,-2.25;"a,b",TRUE}', '={1,5\\-2,25;"a,b"\\TRUE}'],
    ['=NORM.S.DIST(1.5,0,1,TRUE)', '=NORM.S.DIST(1,5;0;1;TRUE)'],
    ['=T.TEST(A1:A9,B1:B9,2,1)', '=T.TEST(A1:A9;B1:B9;2;1)'],
    ['="1,5;2.5"&A1', '="1,5;2.5"&A1'],
    ['="say ""1.5"", ok"', '="say ""1.5"", ok"'],
    ["='Q1, 2026; v1.5'!A1+'O''Brien'!B2*0.5", "='Q1, 2026; v1.5'!A1+'O''Brien'!B2*0,5"],
    ['=KDV_Oranı*1.18', '=KDV_Oranı*1,18'],
    ['=IFERROR(1/0,#DIV/0!)', '=IFERROR(1/0;#DIV/0!)'],
    ['=.5+1.+1.5E+3+2e-4', '=,5+1,+1,5E+3+2e-4'],
    ['=SUM({1,2},{3;4})', '=SUM({1\\2};{3;4})'],
    ['={SUM(1,2),3}', '={SUM(1;2)\\3}'],
    ['=IF(A1,,2)', '=IF(A1;;2)'],
    ['=LAMBDA(x,x*1.5)(2)', '=LAMBDA(x;x*1,5)(2)'],
    ['=A1#*50%', '=A1#*50%'],
    ['=SUM(1:3,A:A)', '=SUM(1:3;A:A)'],
    ['={\\x,1}', '={\\x\\1}'],
    ['={1,\\x}', '={1\\\\x}'],
  ];

  it.each(table)('%s ↔ %s', (canonical, local) => {
    expect(tr(canonical)).toBe(local);
    expect(canon(local)).toEqual({ text: canonical, problems: [] });
  });

  it('reports a comma that cannot be a decimal separator', () => {
    // 0,1 is a number in tr; the second comma follows it and cannot start one
    expect(canon('=IF(A1>0,1,2)')).toEqual({
      text: '=IF(A1>0.1,2)',
      problems: [{ code: 'stray-decimal-separator', index: 10 }],
    });
    expect(canon('=SUM(A1,B1)').problems).toEqual([{ code: 'stray-decimal-separator', index: 7 }]);
    expect(canon('=A1 ,5').problems).toHaveLength(1);
    expect(canon('=1,5+,5').problems).toEqual([]);
    // A comma after digits is a decimal separator only when a digit follows it
    expect(canon('=AND($A2>0,$B2<2)').problems).toEqual([{ code: 'stray-decimal-separator', index: 10 }]);
    expect(canon('=SUM(1,A1)').problems).toEqual([{ code: 'stray-decimal-separator', index: 6 }]);
    expect(canon('=X(0,$B$2)').problems).toEqual([{ code: 'stray-decimal-separator', index: 4 }]);
    expect(canon('=SUM(1, 2)').problems).toEqual([{ code: 'stray-decimal-separator', index: 6 }]);
  });

  it('converts half-typed and invalid formulas as far as they go', () => {
    expect(canon('=SUM(1,5;"open')).toEqual({ text: '=SUM(1.5,"open', problems: [] });
    expect(canon("='unterminated;1,5")).toEqual({ text: "='unterminated;1,5", problems: [] });
    expect(canon('=SUM(1;{2\\3')).toEqual({ text: '=SUM(1,{2,3', problems: [] });
    expect(canon('=1;2)}')).toEqual({ text: '=1,2)}', problems: [] });
  });

  it('leaves text that is not a formula alone', () => {
    expect(tr('1.5, 2')).toBe('1.5, 2');
    expect(canon('1,5; 2')).toEqual({ text: '1,5; 2', problems: [] });
  });

  it('is the identity in en-US', () => {
    for (const f of ['=SUM(A1,1.5)', '={1,2;3,4}', '=IF(A1>0,1,2', '=SUM(A1;B1)', '=,,;;\\']) {
      expect(localizeFormula(f, EN_US)).toBe(f);
      expect(canonicalizeFormula(f, EN_US)).toEqual({ text: f, problems: [] });
    }
  });
});

/** Every formula of the conformance corpus and the parser tests that parses. */
function corpus(): string[] {
  const formulas = new Set<string>();
  const cases = import.meta.glob<Array<{ f: string }>>('../../engine/__tests__/conformance/*.json', {
    eager: true,
    import: 'default',
  });
  for (const list of Object.values(cases)) for (const c of list) formulas.add(c.f);
  const parserTests = import.meta.glob<string>('../../engine/__tests__/parser.test.ts', {
    eager: true,
    query: '?raw',
    import: 'default',
  })['../../engine/__tests__/parser.test.ts'];
  for (const m of parserTests.matchAll(/'((?:[^'\\\n]|\\.)*)'/g)) {
    const text = m[1].replace(/\\(.)/g, '$1');
    formulas.add(text.startsWith('=') ? text : `=${text}`);
  }
  return [...formulas].filter(parses);
}

/** Seeded PRNG (mulberry32), so a failure can be reproduced. */
function rng(seed: number): () => number {
  let a = seed;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * Random formulas. All random choices are made when a shape is built, so one
 * shape renders the same formula in any syntax (`(s) => text`).
 */
function generator(seed: number): () => (s: FormulaSyntax) => string {
  const random = rng(seed);
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(random() * xs.length)];
  const int = (n: number) => Math.floor(random() * n);

  type Shape = (s: FormulaSyntax) => string;
  const lit = (text: string): Shape => () => text;
  const space = (): string => (random() < 0.15 ? pick([' ', '  ', '\n']) : '');
  /** A shape between two random spacings */
  const spaced = (shape: Shape): Shape => {
    const before = space();
    const after = space();
    return (s) => before + shape(s) + after;
  };

  function number(): Shape {
    const whole = String(int(1000));
    const frac = String(int(1000));
    const exp = random() < 0.2 ? pick(['e', 'E']) + pick(['', '+', '-']) + int(20) : '';
    const form = int(4);
    return (s) =>
      (form === 0 ? whole : form === 1 ? whole + s.decimal + frac : form === 2 ? s.decimal + frac : whole + s.decimal) + exp;
  }
  function string(): Shape {
    const chars = ['a', ',', ';', '.', '\\', ' ', '""', 'ı', '{', '(', "'", '1'];
    return lit(`"${Array.from({ length: int(6) }, () => pick(chars)).join('')}"`);
  }
  function scalar(): Shape {
    return pick([number, string, () => lit(pick(['TRUE', 'false', '#N/A', '#DIV/0!', '#REF!']))])();
  }
  function reference(): Shape {
    return lit(
      pick([
        'A1', '$B$2', 'A1:C3', 'Sheet1!A1', "'My, sheet; 1.5'!B2", "'O''Brien'!A1:A3", 'Daten.2024!C1',
        'A:A', '1:3', '$1:$2', 'KDV_Oranı', 'x.y', '_tax', 'İndirim', '\\path', 'A1#',
      ])
    );
  }
  function element(depth: number): Shape {
    const r = random();
    if (r < 0.1 && depth < 3) return array(depth + 1);
    if (r < 0.25 && depth < 3) return expression(depth + 1);
    if (r < 0.4) {
      const n = number();
      return (s) => '-' + n(s);
    }
    if (r < 0.5) return lit(pick(['\\x', 'name']));
    return scalar();
  }
  function array(depth: number): Shape {
    const rows = 1 + int(3);
    const cols = 1 + int(3);
    const cells = Array.from({ length: rows }, () => Array.from({ length: cols }, () => spaced(element(depth))));
    return (s) => '{' + cells.map((r) => r.map((c) => c(s)).join(s.arrayCol)).join(s.arrayRow) + '}';
  }
  function call(depth: number): Shape {
    const name = pick(['SUM', 'IF', 'T.TEST', 'NORM.S.DIST', 'XLOOKUP', 'CONCAT', 'iferror', 'MAX']);
    const args = Array.from({ length: int(5) }, () => (random() < 0.1 ? lit('') : spaced(expression(depth + 1))));
    return (s) => `${name}(${args.map((a) => a(s)).join(s.argSep)})`;
  }
  function expression(depth: number): Shape {
    if (depth > 4) return pick([scalar, reference])();
    const kind = int(10);
    if (kind === 0) return array(depth);
    if (kind <= 2) return call(depth);
    if (kind === 3) {
      const a = expression(depth + 1);
      const op = spaced(lit(pick(['+', '-', '*', '/', '^', '&', '=', '<>', '<=', '>'])));
      const b = expression(depth + 1);
      return (s) => a(s) + op(s) + b(s);
    }
    if (kind === 4) {
      const a = spaced(expression(depth + 1));
      const pct = pick(['', '%']);
      return (s) => '(' + a(s) + ')' + pct;
    }
    if (kind === 5) {
      const op = pick(['-', '+', '@']);
      const a = expression(depth + 1);
      return (s) => op + a(s);
    }
    if (kind === 6) {
      const body = expression(depth + 1);
      const arg = number();
      return (s) => `LAMBDA(x${s.argSep}x*${body(s)})(${arg(s)})`;
    }
    return pick([scalar, reference])();
  }
  return () => {
    const shape = expression(0);
    return (s) => '=' + shape(s);
  };
}

describe('round trips', () => {
  it('canonical → tr → canonical over the conformance and parser-test corpus', () => {
    const formulas = corpus();
    expect(formulas.length).toBeGreaterThan(1000);
    for (const f of formulas) {
      const back = canon(tr(f));
      expect(back, f).toEqual({ text: f, problems: [] });
      expect(parseFormula(back.text.slice(1)), f).toEqual(parseFormula(f.slice(1)));
    }
  });
});

describe('generated formulas', () => {
  const next = generator(20261130);
  const shapes = Array.from({ length: 5000 }, next);

  it('round-trip canonical → tr → canonical with the same parse tree, and tr text back to itself', () => {
    let parsed = 0;
    for (const render of shapes) {
      const f = render(CANONICAL_FORMULA_SYNTAX);
      const t = render(TR_TR.formula);
      expect(tr(f), f).toBe(t);
      expect(canon(t), t).toEqual({ text: f, problems: [] });
      expect(tr(canon(t).text)).toBe(t);
      if (!parses(f)) continue;
      parsed++;
      expect(parseFormula(canon(tr(f)).text.slice(1)), f).toEqual(parseFormula(f.slice(1)));
    }
    // Most generated formulas are valid (the rest are ragged arrays and the like)
    expect(parsed).toBeGreaterThan(2500);
  });

  it('never throws on random text, and en-US is the identity', () => {
    const random = rng(7);
    const alphabet = [...'"\'{}();,;\\.#=!:$%@&+-*/^<> \n0123456789eEAZaxıİ_'];
    for (let n = 0; n < 5000; n++) {
      const text = '=' + Array.from({ length: Math.floor(random() * 30) }, () => alphabet[Math.floor(random() * alphabet.length)]).join('');
      expect(() => canon(tr(text))).not.toThrow();
      expect(() => tr(canon(text).text)).not.toThrow();
      expect(localizeFormula(text, EN_US)).toBe(text);
      expect(canonicalizeFormula(text, EN_US).text).toBe(text);
    }
  });
});
