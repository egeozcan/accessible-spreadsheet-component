/**
 * Every loop of the converter is over something a file or a workbook has
 * any number of, unless it says otherwise. So each one goes through `Pace`,
 * which counts it, gives others their turn and hears the signal, or says in
 * a comment, `// Bound: …`, what keeps it short. (`map()`, `filter()` and the
 * like go once over something that was counted when it was made; nothing
 * that is slow for each item, or is done for each pair of two, is in one.)
 */
import { parseSync } from 'vite';
import { describe, expect, it } from 'vitest';

const SOURCES = Object.entries(import.meta.glob<string>(['../read/*.ts', '../write/*.ts'], { eager: true, query: '?raw', import: 'default' }));
/** Asking `Pace`, or a reader that does: `reader.step()` */
const PACED = /\b(?:step|progress|pause)\(/;

interface Node {
  type: string;
  start: number;
  end: number;
  [key: string]: unknown;
}
const isNode = (value: unknown): value is Node => typeof value === 'object' && value !== null && typeof (value as Node).type === 'string';
const LOOPS = new Set(['ForStatement', 'ForOfStatement', 'ForInStatement', 'WhileStatement', 'DoWhileStatement']);
/** What a loop may be the only statement of: the comment is above all of it */
const AROUND = new Set([...LOOPS, 'IfStatement', 'LabeledStatement']);

/** The loops of a file that say nothing, by their first lines. */
function silent(name: string, text: string): string[] {
  const out: string[] = [];
  /** The comments right before a node */
  const above = (node: Node): string => /(?:[ \t]*\/\/.*\n\s*)*$/.exec(text.slice(0, node.start))![0];
  /**
   * @param statement - What the node is all of, or itself
   * @param told - Set by a loop that says so for all of its function; one in another function is part of that one
   */
  const visit = (node: Node, statement: Node, bound: boolean, told: { all: boolean }): void => {
    let inside = bound;
    if (LOOPS.has(node.type)) {
      const said = above(statement) + above(node);
      if (/\/\/ Bound, here and below: \S/.test(said)) told.all = true;
      if (/\/\/ Bound: \S/.test(said)) inside = true;
      const own = text.slice(node.start, node.end);
      if (!inside && !told.all && !PACED.test(own)) out.push(`${name}:${text.slice(0, node.start).split('\n').length} ${own.split('\n')[0].slice(0, 100)}`);
    }
    if (node.type === 'MethodDefinition' || node.type === 'Property' || node.type === 'FunctionDeclaration') told = { all: false };
    for (const value of Object.values(node)) {
      for (const child of Array.isArray(value) ? value : [value]) {
        if (isNode(child)) visit(child, AROUND.has(node.type) && AROUND.has(child.type) ? statement : child, inside, told);
      }
    }
  };
  const { program } = parseSync(name, text);
  visit(program as unknown as Node, program as unknown as Node, false, { all: false });
  return out;
}

describe('loops of the converter', () => {
  it('count what they do, or say what keeps them short', () => {
    expect(SOURCES.length).toBeGreaterThan(50);
    expect(SOURCES.flatMap(([path, text]) => silent(path.slice(3), text))).toEqual([]);
  });

  it('are found when they do neither', () => {
    expect(silent('a.ts', 'function f(x: number[]) {\n  for (const i of x) use(i);\n  // Bound: two\n  for (const i of [1, 2]) use(i);\n  while (x.pop()) if (pace.step()) await pace.pause();\n}')).toEqual(['a.ts:2 for (const i of x) use(i);']);
    expect(silent('a.ts', 'function f(x: number[]) {\n  // Bound, here and below: x\n  for (const i of x) use(i);\n  for (const i of x) use(i);\n}\nfunction g(x: number[]) { for (const i of x) use(i); }')).toHaveLength(1);
  });
});

/**
 * `text.replace(/"/g, '""')` gives a text that V8 keeps in pieces, at some
 * thirty times its memory for as long as it is kept: a small file ran out of
 * memory with texts that were counted. A function gives it in one piece.
 */
const IN_PIECES = /\.replace\(\/(?:\\.|\[(?:\\.|[^\]\\\n])*\]|[^/\\\n[])+\/[a-z]*g[a-z]*, *(['"])(?!(?:(?!\1).)*\$)|\.replaceAll\([^\n]*, *(['"])(?!(?:(?!\2).)*\$)/;

describe('replacing in texts', () => {
  it('is done with a function wherever all of something is replaced', () => {
    const all = { ...import.meta.glob<string>(['../*.ts', '../read/*.ts', '../write/*.ts', '../../utils/literal.ts'], { eager: true, query: '?raw', import: 'default' }) };
    expect(Object.keys(all).length).toBeGreaterThan(60);
    expect(Object.entries(all).flatMap(([path, text]) => text.split('\n').filter((line) => IN_PIECES.test(line)).map((line) => `${path} ${line.trim()}`))).toEqual([]);
  });

  it('is found when it is not', () => {
    expect([`a.replace(/"/g, '""')`, `a.replace(/[/']/gu, "x")`, `a.replaceAll('a', 'b')`].every((line) => IN_PIECES.test(line))).toBe(true);
    expect([`a.replace(/"/g, () => '""')`, `a.replace(/a/, 'b')`, `a.replace(/(a)/g, '$1b')`].some((line) => IN_PIECES.test(line))).toBe(false);
  });
});
