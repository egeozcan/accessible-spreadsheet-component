// @vitest-environment node
import { describe, expect, it } from 'vitest';
import * as engine from '../engine.js';
import type { CellData, GridData } from '../engine.js';

/** The sources, by path relative to `src/` (`engine/parser.ts`) */
const SOURCES = Object.fromEntries(
  Object.entries(
    import.meta.glob<string>(['../**/*.ts', '!../**/__tests__/**'], { eager: true, query: '?raw', import: 'default' })
  ).map(([path, text]) => [path.slice(3), text])
);

/** `spec` imported from `from`, both relative to `src/`, as a source path. */
function resolveSpec(from: string, spec: string): string {
  const parts = from.split('/').slice(0, -1);
  for (const part of spec.split('/')) {
    if (part === '..') parts.pop();
    else if (part !== '.') parts.push(part);
  }
  return parts.join('/').replace(/\.js$/, '.ts');
}

/** Every module `entry` reaches through static imports and re-exports (type-only ones included). */
function importGraph(entry: string): { files: Set<string>; bare: Set<string> } {
  const files = new Set<string>();
  const bare = new Set<string>();
  const queue = [entry];
  while (queue.length) {
    const file = queue.pop()!;
    if (files.has(file)) continue;
    files.add(file);
    const text = SOURCES[file];
    if (text === undefined) throw new Error(`no source for ${file}`);
    const specifiers = [
      ...text.matchAll(/^\s*import\s+(?:type\s+)?[^'";]*?\bfrom\s*['"]([^'"]+)['"]/gm),
      ...text.matchAll(/^\s*import\s*['"]([^'"]+)['"]/gm),
      ...text.matchAll(/^\s*export\s+(?:type\s+)?(?:\*|\{[^}]*\})\s*from\s*['"]([^'"]+)['"]/gm),
      ...text.matchAll(/\bimport\(\s*['"]([^'"]+)['"]\s*\)/g),
    ];
    for (const m of specifiers) {
      const spec = m[1];
      if (!spec.startsWith('.')) {
        bare.add(spec);
        continue;
      }
      queue.push(resolveSpec(file, spec));
    }
  }
  return { files, bare };
}

function cells(entries: Record<string, string>): GridData {
  const map: GridData = new Map();
  for (const [key, rawValue] of Object.entries(entries)) {
    map.set(key, { rawValue, displayValue: '', type: 'text' } as CellData);
  }
  return map;
}

describe('the engine entry (y11n-spreadsheet/engine)', () => {
  it('runs without a DOM', () => {
    expect(typeof (globalThis as { document?: unknown }).document).toBe('undefined');
    expect(typeof (globalThis as { customElements?: unknown }).customElements).toBe('undefined');
  });

  it('reaches no component, controller, directive or package import', () => {
    const { files, bare } = importGraph('engine.ts');
    const relative = [...files].sort();
    expect(relative).toContain('engine/formula-engine.ts');
    const refused = relative.filter((f) =>
      /^(components|controllers|directives)\/|^y11n-spreadsheet\.ts$|^utils\/ids\.ts$/.test(f)
    );
    expect(refused).toEqual([]);
    expect([...bare]).toEqual([]);
  });

  it('computes a workbook', () => {
    const e = new engine.FormulaEngine();
    e.setData(cells({ '0:0': '2', '1:0': '3', '2:0': '=SUM(A1:A2)*2', '0:1': '=SEQUENCE(2)' }));
    e.addSheet('Other', cells({ '0:0': '=Sheet1!A3+1' }));
    e.recalculate();
    expect(e.getSheetData().get('2:0')?.displayValue).toBe('10');
    expect(e.getSheetData().get('1:1')?.displayValue).toBe('2');
    expect(e.getSheetData('Other').get('0:0')?.displayValue).toBe('11');
  });

  it('renders a workbook as the grid shows it', () => {
    const [sheet] = engine.renderWorkbook({
      format: 'y11n-workbook',
      version: 1,
      sheets: [
        {
          id: 'a',
          name: 'Sales',
          rows: 10,
          cols: 3,
          cells: {
            '0:0': { rawValue: '1200', format: { numberFormat: { type: 'currency' } } },
            '1:0': { rawValue: '=A1*2', format: { numberFormat: { type: 'currency' } } },
            '0:1': { rawValue: '=SEQUENCE(20)' },
          },
        },
      ],
    });
    const at = (key: string) => sheet.cells.find((c) => c.key === key);
    expect(at('1:0')).toMatchObject({ ref: 'A2', display: '$2,400.00', value: 2400 });
    expect(at('0:1')?.display).toBe('#SPILL!');
  });

  it('registers no custom elements', async () => {
    const mod = await import('../engine.js');
    expect(Object.keys(mod)).not.toContain('Y11nSpreadsheet');
  });
});
