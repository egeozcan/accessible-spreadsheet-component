// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { CellProbe } from '../../controllers/cell-probe.js';
import { prepareCells } from '../../engine/display.js';
import { FormulaEngine } from '../../engine/formula-engine.js';
import { contrastRatio, parseColor } from '../../formats/contrast.js';
import { resolveLocalization } from '../../i18n/messages.js';
import { TR_TR } from '../../locale/locale.js';
import type { CellBorders, CellFormat, GridData, OverflowNumbers } from '../../types.js';
import { AxisLayout } from '../axis-layout.js';
import { borderGrid, borderStyles, edgesOf } from '../cell-borders.js';
import { cellRoom, cellStyles } from '../cell-look.js';
import { CellTexts, saidApart } from '../cell-text.js';

/** Every character is 10px wide in this DOM. */
function withLayout(perChar = 10) {
  vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockImplementation(function (this: HTMLElement) {
    return (this.textContent ?? '').length * perChar;
  });
}

function setup(rawValue: string, format?: CellFormat, options: { locale?: string; overflow?: OverflowNumbers } = {}) {
  const engine = new FormulaEngine();
  const data: GridData = prepareCells(engine, new Map([['0:0', { rawValue, displayValue: '', type: 'text' as const, format }]]));
  engine.setData(data);
  engine.recalculate();
  const root = document.body.appendChild(document.createElement('div'));
  const probe = new CellProbe(() => root, () => undefined);
  probe.connect();
  const texts = new CellTexts({
    engine, probe, l10n: resolveLocalization(options.locale), locale: options.locale ? TR_TR : null, overflowNumbers: options.overflow ?? 'fit',
  });
  return { texts, probe, view: (width: number) => texts.view('0:0', data.get('0:0'), { width, font: format ?? {} }) };
}

const code = (text: string): CellFormat => ({ numberFormat: { type: 'custom', code: text } });

afterEach(() => {
  vi.restoreAllMocks();
  document.body.innerHTML = '';
});

describe('numbers that do not fit', () => {
  it('are rounded without a format, marked with one, and said whole', () => {
    withLayout();
    expect(setup('1234.5678').view(70)).toEqual({ said: '1234.5678', shown: '1234.57', title: '1234.5678' });
    expect(setup('1234.5678', { numberFormat: { type: 'number', decimals: 2 } }).view(70)).toEqual({ said: '1,234.57', shown: '#######', title: '1,234.57' });
    expect(setup('1234.5678').view(90).title).toBeUndefined();
  });

  it('are cut off with overflowNumbers="clip", and left alone where nothing can be measured', () => {
    expect(setup('123456789012').view(20).shown).toBe('123456789012');
    withLayout();
    expect(setup('123456789012', undefined, { overflow: 'clip' }).view(20).shown).toBe('123456789012');
  });

  it('text, booleans and errors are never marked', () => {
    withLayout();
    for (const raw of ['a long text', 'TRUE', '=1/0']) expect(setup(raw).view(20).title).toBeUndefined();
  });
});

describe('numbers said another way than they are shown', () => {
  it('negative by color or brackets only', () => {
    withLayout();
    const red = setup('-5', code('0;[Red]0')).view(100);
    expect(red).toMatchObject({ shown: '5', said: 'minus 5', color: '#ff0000' });
    expect(saidApart(red)).toBe(true);
    expect(setup('-1234.5', code('#,##0.0_);(#,##0.0)')).view(100).said).toBe('minus 1,234.5');
    expect(setup('-1234.5', code('#,##0.0_);(#,##0.0)'), { locale: 'tr' }).view(100)).toMatchObject({ shown: '(1.234,5)', said: 'eksi 1.234,5' });
    expect(setup('-5', code('0;-0')).view(100).said).toBe('-5');
  });

  it('a negative time and other values without a text', () => {
    withLayout();
    expect(setup('-0.5', code('h:mm')).view(45)).toMatchObject({ shown: '####', said: "negative time, can't be shown" });
    expect(setup('7', code('[<5]0;[>9]0')).view(45).said).toBe("7, can't be shown in this format");
  });

  it('*x fills what is left', () => {
    withLayout();
    const star = setup('12', code('$**0')).view(100);
    expect(star).toMatchObject({ shown: '$12', said: '$12', fill: { at: 1, text: '*******' } });
    expect(saidApart(star)).toBe(true);
    expect(setup('12', code('$* 0')).view(100).fill).toEqual({ at: 1, text: '' });
  });
});

describe('CellProbe', () => {
  it('measures a character once per font, and again after the theme changed', () => {
    let measured = 0;
    vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockImplementation(function (this: HTMLElement) {
      measured++;
      return (this.textContent ?? '').length * (this.parentElement?.style.fontWeight === 'bold' ? 12 : 10);
    });
    const { probe } = setup('1');
    expect(probe.width('123')).toBe(30);
    const before = measured;
    expect(probe.width('321.5')).toBe(50);
    expect(measured).toBe(before);
    expect(probe.width('ğ')).toBe(10);
    expect(measured).toBe(before + 1);
    expect(probe.width('12', { bold: true })).toBe(24);
    probe.themeChanged();
    const again = measured;
    probe.width('1');
    expect(measured).toBeGreaterThan(again);
  });

  it('gives a code color that can be read on the cell', () => {
    const { texts } = setup('1');
    const onWhite = texts.colorOn('#ffff00', '', '#ffffff');
    expect(contrastRatio(parseColor(onWhite)!, [255, 255, 255])).toBeGreaterThanOrEqual(4.5);
    expect(texts.colorOn('#ffff00', '', 'rgb(0, 0, 0)')).toBe('#ffff00');
  });
});

describe('borders as drawn', () => {
  const thin = { style: 'thin' } as const;
  const thick = { style: 'thick' } as const;
  const grid = (cells: Record<string, CellBorders>, hiddenRows: number[] = []) =>
    borderGrid(
      new Map(Object.entries(cells).map(([key, borders]) => [key, { rawValue: '', displayValue: '', type: 'text', format: { borders } }])),
      new AxisLayout({ count: 5, size: 20, hidden: [new Set(hiddenRows)] }),
      new AxisLayout({ count: 5, size: 50 })
    );

  it('a cell draws the heavier of the two lines at its right and bottom', () => {
    const g = grid({ '1:1': { bottom: thin, right: thin }, '2:1': { top: thick }, '1:2': { left: thick } });
    expect(edgesOf(1, 1, g)).toEqual({ bottom: thick, right: thick });
    expect(edgesOf(0, 1, g)).toBeNull();
    expect(edgesOf(2, 1, g)).toBeNull();
  });

  it('the first row and column draw their outer line too', () => {
    const all = { top: thin, right: thin, bottom: thin, left: thin };
    expect(edgesOf(0, 0, grid({ '0:0': all }))).toEqual(all);
    expect(edgesOf(1, 1, grid({ '1:1': all }))).toEqual({ bottom: thin, right: thin });
    expect(edgesOf(0, 1, grid({ '1:1': all }))).toEqual({ bottom: thin });
  });

  it('across hidden rows, the neighbour is the next one shown', () => {
    const g = grid({ '1:0': { bottom: thin }, '2:0': { top: thick }, '4:0': { top: thick } }, [2, 3]);
    expect(edgesOf(1, 0, g)).toEqual({ bottom: thick });
    expect(edgesOf(1, 0, grid({ '2:0': { top: thick } }, [2]))).toBeNull();
    // With the first row hidden, the next is the first
    expect(edgesOf(1, 0, grid({ '1:0': { top: thin } }, [0]))).toEqual({ top: thin });
  });

  it('the text stays where it is: padding gives way to the lines', () => {
    expect(borderStyles({ right: thick, bottom: thick, left: thin }, { left: 4, right: 4 })).toEqual({
      'border-right': '3px solid var(--ls-text-color, #333)',
      'border-bottom': '3px solid var(--ls-text-color, #333)',
      'border-left': '1px solid var(--ls-text-color, #333)',
      'padding-left': '3px',
      'padding-right': '2px',
      'padding-top': '2px',
    });
    expect(borderStyles({ top: thin, bottom: thin }, { left: 4, right: 4 })['padding-bottom']).toBe('1px');
  });
});

describe('cellStyles', () => {
  const look = (format: CellFormat, more = {}) => cellStyles(format, undefined, { room: cellRoom(format), edges: null, ...more });

  it('indents from the side the text is aligned to', () => {
    expect(look({ indent: 2 })).toEqual({ 'padding-left': '22px' });
    expect(look({ indent: 1, textAlign: 'right' })['padding-right']).toBe('13px');
    expect(Object.keys(look({ indent: 1, textAlign: 'center' })).filter((k) => k.startsWith('padding'))).toEqual([]);
  });

  it('keeps the grid font behind a cell font', () => {
    expect(look({ fontFamily: 'Georgia' })['font-family']).toBe('Georgia, var(--ls-font-family, system-ui, sans-serif)');
  });

  it("a code's color wins over the cell's, a conditional format's over both", () => {
    expect(look({ textColor: 'blue' }, { color: '#f00' }).color).toBe('#f00');
    expect(cellStyles({ textColor: 'blue' }, { textColor: 'green' }, { color: '#f00', room: { left: 4, right: 4 }, edges: null }).color).toBe('green');
  });
});
