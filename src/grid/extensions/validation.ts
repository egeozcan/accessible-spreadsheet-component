/** Validation stored in the workbook, in the grid: checking what is entered, lists in cells, messages, invalid cells and the dialog. */
import { html } from 'lit';
import {
  type BeforeValidationChangeDetail,
  type CellCoord,
  type CellData,
  type SelectionRange,
  type SheetValidation,
  cellKey,
  coordToRef,
  formatNumber,
  parseKey,
} from '../../types.js';
import type { Operation } from '../../collab/operation-types.js';
import type { FormProblem } from '../../components/modal.js';
import type { ValidationDraft } from '../../components/y11n-validation-dialog.js';
import { inlineStyle } from '../../directives/inline-style.js';
import { localArrayItemText } from '../../engine/display.js';
import { callsAny, parseFormula } from '../../engine/parser.js';
import { brokenRules, engineValidationFormulas } from '../../engine/validation-cells.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { ValidationStrings } from '../../i18n/ns/validation.js';
import { MergeIndex } from '../../merges/merge.js';
import { findObject, withObject, withoutObject } from '../../objects/collection.js';
import type { Command, SheetView } from '../../objects/command.js';
import { beside } from '../../utils/beside.js';
import { hasContent } from '../../utils/cells.js';
import { rangeToA1 } from '../../utils/conditional-format.js';
import { localizeFormula } from '../../utils/formula-locale.js';
import { jsonClone } from '../../utils/json.js';
import { literalFor } from '../../utils/literal.js';
import { shiftFormulaReferences } from '../../utils/references.js';
import { type ValidationFormulas, isAllowed, listItems } from '../../validation/check.js';
import { type PastedRule, asRanges, changeValidation, pasteValidations, removeRule, removeValidation, setValidation } from '../../validation/commands.js';
import { MAX_LIST_VALUE, MAX_LIST_VALUES, MAX_MESSAGE, MAX_MESSAGE_TITLE, VALIDATIONS, formulaAt, hasLimits, ruleAt, takesTwo } from '../../validation/rule.js';
import { choiceLiteral, choiceText, errorText, limitText, readChoice, readLimit, readerLocale, ruleText } from '../../validation/words.js';
import {
  type CellDecoration,
  type Choice,
  type Choices,
  type GridExtension,
  type InputProblem,
  type InputWrite,
  type MenuEntry,
  type MenuPart,
  type ObjectsHost,
  type PastedCells,
  type PastedPart,
  type Spoken,
  checkedObject,
  tooLongText,
} from '../objects-host.js';

/** A rule as `addValidation()` takes it. */
export type ValidationInput = Omit<SheetValidation, 'id'> & {
  /** Name of the sheet. Default: the one shown */
  sheet?: string;
};

/** What can be changed of a rule; `undefined` takes a part away. */
export type ValidationChanges = Partial<Omit<SheetValidation, 'id'>>;

/** A cell whose value breaks its rule. */
export interface InvalidCell {
  cell: CellCoord;
  /** Id of the rule */
  rule: string;
  /** What is said about it, in the grid's language */
  message: string;
}

/** What to do with a value that was asked about. */
interface InputAnswers {
  keep(): void;
  edit(): void;
  /** Neither: Cancel, or `answered` false when something else closed the question */
  leave(answered: boolean): void;
}

type Text = { [K in keyof ValidationStrings]: ValidationStrings[K] extends string | { other: string } ? K : never }[keyof ValidationStrings];

/** Values offered in a cell at most: a longer list is typed from */
const MAX_CHOICES = 5000;
/** The room a message beside a cell is given, in px */
const NOTE = { width: 240, height: 90 };
const LOOKED_UP: ReadonlySet<string> = new Set(['INDIRECT', 'OFFSET', 'INDEX']);

const inside = (range: SelectionRange, by: SelectionRange): boolean =>
  range.start.row >= by.start.row && range.end.row <= by.end.row && range.start.col >= by.start.col && range.end.col <= by.end.col;

/** How many cells of a range a rule has. */
function cellsIn(rule: SheetValidation, { start, end }: SelectionRange): number {
  return rule.ranges.reduce((count, r) => {
    const rows = Math.min(r.end.row, end.row) - Math.max(r.start.row, start.row) + 1;
    const cols = Math.min(r.end.col, end.col) - Math.max(r.start.col, start.col) + 1;
    return count + (rows > 0 && cols > 0 ? rows * cols : 0);
  }, 0);
}

export class ValidationExtension implements GridExtension {
  /** What was found out about cells, until something changes */
  private _known: { rules: readonly SheetValidation[]; sheet: string; revision: number; formulas: ValidationFormulas; broken: Map<string, boolean>; spent: { ms: number }; slow: boolean } | null = null;
  /** The message about a value that was kept: until the active cell is another than where the entry ended */
  private _note: { sheet: string; key: string; problem: InputProblem; at: string | null } | null = null;
  /** The cell whose message was closed with Escape */
  private _dismissed: string | null = null;

  constructor(private readonly _host: ObjectsHost) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: Text, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.validation[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private _rule(cell: CellCoord): SheetValidation | null {
    return ruleAt(this._sheet.objects().validations, cell);
  }

  /** What is known about a sheet as it is now. */
  private _now(sheet: SheetView) {
    const rules = sheet.objects().validations;
    const { revision } = this._host.viewport;
    const { _known } = this;
    if (_known && _known.rules === rules && _known.revision === revision && _known.sheet === sheet.name) return _known;
    return (this._known = { rules, revision, sheet: sheet.name, formulas: engineValidationFormulas(this._host.computed, sheet.name), broken: new Map(), spent: { ms: 0 }, slow: false });
  }

  /** Whether what a cell shows breaks a rule. */
  private _judge(sheet: SheetView, rule: SheetValidation, cell: CellCoord): boolean {
    const { broken, formulas } = this._now(sheet);
    const key = cellKey(cell.row, cell.col);
    let found = broken.get(key);
    if (found === undefined) broken.set(key, (found = !isAllowed(rule, cell, this._host.computed.cellValue(key, sheet.name), formulas)));
    return found;
  }

  /** The same for one of many cells that are drawn; not when all of them together take too long. */
  private _breaks(sheet: SheetView, rule: SheetValidation, cell: CellCoord): boolean {
    const now = this._now(sheet);
    const known = now.broken.get(cellKey(cell.row, cell.col));
    if (known !== undefined || now.slow) return known ?? false;
    const broken = this._host.within(() => this._judge(sheet, rule, cell), now.spent);
    now.slow = broken === null;
    return broken ?? false;
  }

  private _problem(rule: SheetValidation, cell: CellCoord, formulas: ValidationFormulas): InputProblem {
    return { style: rule.error?.style ?? 'stop', ...errorText(rule, cell, formulas, this._host.l10n) };
  }

  /** Title and text in one go. */
  private _said({ title }: { title?: string }, text: string): string {
    return title ? this._t('titled', { title, text }) : text;
  }

  /** The cells of a sheet with a value that breaks their rule, in order; null when that takes too long. */
  private _invalid(sheet: SheetView): Array<{ cell: CellCoord; rule: SheetValidation }> | null {
    const { rules } = this._now(sheet);
    if (rules.length === 0) return [];
    const merges = new MergeIndex(sheet.objects().merges, sheet);
    return this._host.within(() => {
      const found: Array<{ cell: CellCoord; rule: SheetValidation }> = [];
      for (const [key, data] of this._host.computed.getSheetData(sheet.name)) {
        if (!hasContent(data)) continue;
        const cell = parseKey(key);
        // Under a merged cell there is nothing to see or to put right
        const rule = merges.isCovered(cell) ? null : ruleAt(rules, cell);
        if (rule && this._judge(sheet, rule, cell)) found.push({ cell, rule });
      }
      return found.sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col);
    });
  }

  /** Those of the sheet shown that aren't hidden. */
  private _reachable(): CellCoord[] | null {
    const { viewport } = this._host;
    return this._invalid(this._sheet)?.flatMap(({ cell }) => {
      const { width, height } = viewport.box(cell);
      return width > 0 && height > 0 ? [cell] : [];
    }) ?? null;
  }

  invalidCells(sheet: SheetView): InvalidCell[] {
    const { formulas } = this._now(sheet);
    const found = this._invalid(sheet);
    if (!found) throw new Error('getInvalidCells: the rules take too long to check');
    return found.map(({ cell, rule }) => ({ cell, rule: rule.id, message: this._problem(rule, cell, formulas).message }));
  }

  // ─── Cells ────────────────────────────────────────────

  cell(cell: CellCoord, data: CellData | undefined): CellDecoration | null {
    const rule = this._rule(cell);
    if (!rule || !data || !hasContent(data) || !this._breaks(this._sheet, rule, cell)) return null;
    const { message } = this._problem(rule, cell, this._now(this._sheet).formulas);
    return {
      classes: 'invalid-cell',
      graphic: html`<span class="ls-invalid-mark" aria-hidden="true"></span>`,
      label: this._t('notValid', { message }),
      invalid: true,
    };
  }

  announce(cell: CellCoord): Spoken | null {
    const prompt = this._rule(cell)?.prompt;
    if (!prompt) return this._notValid(cell);
    return { after: [this._notValid(cell)?.after, this._said(prompt, prompt.text)].filter(Boolean).join(', ') };
  }

  private _notValid(cell: CellCoord): Spoken | null {
    const label = this.cell(cell, this._host.computed.getSheetData(this._sheet.name).get(cellKey(cell.row, cell.col)))?.label;
    return label ? { after: label } : null;
  }

  describe(cell: CellCoord): string[] {
    const rule = this._rule(cell);
    if (!rule) return [];
    const { l10n } = this._host;
    return [
      rule.type === 'any' ? this._t('describedAny') : this._t('described', { rule: ruleText(rule, cell, this._now(this._sheet).formulas, l10n) }),
      ...(rule.prompt ? [this._t('describedPrompt', { text: this._said(rule.prompt, rule.prompt.text) })] : []),
      ...(this._notValid(cell)?.after ? [this._notValid(cell)!.after!] : []),
    ];
  }

  // ─── Messages beside the active cell ──────────────────

  /** Show the message about a value that was kept, until the user goes on. */
  showNote(key: string, problem: InputProblem): void {
    this._note = { sheet: this._sheet.id, key, problem, at: null };
    this._dismissed = null;
  }

  private _message() {
    const { sheet, active } = this._host.selection;
    const at = `${sheet}:${cellKey(active.row, active.col)}`;
    const note = this._note;
    // Enter and Tab go on to the next cell themselves: that is where it is shown
    if (note) note.at ??= at;
    if (note && (note.at !== at || note.sheet !== sheet)) this._note = null;
    if (this._dismissed !== null && this._dismissed !== at) this._dismissed = null;
    if (this._dismissed !== null) return null;
    const prompt = this._rule(active)?.prompt;
    return this._note || prompt ? { at, active, note: this._note, prompt } : null;
  }

  layer() {
    const message = this._host.viewport.focused ? this._message() : null;
    if (!message) return null;
    const { viewport } = this._host;
    const { active, note, prompt } = message;
    if (viewport.height && !this._host.isRowInView(active.row)) return null;
    const part = (title: string | undefined, text: string) => html`${title ? html`<strong>${title}</strong>` : ''}<span>${text}</span>`;
    return html`<div class="ls-input-message" style=${inlineStyle(beside(viewport.box(active), NOTE.width, NOTE.height, viewport))}>
      ${note
        ? html`<div class="ls-input-note">${part(note.problem.title, this._t('titled', { title: coordToRef(parseKey(note.key)), text: note.problem.message }))}</div>`
        : ''}
      ${prompt ? html`<div class="ls-input-prompt">${part(prompt.title, prompt.text)}</div>` : ''}
    </div>`;
  }

  viewChanged(): void {
    if (this._message()) this._host.requestUpdate();
  }

  /** Escape closes the message and leaves the cell as it is. */
  key(e: KeyboardEvent): boolean {
    if (e.key !== 'Escape' || e.ctrlKey || e.altKey || e.shiftKey || e.metaKey) return false;
    const message = this._message();
    if (!message) return false;
    this._dismissed = message.at;
    this._note = null;
    this._host.requestUpdate();
    return true;
  }

  // ─── What is entered ──────────────────────────────────

  private _question: { answers: InputAnswers } | null = null;

  /** Whether a question about the value being entered is open: the edit stays as it is until it is answered. */
  get asking(): boolean {
    return this._question !== null;
  }

  /** Ask whether to keep a value that breaks a rule which only warns. */
  ask(key: string, typed: string, { title, message }: InputProblem, answers: InputAnswers): void {
    const question = (this._question = { answers });
    const answer = (then: () => void) => () => {
      if (this._question !== question) return;
      this.stopAsking();
      then();
    };
    void this._host
      .openDialog({
        selector: 'y11n-input-warning',
        load: () => import('../../components/y11n-input-warning.js'),
        closed: () => {
          if (this._question !== question) return;
          this._question = null;
          answers.leave(false);
        },
        render: () => html`<y11n-input-warning
          .l10n=${this._host.l10n}
          .heading=${title ?? ''}
          .message=${message}
          .typed=${this._t('typedValue', { value: typed, ref: coordToRef(parseKey(key)) })}
          @input-keep=${answer(answers.keep)}
          @input-edit=${answer(answers.edit)}
          @dialog-close=${answer(() => answers.leave(true))}
        ></y11n-input-warning>`,
      })
      .then((open) => {
        if (!open) answer(answers.edit)();
        // The edit ended while the dialog was loading
        else if (this._question !== question) this._host.closeDialog();
      });
  }

  /** The edit ended or was answered: the question goes with it. */
  stopAsking(): void {
    if (!this._question) return;
    this._question = null;
    this._host.closeDialog(false);
    this._host.requestUpdate();
  }

  checkInput(writes: readonly InputWrite[], along: readonly Command[]): ReadonlyMap<string, InputProblem> | null {
    const sheet = this._sheet;
    let rules = sheet.objects().validations;
    for (const op of along.flatMap((command) => command.plan(this._host.view) ?? [])) {
      if (op.type === 'setObject' && op.list === 'validations' && op.sheet === sheet.id) rules = withObject(rules, op.object as SheetValidation);
      else if (op.type === 'removeObject' && op.list === 'validations' && op.sheet === sheet.id) rules = withoutObject(rules, op.id);
    }
    if (rules.length === 0) return null;
    // Rules that take too long to compute let everything through, as they do for what is there
    const broken = this._host.within(() => {
      const found = brokenRules(this._host.computed, sheet.name, rules, writes);
      const formulas = engineValidationFormulas(this._host.computed, sheet.name);
      return new Map([...found].map(([key, rule]) => [key, this._problem(rule, parseKey(key), formulas)]));
    });
    return broken && broken.size > 0 ? broken : null;
  }

  choices(cell: CellCoord): Choices | null {
    const rule = this._rule(cell);
    if (rule?.type !== 'list' || rule.dropdown === false) return null;
    return { rule, list: () => this._host.within(() => this._choices(rule, cell)) ?? [] };
  }

  private _choices(rule: SheetValidation, cell: CellCoord): Choice[] {
    const { computed, l10n } = this._host;
    const locale = readerLocale(l10n);
    if (rule.values) {
      return rule.values.flatMap((choice) => {
        const { value: rawValue, numberFormat } = choiceLiteral(choice);
        return choice.trim() === '' ? [] : [{ label: choiceText(choice, locale), rawValue, numberFormat }];
      });
    }
    const sheet = this._sheet;
    const { formulas } = this._now(sheet);
    const formula = formulaAt(rule, rule.formula1!, cell);
    const place = computed.referenceOf(formula, sheet.name);
    const from = place && this._host.view.sheets().find((s) => s.name === place.sheet);
    const formatAt = from && this._host.chartCells(from).format;
    const source = formulas.evaluate(formula, cell);
    const items: unknown[] = typeof source === 'string' ? [] : formatAt ? source.values : (listItems(rule, cell, formulas) ?? []);
    const cols = typeof source === 'string' ? 1 : source.cols;
    const out = new Map<string, Choice>();
    items.forEach((value, i) => {
      if (value === undefined || value === '' || out.size >= MAX_CHOICES) return;
      const numberFormat = (typeof value === 'number' && formatAt?.(place!.sheet, place!.start.row + Math.floor(i / cols), place!.start.col + (i % cols))) || undefined;
      const label =
        typeof value === 'number' && numberFormat
          ? formatNumber(value, numberFormat, locale ?? undefined)
          : localArrayItemText(value as string | number | boolean, locale);
      const rawValue = typeof value === 'string' ? literalFor(value, 'text') : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value);
      if (typeof value !== 'object' && !out.has(label)) out.set(label, { label, rawValue, numberFormat });
    });
    return [...out.values()];
  }

  // ─── Copied cells ─────────────────────────────────────

  pasted({ mode, sheet, objects, cells }: PastedCells): PastedPart[] {
    if (mode === 'comments') return [];
    const rules = objects.validations;
    const target = this._sheet;
    const { validations } = target.objects();
    if (rules.length === 0 && (mode === 'all' || validations.length === 0)) return [];
    const pasted = new Map<string, PastedRule>();
    const cleared: CellCoord[] = [];
    for (const { from, to } of cells) {
      const rule = ruleAt(rules, from);
      if (!rule) {
        // A value pasted on a cell with a rule is checked by it; pasting only validation takes it away
        if (mode === 'validation' && ruleAt(validations, to)) cleared.push(to);
        continue;
      }
      if (sheet === target.id && ruleAt(validations, to)?.id === rule.id) continue;
      const entry = pasted.get(rule.id);
      if (entry) entry.cells.push(to);
      else pasted.set(rule.id, { rule, cells: [to], id: this._host.newId() });
    }
    if (pasted.size === 0 && cleared.length === 0) return [];
    const command = pasteValidations(target.id, [...pasted.values()], cleared);
    const ops = command.plan(this._host.view);
    if (!ops) return [];
    const given = new Set([...pasted.values()].flatMap(({ rule, id }) => [rule.id, id]));
    const detail: BeforeValidationChangeDetail = {
      action: 'paste',
      sheet: target.name,
      ranges: asRanges([...cleared, ...[...pasted.values()].flatMap((p) => p.cells)]),
      validations: ops.flatMap((op) => (op.type === 'setObject' && given.has(op.object.id) ? [op.object as SheetValidation] : [])),
    };
    return this._host.allowed('before-validation-change', detail) ? [{ command }] : [{ left: this._t('notPasted') }];
  }

  // ─── Menus ────────────────────────────────────────────

  data(): MenuEntry[] {
    return [{ id: 'validation', label: this._t('menu'), disabled: this._host.locked, run: () => void this.openDialog() }, ...this._nextEntry(true)];
  }

  menu(): MenuPart {
    return { group: 'validation', entries: [{ id: 'validation', label: this._t('menu'), disabled: this._host.locked, run: () => void this.openDialog() }, ...this._nextEntry(false)] };
  }

  /** The way to the next invalid cell; in the menu of a cell only when there is one. */
  private _nextEntry(always: boolean): MenuEntry[] {
    if (this._sheet.objects().validations.length === 0) return [];
    const cells = this._reachable();
    if (!always && cells?.length === 0) return [];
    const label = cells ? this._t('nextInvalid', { count: cells.length }) : this._t('nextInvalidUncounted');
    return [{ id: 'next-invalid', label, disabled: cells?.length === 0, run: () => void this.goToInvalid() }];
  }

  /** Go to the next cell of the sheet shown whose value breaks its rule, starting over at the end. */
  goToInvalid(): boolean {
    const cells = this._reachable();
    if (!cells?.length) {
      this._host.announce(this._t(cells ? 'noInvalid' : 'tooSlow'));
      return false;
    }
    const { active, sheet } = this._host.selection;
    const after = cells.findIndex((c) => c.row > active.row || (c.row === active.row && c.col > active.col));
    const index = Math.max(0, after);
    this._host.select(sheet, { start: cells[index], end: cells[index] });
    this._host.focusCells();
    this._host.announce(this._t('wentToInvalid', { index: index + 1, count: cells.length }));
    return true;
  }

  names(ops: readonly Operation[]): string | null {
    return ops.some((o) => (o.type === 'setObject' || o.type === 'removeObject') && o.list === 'validations') ? this._t('undoName') : null;
  }

  // ─── API ──────────────────────────────────────────────

  private _find(id: string): { sheet: SheetView; rule: SheetValidation } | null {
    for (const sheet of this._host.view.sheets()) {
      const rule = findObject(sheet.objects().validations, id);
      if (rule) return { sheet, rule };
    }
    return null;
  }

  rules(sheet: SheetView): SheetValidation[] {
    return jsonClone([...sheet.objects().validations]);
  }

  add(sheet: SheetView, { sheet: _sheet, ...input }: ValidationInput): string {
    const rule = checkedObject(VALIDATIONS, { ...input, id: this._host.newId() }, sheet, 'addValidation');
    if (!this._host.run(setValidation(this._host.view, sheet.id, rule), { source: 'programmatic' })) {
      throw new RangeError(`addValidation: a sheet can have at most ${VALIDATIONS.limit} rules`);
    }
    return rule.id;
  }

  update(id: string, changes: ValidationChanges): boolean {
    const found = this._find(id);
    if (!found) return false;
    const rule = checkedObject(VALIDATIONS, { ...found.rule, ...changes, id }, found.sheet, 'updateValidation');
    return this._host.run(setValidation(this._host.view, found.sheet.id, rule), { source: 'programmatic' });
  }

  remove(id: string): boolean {
    const found = this._find(id);
    return !!found && this._host.run(removeRule(found.sheet.id, id), { source: 'programmatic' });
  }

  clear(sheet: SheetView, range: SelectionRange): boolean {
    return this._host.run(removeValidation(sheet.id, range), { source: 'programmatic' });
  }

  // ─── Dialog ───────────────────────────────────────────

  /** The rule of the selected cells, or a new one. Its formulas are shown for the first of them. */
  private _draft(rule: SheetValidation | null, start: CellCoord): ValidationDraft {
    const locale = readerLocale(this._host.l10n);
    const type = rule?.type ?? 'any';
    const shown = (formula: string | undefined): string => {
      if (!rule || formula === undefined) return '';
      const constant = hasLimits(type) && formula.length < 40 ? Number(formula.slice(1)) : NaN;
      if (Number.isFinite(constant) && formula !== '=') return limitText(type, constant, locale);
      const at = formulaAt(rule, formula, start);
      return locale ? localizeFormula(at, locale) : at;
    };
    return {
      type,
      operator: rule?.operator ?? 'between',
      formula1: shown(rule?.formula1),
      formula2: shown(rule?.formula2),
      source: type === 'list' && !rule?.values ? 'cells' : 'values',
      values: (rule?.values ?? []).map((v) => choiceText(v, locale)).join('\n'),
      ignoreBlank: rule?.ignoreBlank !== false,
      dropdown: rule?.dropdown !== false,
      prompt: { title: rule?.prompt?.title ?? '', text: rule?.prompt?.text ?? '' },
      error: { style: rule?.error?.style ?? 'stop', title: rule?.error?.title ?? '', text: rule?.error?.text ?? '' },
      everywhere: false,
    };
  }

  /** A formula of the dialog as it is stored, or what is wrong with it. */
  private _formula(text: string, start: CellCoord): { formula: string } | { wrong: Text; params?: MessageParams } {
    const { value, problem } = this._host.typed(text.trim(), start);
    const formula = value.startsWith('=') ? value : text.trim();
    if (problem) return { wrong: 'badFormula' };
    try {
      if (callsAny(parseFormula(formula.slice(1)), LOOKED_UP)) return { formula };
    } catch {
      return { wrong: 'badFormula' };
    }
    const result = this._host.within(() => this._host.computed.evaluateArray(formula, this._sheet.name, { blanks: true, at: start }));
    // Other errors can come from what the cells hold now
    return result === '#NAME?' || result === '#REF!' ? { wrong: 'formulaError', params: { error: result } } : { formula };
  }

  /** Text that names cells, without a `=`. */
  private _reference(text: string): string | null {
    const wanted = text.trim();
    return wanted !== '' && this._host.computed.referenceOf(wanted, this._sheet.name) ? `=${wanted}` : null;
  }

  /** What a draft says, for cells from `start` on. */
  private _parts(draft: ValidationDraft, start: CellCoord): { rule: Omit<SheetValidation, 'id' | 'ranges'> } | { problem: FormProblem } {
    const locale = readerLocale(this._host.l10n);
    const { type, operator } = draft;
    const problem = (field: string, key: Text, params?: MessageParams) => ({ problem: { field: `validation-${field}`, text: this._t(key, params) } });
    const message = ({ title, text }: { title: string; text: string }) => {
      const [t, m] = [title.trim(), text.trim()];
      return m || t ? { ...(m && t ? { title: t } : {}), text: m || t } : undefined;
    };
    const prompt = message(draft.prompt);
    const error = message(draft.error);
    const rule: Omit<SheetValidation, 'id' | 'ranges'> = {
      type,
      ...(draft.ignoreBlank ? {} : { ignoreBlank: false }),
      ...(prompt ? { prompt } : {}),
      ...(error || draft.error.style !== 'stop' ? { error: { style: draft.error.style, ...error } } : {}),
    };
    const tooLong = tooLongText(
      this._host.l10n,
      ...(['prompt', 'error'] as const).flatMap((part) => [
        [`validation-${part}-title`, draft[part].title.trim(), MAX_MESSAGE_TITLE] as const,
        [`validation-${part}-text`, draft[part].text.trim(), MAX_MESSAGE] as const,
      ])
    );
    if (tooLong) return { problem: tooLong };
    const example = `A1:A${Math.min(9, this._sheet.rows)}`;

    if (type === 'list') {
      if (!draft.dropdown) rule.dropdown = false;
      if (draft.source === 'values') {
        const values = draft.values.split('\n').map((line) => line.trim()).filter(Boolean);
        if (values.length === 0) return problem('values', 'needsValues');
        if (values.length > MAX_LIST_VALUES) return problem('values', 'tooManyValues', { max: MAX_LIST_VALUES });
        if (values.some((v) => v.length > MAX_LIST_VALUE)) return problem('values', 'valueTooLong', { max: MAX_LIST_VALUE });
        return { rule: { ...rule, values: [...new Set(values.map((v) => readChoice(v, locale)))] } };
      }
      const text = draft.formula1.trim();
      const found = text.startsWith('=') ? this._formula(text, start) : { formula: this._reference(text) };
      if ('wrong' in found) return problem('reference', found.wrong, found.params);
      return found.formula === null ? problem('reference', 'badSource', { example }) : { rule: { ...rule, formula1: found.formula } };
    }
    if (type === 'custom') {
      const text = draft.formula1.trim();
      if (text === '' || text === '=') return problem('formula', 'badFormula');
      const found = this._formula(text.startsWith('=') ? text : `=${text}`, start);
      return 'wrong' in found ? problem('formula', found.wrong, found.params) : { rule: { ...rule, formula1: found.formula } };
    }
    if (type === 'any') return { rule };

    const limits: Array<{ formula: string; value: number | null }> = [];
    for (const field of takesTwo(operator) ? (['formula1', 'formula2'] as const) : (['formula1'] as const)) {
      const text = draft[field].trim();
      const id = field === 'formula1' ? 'min' : 'max';
      if (text === '') return problem(id, 'needsValue');
      if (text.startsWith('=')) {
        const found = this._formula(text, start);
        if ('wrong' in found) return problem(id, found.wrong, found.params);
        limits.push({ formula: found.formula, value: null });
        continue;
      }
      const value = readLimit(text, locale);
      const formula = value === null ? this._reference(text) : `=${value}`;
      if (formula === null) return problem(id, type === 'date' ? 'badDate' : type === 'time' ? 'badTime' : 'badNumber');
      limits.push({ formula, value });
    }
    const [lower, upper] = limits;
    if (upper && lower.value !== null && upper.value !== null && upper.value < lower.value) return problem('max', 'limitsSwapped');
    if (operator !== 'between') rule.operator = operator;
    return { rule: { ...rule, formula1: lower.formula, ...(upper ? { formula2: upper.formula } : {}) } };
  }

  private _allowed(action: BeforeValidationChangeDetail['action'], ranges: SelectionRange[], validation?: SheetValidation): boolean {
    return this._host.allowed('before-validation-change', { action, sheet: this._sheet.name, ranges, validation } satisfies BeforeValidationChangeDetail);
  }

  /** Save a draft; what is wrong with it, or null. */
  private _save(draft: ValidationDraft, ruleId: string | null, range: SelectionRange): FormProblem | null {
    const parts = this._parts(draft, range.start);
    if ('problem' in parts) return parts.problem;
    const { rule } = parts;
    if (rule.type === 'any' && !rule.prompt && !rule.error) {
      this._remove(draft.everywhere ? ruleId : null, range);
      return null;
    }
    const failed: FormProblem = { text: this._t('refused') };
    const sheet = this._sheet;
    const existing = ruleId === null ? undefined : findObject(sheet.objects().validations, ruleId);
    const everywhere = draft.everywhere && existing;
    // All cells of a rule selected: it is the same rule still
    const kept = existing && (everywhere || existing.ranges.every((r) => inside(r, range)));
    const { start } = everywhere ? existing.ranges[0] : range;
    const moved = (f: string | undefined) => f && shiftFormulaReferences(f, start.row - range.start.row, start.col - range.start.col);
    let object: SheetValidation;
    try {
      const input = {
        ...rule,
        ...(rule.formula1 ? { formula1: moved(rule.formula1) } : {}),
        ...(rule.formula2 ? { formula2: moved(rule.formula2) } : {}),
        id: kept ? existing.id : this._host.newId(),
        ranges: everywhere ? existing.ranges : [range],
      };
      object = checkedObject(VALIDATIONS, input, sheet, 'validation');
    } catch {
      return failed;
    }
    if (this._host.refuse('cannotChangeValidation') || !this._allowed('set', object.ranges, object)) return failed;
    const announce = everywhere ? this._t('savedEverywhere') : this._t('saved', { range: rangeToA1(range) });
    const command = everywhere ? changeValidation(sheet.id, existing.id, () => object) : setValidation(this._host.view, sheet.id, object);
    return this._host.run(command, { announce }) ? null : failed;
  }

  /** Remove a rule, or what rules say about a range. */
  private _remove(ruleId: string | null, range: SelectionRange): void {
    if (this._host.refuse('cannotChangeValidation')) return;
    const sheet = this._sheet;
    const rule = ruleId === null ? undefined : findObject(sheet.objects().validations, ruleId);
    if (!this._allowed('remove', rule ? rule.ranges : [range])) return;
    const params = { range: rule ? rule.ranges.map(rangeToA1).slice(0, 5).join(', ') : rangeToA1(range) };
    const done = this._host.run(rule ? removeRule(sheet.id, rule.id) : removeValidation(sheet.id, range), { announce: this._t('removed', params) });
    if (!done) this._host.announce(this._t('nothingToRemove', params));
  }

  /** Open the dialog for the selected cells. */
  openDialog(): Promise<boolean> {
    if (this._host.refuse('cannotChangeValidation')) return Promise.resolve(false);
    const { range, active } = this._host.selection;
    const list = this._sheet.objects().validations;
    const counts = list.map((r) => cellsIn(r, range)).filter((count) => count > 0);
    const rule = ruleAt(list, active) ?? list.find((r) => cellsIn(r, range) > 0) ?? null;
    const size = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
    const place = this._host.hold(range);
    const draft = this._draft(rule, range.start);
    const shared = rule !== null && !rule.ranges.every((r) => inside(r, range));
    let problem: FormProblem | null = null;
    const { l10n } = this._host;
    const locale = readerLocale(l10n);
    return this._host.openDialog({
      about: place,
      selector: 'y11n-validation-dialog',
      load: () => import('../../components/y11n-validation-dialog.js'),
      render: () => html`<y11n-validation-dialog
        .l10n=${this._host.l10n}
        .start=${draft}
        .cells=${rangeToA1(place.range)}
        .first=${coordToRef(place.cell)}
        .examples=${{ date: limitText('date', 46023, locale), time: limitText('time', 0.375, locale), cells: `A1:A${Math.min(9, this._sheet.rows)}` }}
        .exists=${rule !== null}
        .several=${counts.length > 0 && counts[0] < size}
        .shared=${shared}
        .errorDefault=${(now: ValidationDraft) => this._defaultError(now, place.cell)}
        .problem=${problem}
        @validation-save=${({ detail }: CustomEvent<ValidationDraft>) => {
          problem = this._save(detail, rule?.id ?? null, place.range);
          if (problem) this._host.requestUpdate();
          else this._host.closeDialog();
        }}
        @validation-remove=${({ detail }: CustomEvent<{ everywhere: boolean }>) => {
          this._remove(detail.everywhere ? (rule?.id ?? null) : null, place.range);
          this._host.closeDialog();
        }}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-validation-dialog>`,
    });
  }

  /** What is said about a refused value when the draft has no text of its own. */
  private _defaultError(draft: ValidationDraft, start: CellCoord): string {
    const parts = this._parts(draft, start);
    if ('problem' in parts || parts.rule.type === 'any') return '';
    const rule: SheetValidation = { ...parts.rule, id: '', ranges: [{ start, end: start }] };
    return ruleText(rule, start, engineValidationFormulas(this._host.computed, this._sheet.name), this._host.l10n);
  }
}
