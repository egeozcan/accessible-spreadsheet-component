/** The conditional-format rule manager: the dialog, and what its user's changes do to the rules. */
import { html, nothing } from 'lit';
import '../../components/y11n-conditional-format-dialog.js';
import type {
  ConditionalFormatMoveDetail,
  ConditionalFormatSaveDetail,
} from '../../components/y11n-conditional-format-dialog.js';
import type { ConditionalFormatRule, ConditionalFormatRuleInput, SelectionRange } from '../../types.js';
import { describeCondition, moveRule, rangeToA1 } from '../../utils/conditional-format.js';
import { ManagerPopup, type PartHost } from './host.js';

/** What became of a change of the rules. */
export type RulesOutcome = 'applied' | 'unchanged' | 'cancelled' | 'full';

export interface ConditionalFormatsHost extends PartHost {
  readonly rules: readonly ConditionalFormatRule[];
  /** Whether the user can only look at the rules: read-only, or the sheet is protected */
  readonly rulesLocked: boolean;
  /** What a new rule applies to at first, and the size of the sheet */
  readonly selection: { range: SelectionRange; rows: number; cols: number };
  /** A rule as it is stored, with an id. Throws what is wrong with it */
  checkRule(rule: ConditionalFormatRuleInput): ConditionalFormatRule;
  changeRules(next: readonly ConditionalFormatRule[]): RulesOutcome;
}

export class ConditionalFormatManager extends ManagerPopup<ConditionalFormatsHost> {
  constructor(host: ConditionalFormatsHost) {
    super(host, 'y11n-conditional-format-dialog');
  }

  /** Change the rules, and say in the dialog what came of it. */
  private _change(next: readonly ConditionalFormatRule[], applied: string): void {
    const result = this._host.changeRules(next);
    const { t } = this._host;
    this._say(result === 'applied' ? applied : t(result === 'cancelled' ? 'changeCancelled' : result === 'full' ? 'cfTooMany' : 'nothingChanged'));
  }

  private _describe(rule: ConditionalFormatRule): string {
    return `${describeCondition(rule.condition, this._host.l10n)}, ${rangeToA1(rule.range)}`;
  }

  // The dialog is read-only when the rules are locked: events that come then are a host's own

  private readonly _handleSave = (e: CustomEvent<ConditionalFormatSaveDetail>): void => {
    const { rulesLocked, rules, t } = this._host;
    if (rulesLocked) return;
    const { id, rule } = e.detail;
    const i = id === null ? -1 : rules.findIndex((r) => r.id === id);
    if (id !== null && i === -1) {
      this._say(t('cfRuleGone'));
      return;
    }
    let saved: ConditionalFormatRule;
    try {
      saved = this._host.checkRule(id === null ? rule : { ...rule, id });
    } catch (err) {
      this._say(t('cfRuleRefused', { message: (err as Error).message }));
      return;
    }
    const next = id === null ? [saved, ...rules] : rules.map((r, at) => (at === i ? saved : r));
    this._change(next, t(id === null ? 'cfRuleAdded' : 'cfRuleSaved', { rule: this._describe(saved) }));
  };

  private readonly _handleRemove = (e: CustomEvent<{ id: string }>): void => {
    const { rulesLocked, rules, t } = this._host;
    const rule = rulesLocked ? undefined : rules.find((r) => r.id === e.detail.id);
    if (rule) this._change(rules.filter((r) => r !== rule), t('cfRuleDeleted', { rule: this._describe(rule) }));
  };

  private readonly _handleMove = (e: CustomEvent<ConditionalFormatMoveDetail>): void => {
    const { rulesLocked, rules, t } = this._host;
    const { id, index } = e.detail;
    const next = rulesLocked ? null : moveRule(rules, id, index);
    if (next) this._change(next, t('cfRuleMoved', { position: next.findIndex((r) => r.id === id) + 1, total: next.length }));
  };

  render(): unknown {
    if (!this.isOpen) return nothing;
    const { l10n, rules, rulesLocked, selection } = this._host;
    return html`<y11n-conditional-format-dialog
      .l10n=${l10n}
      .rules=${rules}
      .selection=${selection.range}
      .rows=${selection.rows}
      .cols=${selection.cols}
      .readOnly=${rulesLocked}
      .status=${this._status}
      @cf-save="${this._handleSave}"
      @cf-remove="${this._handleRemove}"
      @cf-move="${this._handleMove}"
      @cf-close="${() => this.close(true)}"
    ></y11n-conditional-format-dialog>`;
  }
}
