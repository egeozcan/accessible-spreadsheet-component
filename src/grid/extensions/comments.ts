/** Comments in the grid: marks on cells, the card of a cell's threads, the list of all, going from one to the next. */
import { html, nothing } from 'lit';
import type { TemplateResult } from 'lit';
import { type BeforeCommentChangeDetail, type CellCoord, type ObjectsChangeDetail, type SheetComment, coordToRef } from '../../types.js';
import type { Operation } from '../../collab/operation-types.js';
import { COMMENTS, type CommentThread, commentThreads, threadsAt } from '../../comments/comment.js';
import {
  addComment,
  commentsIn,
  copyComments,
  editComment,
  moveComments,
  removeComment,
  removeComments,
  replyToComment,
  resolveThread,
} from '../../comments/commands.js';
import { type CommentAuthor, commentTime, countOf, excerpt, isOwn, threadText } from '../../comments/words.js';
import type { CommentDrafts } from '../../components/y11n-comment-card.js';
import type { FormProblem } from '../../components/modal.js';
import { inlineStyle } from '../../directives/inline-style.js';
import type { MessageParams } from '../../i18n/messages.js';
import type { CommentStrings } from '../../i18n/ns/comments.js';
import { findObject } from '../../objects/collection.js';
import type { Command, SheetObjects, SheetView } from '../../objects/command.js';
import { beside } from '../../utils/beside.js';
import {
  type CellDecoration,
  type GridExtension,
  type MenuEntry,
  type MenuPart,
  type MenuTarget,
  type ObjectsHost,
  type Place,
  type PastedCells,
  type PastedPart,
  type Spoken,
  checkedObject,
} from '../objects-host.js';

export interface CommentOptions {
  /** Name of the sheet. Default: the one shown */
  sheet?: string;
  /** Default: `currentUser` */
  author?: CommentAuthor;
}

/** The room the card and the preview get beside a cell, in px */
/** With less height than `least` it covers its cell, as other dialogs do */
const CARD = { width: 320, height: 300, least: 180 };
const PREVIEW = { width: 260, height: 160 };
/** How long the pointer rests on a mark before its comments are shown, and is away before they go, in ms */
const HOVER = { open: 400, close: 300 };
/** Replies shown in the preview: the last ones */
const PREVIEWED = 3;
/** Of a co-editor's comment that is said */
const SAID = 200;

/** The cell of a card. */
interface CardCell {
  place: Place;
  /** What drafts for a new thread are kept under */
  key: string;
  /** The same for replies and edits: ids of its comments, as the card showed them last */
  others: string[];
}

const same = (a: CellCoord, b: CellCoord): boolean => a.row === b.row && a.col === b.col;

export class CommentsExtension implements GridExtension {
  /** What was typed and not sent, while the grid lives */
  private readonly _drafts: CommentDrafts = new Map();
  /** The cells it was typed for, which go along with rows, columns and sorts */
  private readonly _drafted = new Set<CardCell>();
  private _cards = 0;
  private _card: { of: CardCell; status: string; problem: FormProblem | null } | null = null;
  private _preview: Place | null = null;
  private _hover: ReturnType<typeof setTimeout> | undefined;

  constructor(private readonly _host: ObjectsHost) {}

  // ─── Reading ──────────────────────────────────────────

  private _t(key: keyof CommentStrings, params?: MessageParams): string {
    const { l10n } = this._host;
    return l10n.t(l10n.strings.comments[key], params);
  }

  private get _sheet(): SheetView {
    return this._host.sheet;
  }

  private get _user(): CommentAuthor {
    const user = this._host.user;
    // Without a name nothing could be stored
    if (!user?.name) return { ...user, name: this._t('author') };
    return user.id === undefined ? { name: user.name } : { id: user.id, name: user.name };
  }

  private _threads(cell: CellCoord): readonly CommentThread[] {
    return threadsAt(this._sheet.objects().comments, cell);
  }

  /** The threads of the sheet shown whose row isn't hidden. */
  private _reachable(): CommentThread[] {
    return commentThreads(this._sheet.objects().comments).filter(({ cell }) => this._isVisible(cell));
  }

  private _isVisible(cell: CellCoord): boolean {
    const { width, height } = this._host.viewport.box(cell);
    return width > 0 && height > 0;
  }

  // ─── Cells ────────────────────────────────────────────

  cell(cell: CellCoord): CellDecoration | null {
    const threads = this._threads(cell);
    if (threads.length === 0) return null;
    const open = threads.some((t) => !t.resolved);
    return {
      graphic: html`<span
        class="ls-comment-mark ${open ? '' : 'resolved'}"
        aria-hidden="true"
        @pointerenter=${(e: PointerEvent) => e.pointerType === 'mouse' && this._hoverOver(cell)}
        @pointerleave=${() => this._hoverOut()}
        @click=${(e: MouseEvent) => this._pressMark(e, cell)}
        @dblclick=${(e: Event) => e.stopPropagation()}
        ><svg viewBox="0 0 9 9"><path d="M1 1h7v7z" /></svg
      ></span>`,
      label: threadText(threads, this._host.l10n),
    };
  }

  /** Pressing the mark made its cell the active one, unless a formula being edited took it as a reference. */
  private _pressMark(e: MouseEvent, cell: CellCoord): void {
    if (e.shiftKey || e.ctrlKey || e.metaKey || !same(this._host.selection.active, cell)) return;
    void this.open();
  }

  announce(cell: CellCoord): Spoken | null {
    const count = countOf(this._threads(cell));
    if (count === 0) return null;
    const keys = this._host.shortcut('comments');
    return { after: keys ? this._t('hasKeys', { count, keys }) : this._t('has', { count }) };
  }

  describe(cell: CellCoord): string[] {
    const all = this._threads(cell).flatMap(({ first, replies }) => [first, ...replies]);
    if (all.length === 0) return [];
    const last = all.reduce((a, b) => (Date.parse(b.at) >= Date.parse(a.at) ? b : a));
    return [this._t('described', { count: all.length, name: last.author.name })];
  }

  // ─── The preview under the pointer ────────────────────

  private _hoverOver(cell: CellCoord): void {
    clearTimeout(this._hover);
    this._hover = setTimeout(() => {
      if (this._card) return;
      this._preview = this._host.hold({ start: cell, end: cell }, { sorted: true });
      window.addEventListener('keydown', this._escapePreview, true);
      this._host.requestUpdate();
    }, HOVER.open);
  }

  private _hoverOut(): void {
    clearTimeout(this._hover);
    if (this._preview) this._hover = setTimeout(() => this._closePreview(), HOVER.close);
  }

  private _closePreview(): void {
    clearTimeout(this._hover);
    window.removeEventListener('keydown', this._escapePreview, true);
    if (!this._preview) return;
    this._preview = null;
    this._host.requestUpdate();
  }

  /** Wherever the focus is: the pointer opened it. */
  private readonly _escapePreview = (e: KeyboardEvent): void => {
    if (e.key !== 'Escape') return;
    // Not for a grid that was taken off the page with its preview open
    if (this._host.connected) {
      e.preventDefault();
      e.stopPropagation();
    }
    this._closePreview();
  };

  layer(): TemplateResult | null {
    const preview = this._preview;
    if (!preview || preview.gone || this._card || preview.sheet !== this._sheet.id) return null;
    const threads = this._threads(preview.cell);
    if (threads.length === 0) return null;
    const { viewport, l10n } = this._host;
    const said = ({ author, at, text }: SheetComment) => html`<div class="ls-comment">
      <strong dir="auto">${author.name}</strong> <time datetime=${at}>${commentTime(at, l10n)}</time>
      <div class="ls-comment-text" dir="auto">${text}</div>
    </div>`;
    return html`<div
      class="ls-comment-preview"
      aria-hidden="true"
      style=${inlineStyle(beside(viewport.box(preview.cell), PREVIEW.width, PREVIEW.height, viewport))}
      @pointerenter=${() => clearTimeout(this._hover)}
      @pointerleave=${() => this._hoverOut()}
    >
      ${threads.map(({ first, replies }) => {
        const more = replies.length - PREVIEWED;
        return html`${said(first)} ${more > 0 ? html`<div>${this._t('moreReplies', { count: more })}</div>` : nothing} ${replies.slice(-PREVIEWED).map(said)}`;
      })}
    </div>`;
  }

  // ─── The card ─────────────────────────────────────────

  /** What a card for the active cell is about: the same as before when something typed there waits. */
  private _cellOf(active: CellCoord): CardCell {
    const sheet = this._sheet.id;
    const threads = this._keysAt(active);
    const known = [...this._drafted].find(({ place }) => place.sheet === sheet && same(place.cell, active));
    if (!known) {
      const of: CardCell = { place: this._host.hold({ start: active, end: active }, { sorted: true, gone: () => this._lost(of) }), key: `cell:${++this._cards}`, others: threads };
      return of;
    }
    // A reply to a thread that was deleted meanwhile is there for a new one
    for (const key of known.others.filter((other) => !threads.includes(other) && this._drafts.has(other))) {
      this._drafts.set(known.key, [this._drafts.get(known.key), this._drafts.get(key)].filter(Boolean).join('\n\n'));
      this._drafts.delete(key);
    }
    known.others = threads;
    return known;
  }

  /** What replies and edits are kept under at a cell. */
  private _keysAt(cell: CellCoord): string[] {
    return this._threads(cell).flatMap(({ first, replies }) => [first, ...replies]).flatMap(({ id }) => [id, `edit:${id}`]);
  }

  private _hasDrafts({ key, others }: CardCell): boolean {
    return [key, ...others].some((k) => this._drafts.has(k));
  }

  /** The cell of something typed was deleted, and that with it. */
  private _lost(of: CardCell): void {
    // An open card says so itself, as it closes
    if (this._card?.of === of || !this._hasDrafts(of)) return;
    this._host.announceRemote(this._forget(of));
  }

  private _forget(of: CardCell): string {
    for (const key of [of.key, ...of.others]) this._drafts.delete(key);
    this._drafted.delete(of);
    return this._t('draftLost', { ref: coordToRef(of.place.cell), reason: of.place.gone });
  }

  /** Open the comments of the active cell, or a field for the first one. */
  async open(): Promise<boolean> {
    this._closePreview();
    const { active } = this._host.selection;
    if (this._threads(active).length === 0 && this._host.refuse('cannotChangeComments')) return false;
    const of = this._cellOf(active);
    const card = { of, status: '', problem: null };
    const opened = await this._host.openDialog({
      about: of.place,
      lost: (reason) => {
        const drafts = this._hasDrafts(of);
        if (drafts && of.place.gone) return this._forget(of);
        const { l10n } = this._host;
        const closed = l10n.t(l10n.strings.collab.dialogClosed, { reason });
        return drafts ? `${closed}. ${this._t('keptDraft', { ref: coordToRef(of.place.cell) })}` : closed;
      },
      selector: 'y11n-comment-card',
      load: () => import('../../components/y11n-comment-card.js'),
      closed: () => this._closed(card),
      render: () => {
        // From here on: opening it closed whatever was open, and may have failed before
        this._card = card;
        return this._renderCard(card);
      },
    });
    return opened;
  }

  private _renderCard(card: NonNullable<CommentsExtension['_card']>): TemplateResult {
    const { viewport, l10n } = this._host;
    const { cell } = card.of.place;
    card.of.others = this._keysAt(cell);
    return html`<y11n-comment-card
      style=${inlineStyle(beside(viewport.box(cell), CARD.width, CARD.height, viewport, CARD.least))}
      .l10n=${l10n}
      .ref=${coordToRef(cell)}
      .threads=${this._threads(cell)}
      .place=${card.of.key}
      .user=${this._user}
      .drafts=${this._drafts}
      .readOnly=${!this._host.mayComment}
      .status=${card.status}
      .problem=${card.problem}
      @comment-send=${(e: CustomEvent<{ text: string; thread: string | null }>) => this._send(e.detail.text, e.detail.thread)}
      @comment-edit=${(e: CustomEvent<{ id: string; text: string }>) => this._edit(e.detail.id, e.detail.text)}
      @comment-remove=${(e: CustomEvent<{ id: string }>) => this._remove(e.detail.id)}
      @comment-resolve=${(e: CustomEvent<{ id: string; resolved: boolean }>) => this._resolve(e.detail.id, e.detail.resolved)}
      @comment-typed=${() => this._say('')}
      @dialog-close=${() => this._host.closeDialog()}
    ></y11n-comment-card>`;
  }

  private _closed(card: NonNullable<CommentsExtension['_card']>): void {
    if (this._card !== card) return;
    this._card = null;
    const { of } = card;
    if (of.place.gone || !this._hasDrafts(of)) return void this._drafted.delete(of);
    this._drafted.add(of);
    this._host.announce(this._t('keptDraft', { ref: coordToRef(of.place.cell) }));
  }

  /** In the card, whose status region is the one that is read while it is open. */
  private _say(status: string, problem: FormProblem | null = null): void {
    if (!this._card) return;
    this._card.status = status;
    this._card.problem = problem;
    this._host.requestUpdate();
  }

  /** What the user does: checked, and offered to the page first. */
  private _change(action: BeforeCommentChangeDetail['action'], comments: SheetComment[], command: Command, field?: string, text?: string): boolean {
    if (this._host.refuse('cannotChangeComments')) return false;
    const sheet = this._sheet;
    const full = action === 'add' && sheet.objects().comments.length >= COMMENTS.limit;
    const detail: BeforeCommentChangeDetail = { action, sheet: sheet.name, comments: comments.map((c) => ({ ...c })), ...(text === undefined ? {} : { text }) };
    if (!full && this._host.allowed('before-comment-change', detail) && this._host.run(command)) return true;
    const problem = this._t(full ? 'full' : 'notSaved');
    this._say('', field ? { text: problem, field } : { text: problem });
    return false;
  }

  private _new(text: string): Pick<SheetComment, 'id' | 'author' | 'text' | 'at'> {
    return { id: this._host.newId(), author: this._user, text, at: new Date().toISOString() };
  }

  private _send(text: string, thread: string | null): void {
    if (!this._card) return;
    const { id: sheet } = this._sheet;
    const { key, place: { cell } } = this._card.of;
    const comment = this._new(text);
    const command = thread === null ? addComment(sheet, cell, comment) : replyToComment(sheet, thread, comment);
    if (!this._change('add', [{ ...comment, cell: { ...cell }, ...(thread === null ? {} : { parent: thread }) }], command, 'comment-text')) return;
    this._drafts.delete(thread ?? key);
    this._say(this._t(thread === null ? 'added' : 'replied'));
  }

  private _find(id: string): SheetComment | undefined {
    return findObject(this._sheet.objects().comments, id);
  }

  private _edit(id: string, text: string): void {
    const comment = this._find(id);
    if (!comment || !this._change('edit', [comment], editComment(this._sheet.id, id, text, new Date().toISOString()), 'comment-edit', text)) return;
    this._drafts.delete(`edit:${id}`);
    this._say(this._t('saved'));
  }

  private _remove(id: string): void {
    const comment = this._find(id);
    if (!comment) return;
    const count = commentThreads(this._sheet.objects().comments).find(({ first }) => first.id === id)?.replies.length ?? 0;
    if (!this._change('remove', [comment], removeComment(this._sheet.id, id))) return;
    const said = count > 0 ? this._t('removedThread', { count }) : this._t('removed');
    if (this._card && this._threads(this._card.of.place.cell).length > 0) return this._say(said);
    this._host.closeDialog();
    this._host.announce(said);
  }

  private _resolve(id: string, resolved: boolean): void {
    const comment = this._find(id);
    if (!comment || !this._change(resolved ? 'resolve' : 'reopen', [comment], resolveThread(this._sheet.id, id, resolved))) return;
    this._say(this._t(resolved ? 'resolvedNow' : 'reopenedNow'));
  }

  // ─── Going to comments ────────────────────────────────

  /** Go to a cell with a comment. One in a hidden row or column is said to be there. */
  private _go(sheet: string, cell: CellCoord, said = ''): boolean {
    this._host.select(sheet, { start: cell, end: cell });
    this._host.focusCells();
    if (this._host.selection.sheet !== sheet) return false;
    const there = same(this._host.selection.active, cell);
    this._host.announce(there ? said : this._t(this._host.viewport.box(cell).height > 0 ? 'hiddenColumn' : 'hidden', { ref: coordToRef(cell) }));
    return there;
  }

  /** Go to the next thread of the sheet shown (the previous one with -1), going round at its ends. */
  private _step(by: 1 | -1): void {
    const cells = this._reachable()
      .map(({ cell }) => cell)
      .filter((cell, i, all) => i === 0 || !same(cell, all[i - 1]));
    if (cells.length === 0) return this._host.announce(this._t('none'));
    const { active, sheet } = this._host.selection;
    const order = (c: CellCoord) => c.row - active.row || c.col - active.col;
    const next = by > 0 ? cells.findIndex((c) => order(c) > 0) : cells.reduce((last, c, i) => (order(c) < 0 ? i : last), -1);
    const index = next >= 0 ? next : by > 0 ? 0 : cells.length - 1;
    this._go(sheet, cells[index], this._t('position', { index: index + 1, count: cells.length }));
  }

  /** Open the list of every thread of the workbook. */
  openAll(): Promise<boolean> {
    return this._host.openDialog({
      selector: 'y11n-comments-dialog',
      load: () => import('../../components/y11n-comments-dialog.js'),
      render: () => html`<y11n-comments-dialog
        .l10n=${this._host.l10n}
        .groups=${this._host.view.sheets().map((sheet) => ({ sheet: sheet.id, name: sheet.name, threads: commentThreads(sheet.objects().comments) }))}
        @comment-go=${({ detail }: CustomEvent<{ sheet: string; thread: string }>) => {
          const list = this._host.view.sheet(detail.sheet)?.objects().comments ?? [];
          const thread = commentThreads(list).find(({ first }) => first.id === detail.thread);
          this._host.closeDialog(false);
          if (thread) this._go(detail.sheet, thread.cell);
          else this._host.focusCells();
        }}
        @dialog-close=${() => this._host.closeDialog()}
      ></y11n-comments-dialog>`,
    });
  }

  // ─── Menus ────────────────────────────────────────────

  private _openEntry(cell: CellCoord): MenuEntry {
    const count = countOf(this._threads(cell));
    return {
      id: 'comment',
      label: count > 0 ? this._t('openMenu', { count }) : this._t('addMenu'),
      disabled: count === 0 && !this._host.mayComment,
      run: () => void this.open(),
    };
  }

  menu(cell: CellCoord, { range }: MenuTarget): MenuPart {
    const entries = [this._openEntry(cell)];
    const user = this._user;
    const there = commentThreads(this._sheet.objects().comments);
    const here = there.length > 0 ? commentsIn(this._sheet, range) : [];
    if (here.length > 0) {
      const own = commentsIn(this._sheet, range, (first) => isOwn(first, user)).length > 0;
      entries.push({
        id: 'delete-comments',
        label: this._t('removeMenu'),
        disabled: !own || !this._host.mayComment,
        ...(this._host.mayComment && !own ? { description: this._t('onlyOwn') } : {}),
        run: () => this._removeSelected(range),
      });
    }
    if (there.length > 0) {
      entries.push(
        { id: 'next-comment', label: this._t('next'), run: () => this._step(1) },
        { id: 'previous-comment', label: this._t('previous'), run: () => this._step(-1) }
      );
    }
    return { group: 'comment', entries };
  }

  /** Delete the threads the user began in the selected cells. */
  private _removeSelected(range: MenuTarget['range']): void {
    const user = this._user;
    const mine = (first: SheetComment) => isOwn(first, user);
    const sheet = this._sheet;
    const count = commentsIn(sheet, range, mine).length;
    const first = commentThreads(sheet.objects().comments).flatMap((t) => (commentsIn(sheet, range, (c) => c === t.first && mine(c)).length > 0 ? [t.first] : []));
    if (this._change('remove', first, removeComments(sheet.id, range, mine))) this._host.announce(this._t('removedMany', { count }));
  }

  insert(): MenuEntry[] {
    return [{ ...this._openEntry(this._host.selection.active), separate: true }, { id: 'all-comments', label: this._t('allMenu'), run: () => void this.openAll() }];
  }

  names(ops: readonly Operation[]): string | null {
    const cells = new Set<string>();
    for (const op of ops) {
      if (op.type === 'setObject' && op.list === 'comments') cells.add(coordToRef((op.object as SheetComment).cell));
      else if (op.type === 'removeObject' && op.list === 'comments') cells.add('');
    }
    if (cells.size === 0) return null;
    const [ref] = cells;
    return cells.size === 1 && ref !== '' ? this._t('named', { ref }) : this._t('list');
  }

  // ─── Others ───────────────────────────────────────────

  objectsChanged(sheet: string, before: SheetObjects, after: SheetObjects, source: ObjectsChangeDetail['source']): void {
    const { selection } = this._host;
    if (source !== 'remote' || sheet !== selection.sheet || before.comments === after.comments) return;
    const known = new Set(before.comments.map((c) => c.id));
    const user = this._host.user;
    const active = this._card?.of.place.cell ?? selection.active;
    for (const comment of after.comments) {
      if (known.has(comment.id) || !same(comment.cell, active) || (user && isOwn(comment, this._user))) continue;
      const said = this._t('arrived', { name: comment.author.name, ref: coordToRef(comment.cell), text: excerpt(comment.text, SAID) });
      if (this._card) this._say(said);
      else this._host.announceRemote(said);
    }
  }

  pasted({ mode, sheet, objects, moves, cells }: PastedCells): PastedPart[] {
    if (mode === 'validation' || !this._host.mayComment) return [];
    const target = this._sheet;
    const { comments } = objects;
    if (comments.length === 0 && (mode === 'all' || target.objects().comments.length === 0)) return [];
    const user = this._user;
    const protection = this._host.protection(sheet);
    // They leave a sheet only when the user may comment there
    const moving = moves && (protection === null || protection.allowComments) ? cells.filter(({ from }) => moves(from) && threadsAt(comments, from).length > 0) : [];
    const staying = moving.length > 0 ? cells.filter(({ from }) => !moves!(from)) : cells;
    // Users delete only their own
    const mine = (first: SheetComment) => isOwn(first, user);
    // The same ids each time it is planned: the page is told them
    const ids: string[] = [];
    let used = 0;
    const parts = [
      moveComments(sheet, target.id, comments, moving, mine),
      copyComments(target.id, comments, staying, mode === 'comments', () => (ids[used++] ??= this._host.newId()), mine),
    ];
    const command: Command = {
      sheet: target.id,
      plan(view) {
        used = 0;
        const ops = parts.flatMap((part) => part.plan(view) ?? []);
        return ops.length > 0 ? ops : null;
      },
    };
    const ops = command.plan(this._host.view);
    if (!ops) return [];
    const detail: BeforeCommentChangeDetail = {
      action: 'paste',
      sheet: target.name,
      comments: ops.flatMap((op) => (op.type === 'setObject' && (op.object as SheetComment).parent === undefined ? [op.object as SheetComment] : [])),
      removed: ops.flatMap((op) => (op.type === 'removeObject' && op.sheet === target.id ? (findObject(target.objects().comments, op.id) ?? []) : [])).filter((c) => c.parent === undefined),
    };
    return this._host.allowed('before-comment-change', detail) ? [{ command }] : [{ left: this._t('notPasted') }];
  }

  // ─── API ──────────────────────────────────────────────

  add(sheet: SheetView, cell: CellCoord, text: string, author = this._user): string {
    const comment = checkedObject(COMMENTS, { ...this._new(text), author, cell }, sheet, 'addComment');
    const { cell: at, ...rest } = comment;
    if (!this._host.run(addComment(sheet.id, at, rest), { source: 'programmatic' })) throw new RangeError('addComment: the sheet has as many comments as it can have');
    return comment.id;
  }

  /** The sheet a comment is on. */
  private _sheetOf(id: string): SheetView | undefined {
    return this._host.view.sheets().find((sheet) => findObject(sheet.objects().comments, id));
  }

  reply(id: string, text: string, author = this._user): string | null {
    const sheet = this._sheetOf(id);
    if (!sheet) return null;
    const { cell } = findObject(sheet.objects().comments, id)!;
    const { cell: _cell, ...comment } = checkedObject(COMMENTS, { ...this._new(text), author, cell }, sheet, 'replyToComment');
    if (!this._host.run(replyToComment(sheet.id, id, comment), { source: 'programmatic' })) throw new RangeError('replyToComment: the sheet has as many comments as it can have');
    return comment.id;
  }

  update(id: string, text: string): boolean {
    const sheet = this._sheetOf(id);
    if (!sheet) return false;
    const comment = findObject(sheet.objects().comments, id)!;
    checkedObject(COMMENTS, { ...comment, text }, sheet, 'updateComment');
    if (text !== comment.text) this._host.run(editComment(sheet.id, id, text, new Date().toISOString()), { source: 'programmatic' });
    return true;
  }

  remove(id: string): boolean {
    const sheet = this._sheetOf(id);
    return sheet !== undefined && this._host.run(removeComment(sheet.id, id), { source: 'programmatic' });
  }

  resolve(id: string, resolved: boolean): boolean {
    const sheet = this._sheetOf(id);
    if (!sheet) return false;
    const thread = commentThreads(sheet.objects().comments).find(({ first, replies }) => first.id === id || replies.some((r) => r.id === id))!;
    return this._host.run(resolveThread(sheet.id, thread.first.id, resolved), { source: 'programmatic' });
  }
}
