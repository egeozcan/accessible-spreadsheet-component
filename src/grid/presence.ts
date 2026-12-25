/**
 * Presence rendering, colour assignment, lookup cache and announcements for
 * co-editors shown in `<y11n-spreadsheet>`.
 */
import { html, type TemplateResult } from 'lit';
import { type CellCoord, type Collaborator, cellKey, coordToRef } from '../types.js';
import { type MergeIndex, NO_MERGES } from '../merges/merge.js';
import { inlineStyle } from '../directives/inline-style.js';
import type { Localization } from '../i18n/messages.js';
import type { SheetState } from './state-types.js';

/** A collaborator's `"row:col"`, or null when it is not one. */
export function parsePresenceKey(key: string): CellCoord | null {
  const m = /^(\d+):(\d+)$/.exec(typeof key === 'string' ? key : '');
  return m ? { row: Number(m[1]), col: Number(m[2]) } : null;
}

/** Colours for collaborators without one, each with white text at 4.5:1 or more. */
const PRESENCE_COLORS = ['#0b57d0', '#b3261e', '#146c2e', '#7b1fa2', '#9a4a00', '#00639b', '#a1195f', '#4d5b00'];

/** A colour for a collaborator without one: always the same for the same id. */
export function presenceColor(id: string): string {
  let hash = 0;
  for (const ch of String(id)) hash = (hash * 31 + ch.codePointAt(0)!) >>> 0;
  return PRESENCE_COLORS[hash % PRESENCE_COLORS.length];
}

export interface PresenceCache {
  from: Collaborator[];
  sheet: string;
  merges: MergeIndex;
  at: Map<string, Collaborator[]>;
}

/** Build or reuse the per-cell lookup of collaborators on `sheetUid` (editing first). Those in merged cells are on their anchor. */
export function buildPresenceCache(
  cache: PresenceCache | null,
  collaborators: Collaborator[],
  sheetUid: string,
  merges: MergeIndex = NO_MERGES
): PresenceCache {
  if (cache && cache.from === collaborators && cache.sheet === sheetUid && cache.merges === merges) return cache;
  const at = new Map<string, Collaborator[]>();
  for (const c of collaborators ?? []) {
    if (c.sheet !== sheetUid) continue;
    const cell = merges.size > 0 ? parsePresenceKey(c.activeCell) : null;
    const { row, col } = cell ? merges.anchorOf(cell) : { row: -1, col: -1 };
    const key = cell ? cellKey(row, col) : c.activeCell;
    const list = at.get(key);
    if (list) list.push(c);
    else at.set(key, [c]);
  }
  for (const list of at.values()) list.sort((a, b) => Number(!!b.editing) - Number(!!a.editing));
  return { from: collaborators, sheet: sheetUid, merges, at };
}

/** Names as a list in the grid's language: `Ana, Bo, and Cem`. */
function joinNames(names: string[], tag: string): string {
  return new Intl.ListFormat(tag, { type: 'conjunction' }).format(names);
}

/** What a cell says about the co-editors on it, after its value: `, Bo is editing, Ana is here`. */
export function formatPresenceLabel(list: Collaborator[], l10n: Localization): string {
  const g = l10n.strings.grid;
  const editing = list.filter((c) => c.editing).map((c) => c.name);
  const here = list.filter((c) => !c.editing).map((c) => c.name);
  if (editing.length > 0 && here.length > 0) {
    return l10n.t(g.presenceEditingAndHere, {
      editing: l10n.t(g.presenceEditingClause, { names: joinNames(editing, l10n.tag), count: editing.length }),
      here: l10n.t(g.presenceHereClause, { names: joinNames(here, l10n.tag), count: here.length }),
    });
  }
  if (editing.length > 0) return l10n.t(g.presenceEditing, { names: joinNames(editing, l10n.tag), count: editing.length });
  if (here.length > 0) return l10n.t(g.presenceHere, { names: joinNames(here, l10n.tag), count: here.length });
  return '';
}

/** The outline, name tag and screen reader text of the co-editors on a cell. */
export function renderPresenceBadge(list: Collaborator[], l10n: Localization): TemplateResult {
  const first = list[0];
  return html`<span
      class="ls-presence ${first.editing ? 'editing' : ''}"
      aria-hidden="true"
      style=${inlineStyle({ '--_presence-color': first.color || presenceColor(first.id) })}
      ><span class="ls-presence-tag">${l10n.t(l10n.strings.grid.presenceTag, { name: first.name, count: list.length - 1 })}</span></span
    ><span class="sr-only ls-presence-label">${formatPresenceLabel(list, l10n)}</span>`;
}

/** Alt+Shift+P: announce where every co-editor is across the workbook. */
export function formatPresenceAnnouncement(
  collaborators: readonly Collaborator[],
  sheets: readonly Pick<SheetState, 'uid' | 'name'>[],
  l10n: Localization
): string {
  const g = l10n.strings.grid;
  if (collaborators.length === 0) return l10n.t(g.presenceNobody);
  return collaborators
    .map((c) => {
      const state = sheets.find((s) => s.uid === c.sheet);
      const cell = parsePresenceKey(c.activeCell);
      if (!state || !cell) return l10n.t(g.presencePositionUnknown, { name: c.name });
      return l10n.t(c.editing ? g.presencePositionEditing : g.presencePosition, {
        name: c.name,
        sheet: state.name,
        ref: coordToRef(cell),
      });
    })
    .join(' ');
}
