/** Rules for sheet names, shared by the spreadsheet and its sheet tabs. */
import { foldCase } from '../engine/values.js';
import type { Message, MessageParams } from '../i18n/messages.js';
import { sheetNamesEn, type SheetNamesStrings } from '../i18n/ns/sheetNames.js';

/** Longest sheet name allowed (as in Excel). */
export const MAX_SHEET_NAME_LENGTH = 31;

/** What is wrong with a sheet name; also the key of its message in `SheetNamesStrings`. */
export type SheetNameProblem = keyof SheetNamesStrings;

/**
 * What a sheet name's messages are shown with: a grid's `Localization` fits.
 * Kept structural so this module (part of the DOM-free engine entry) does
 * not load the string tables.
 */
export interface SheetNameMessages {
  readonly strings: { readonly sheetNames: SheetNamesStrings };
  t(message: Message, params?: MessageParams): string;
}

/**
 * Check a name for a new or renamed sheet: 1 to 31 characters, none of
 * `: \ / ? * [ ]`, no apostrophe at either end, and not the name of another
 * sheet (ignoring case).
 *
 * @param name - The proposed name
 * @param others - Names of the other sheets
 * @returns The problem with the name, or `null` when it is fine
 */
export function sheetNameProblem(name: string, others: readonly string[]): SheetNameProblem | null {
  if (name.trim() === '') return 'empty';
  if (name !== name.trim()) return 'edgeSpace';
  if (name.length > MAX_SHEET_NAME_LENGTH) return 'tooLong';
  if (/[:\\/?*[\]]/.test(name)) return 'invalidCharacters';
  if (name.startsWith("'") || name.endsWith("'")) return 'edgeApostrophe';
  const lower = foldCase(name);
  if (others.some((other) => foldCase(other) === lower)) return 'duplicate';
  return null;
}

/**
 * The message for a problem `sheetNameProblem` found with `name`, in
 * `messages`' language (English when none is given).
 */
export function sheetNameMessage(problem: SheetNameProblem, name: string, messages?: SheetNameMessages): string {
  const params = { name, max: MAX_SHEET_NAME_LENGTH };
  if (messages) return messages.t(messages.strings.sheetNames[problem], params);
  return sheetNamesEn[problem].replace(/\{(name|max)\}/g, (_, key: 'name' | 'max') => String(params[key]));
}

/**
 * Check a name for a new or renamed sheet (see `sheetNameProblem`).
 *
 * @param name - The proposed name
 * @param others - Names of the other sheets
 * @param messages - What to word the problem with (a grid's `Localization`); English when left out
 * @returns What is wrong with the name, or `null` when it is fine
 */
export function validateSheetName(
  name: string,
  others: readonly string[],
  messages?: SheetNameMessages
): string | null {
  const problem = sheetNameProblem(name, others);
  return problem === null ? null : sheetNameMessage(problem, name, messages);
}

/** `base`, or the first of `base 2`, `base 3`, ... that no sheet is named yet. */
export function freeSheetName(base: string, existing: readonly string[]): string {
  const taken = new Set(existing.map(foldCase));
  let name = base;
  for (let i = 2; taken.has(foldCase(name)); i++) name = `${base} ${i}`;
  return name;
}

/** The first of `Sheet1`, `Sheet2`, ... that no sheet is named yet. */
export function nextSheetName(existing: readonly string[]): string {
  const taken = new Set(existing.map(foldCase));
  for (let i = existing.length + 1; ; i++) {
    const name = `Sheet${i}`;
    if (!taken.has(foldCase(name))) return name;
  }
}
