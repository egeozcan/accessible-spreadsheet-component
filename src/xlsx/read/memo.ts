/** Finds our own part of a file (`../memo.ts`). */
import { isRecord } from '../../objects/collection.js';
import { XlsxError } from '../errors.js';
import { type Memo, type SheetMemo, NAMESPACE } from '../memo.js';
import type { PackageReader, Relation } from './package.js';

/** The memo among a workbook's `customXml` parts; the relations that are something else stay unread. */
export async function readMemo(pkg: PackageReader, relations: Relation[]): Promise<Memo | null> {
  // Bound: 100
  for (const { target } of relations.filter((r) => r.type === 'customXml').slice(0, 100)) {
    const seen = pkg.seen.has(target.toLowerCase());
    const text = await pkg.text(target);
    if (text?.slice(0, 500).includes(`"${NAMESPACE}"`)) {
      await pkg.pace.each(await pkg.relations(target), ({ target: properties }) => pkg.mark(properties));
      try {
        const json = (await pkg.parse(text, [])).text;
        // Of two characters it can make a list
        pkg.pace.budget.spend(json.length * 20);
        const memo: unknown = JSON.parse(json);
        if (isRecord(memo) && Array.isArray(memo.sheets)) return memo as unknown as Memo;
      } catch (error) {
        if (error instanceof XlsxError && error.code === 'too-large') throw error;
        // Changed by someone: as if it weren't there
      }
      return null;
    }
    if (!seen) pkg.seen.delete(target.toLowerCase());
  }
  return null;
}

/** What is known of the sheet with a number in the file, which it keeps when it is moved or renamed. */
export function sheetMemo(memo: Memo | null, number: number | undefined): SheetMemo | undefined {
  const sheet: unknown = number === undefined ? undefined : memo?.sheets[number - 1];
  return isRecord(sheet) ? (sheet as unknown as SheetMemo) : undefined;
}
