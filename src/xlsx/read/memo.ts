/** Finds our own part of a file (`../memo.ts`). */
import { isRecord } from '../../objects/collection.js';
import { hasOwn } from '../../utils/json.js';
import { type Memo, type SheetMemo, NAMESPACE } from '../memo.js';
import type { PackageReader, Relation } from './package.js';
import { parseXml } from './xml.js';

/** The memo among a workbook's `customXml` parts; the relations that are something else stay unread. */
export async function readMemo(pkg: PackageReader, relations: Relation[]): Promise<Memo | null> {
  for (const { target } of relations.filter((r) => r.type === 'customXml').slice(0, 100)) {
    const seen = pkg.seen.has(target.toLowerCase());
    const text = await pkg.text(target);
    if (text?.slice(0, 500).includes(`"${NAMESPACE}"`)) {
      for (const { target: properties } of await pkg.relations(target)) pkg.mark(properties);
      try {
        const memo: unknown = JSON.parse(parseXml(text).text);
        if (isRecord(memo) && isRecord(memo.sheets)) return memo as unknown as Memo;
      } catch {
        // Changed by someone: as if it weren't there
      }
      return null;
    }
    if (!seen) pkg.seen.delete(target.toLowerCase());
  }
  return null;
}

export function sheetMemo(memo: Memo | null, name: string): SheetMemo | undefined {
  if (!memo || !hasOwn(memo.sheets, name)) return undefined;
  const sheet: unknown = memo.sheets[name];
  return isRecord(sheet) ? (sheet as unknown as SheetMemo) : undefined;
}
