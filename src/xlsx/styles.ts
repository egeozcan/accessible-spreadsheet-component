/** What reading and writing `xl/styles.xml` share. */
import type { XlsxReportCode } from './report.js';

/** Something of a format that has no counterpart, for the report. */
export interface Issue {
  code: XlsxReportCode;
  name?: string;
}

/** The kinds of fonts files know, with the CSS name of the kind and a font of it, by number (18.8.18). */
export const FONT_KINDS: ReadonlyArray<readonly [generic: string, font: string]> = [['', ''], ['serif', 'Times New Roman'], ['sans-serif', 'Arial'], ['monospace', 'Courier New'], ['cursive', 'Comic Sans MS'], ['fantasy', 'Impact']];
