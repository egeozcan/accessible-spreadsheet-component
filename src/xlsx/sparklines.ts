/** What reading and writing sparklines share: they are an extension of a worksheet. */
import type { SheetSparkline } from '../types.js';

export const EXTENSION = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
export const TYPES: Readonly<Record<string, SheetSparkline['type']>> = { line: 'line', column: 'column', stacked: 'winLoss' };
/** The colour of Excel's own, which stands for the one the grid gives */
export const DEFAULT_COLOR = { theme: 4, tint: -0.499984740745262 };
