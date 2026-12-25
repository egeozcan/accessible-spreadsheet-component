/** What reading and writing tables share. */
import type { TableStyleName } from '../types.js';

/** Our styles as Excel's, given the theme we write. */
export const FILE_STYLES: Readonly<Record<TableStyleName, string>> = {
  plain: 'TableStyleLight1',
  blue: 'TableStyleMedium2',
  orange: 'TableStyleMedium3',
  grey: 'TableStyleMedium4',
  purple: 'TableStyleMedium5',
  green: 'TableStyleMedium7',
};
