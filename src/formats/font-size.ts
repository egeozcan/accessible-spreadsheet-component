/** The font sizes a cell can have, in px: up to Excel's largest, 409 points. */
export const MIN_FONT_SIZE = 1;
export const MAX_FONT_SIZE = 545;

export const isFontSize = (size: unknown): size is number => typeof size === 'number' && size >= MIN_FONT_SIZE && size <= MAX_FONT_SIZE;
