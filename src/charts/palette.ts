/**
 * Default colours of series, in order. Each is at least 3:1 against a white
 * and a dark (#1e1e1e) background, and each is told apart from the ones
 * beside it with colour-vision deficiency (computed in `palette.test.ts`).
 * Patterns, dashes and marker shapes say the same without colour.
 */
export const SERIES_COLORS = ['#2f82dc', '#dd5f1e', '#009a7c', '#b87a00', '#dd4a88', '#0a951e', '#8a78e6', '#e04f50'] as const;

/** Lines over the colour of bars, areas and slices, as an 8 x 8 tile; the first series is plain. */
export const PATTERNS = ['', 'M-2 6L6 -2M2 10L10 2', 'M2 -2L10 6M-2 2L6 10', 'M4 0V8', 'M-2 6L6 -2M2 10L10 2M2 -2L10 6M-2 2L6 10', 'M0 4H8', 'M4 1.5A2.5 2.5 0 1 0 4 6.5A2.5 2.5 0 1 0 4 1.5Z', 'M4 0V8M0 4H8'] as const;

/** Dashes of lines; the first series is solid. */
export const DASHES = ['', '8 4', '2 4', '10 4 2 4', '14 4', '5 3', '10 3 2 3 2 3', '3 6'] as const;

/** Colour and pattern of a series or slice: no pair comes twice in the first 64. */
export function lookOf(index: number): { color: number; pattern: number } {
  const color = index % SERIES_COLORS.length;
  return { color, pattern: (color + Math.floor(index / SERIES_COLORS.length)) % PATTERNS.length };
}
