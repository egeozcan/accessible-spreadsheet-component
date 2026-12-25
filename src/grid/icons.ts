/** Icons drawn in cells. Decorative: what they stand for is in the cell's accessible name. */
import { svg } from 'lit';

/** A cell that holds several values: a list, and a grid for a 2D array. */
export const LIST_ICON = svg`<svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="M1 2.5h1.5M4.5 2.5H11M1 6h1.5M4.5 6H11M1 9.5h1.5M4.5 9.5H11" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round"/></svg>`;
export const ARRAY_ICON = svg`<svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true"><path d="M1.5 1.5h9v9h-9zM1.5 6h9M6 1.5v9" fill="none" stroke="currentColor" stroke-width="1.2"/></svg>`;

/** Filter button icons: a dropdown chevron, and a funnel for a filtered column. */
export const CHEVRON_ICON = svg`<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true"><path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg>`;
export const FUNNEL_ICON = svg`<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true"><path d="M1 1.5h8L6 5.2V9L4 8V5.2z" fill="currentColor"/></svg>`;
