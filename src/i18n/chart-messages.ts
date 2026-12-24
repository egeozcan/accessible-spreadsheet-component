/** The messages of charts alone, for `<y11n-chart>` and charts in words without the grid. */
import { type Localization, localizer } from './localize.js';
import { chartsEn, chartsTr } from './ns/charts.js';
import type { SpreadsheetStrings } from './strings.js';

type ChartMessages = Pick<SpreadsheetStrings, 'charts'>;

/** What charts are described with; a grid's localisation is one. */
export type ChartLocalization = Localization<ChartMessages>;

export const chartLocalizer = localizer<ChartMessages>({ charts: chartsEn }, { charts: chartsTr });
