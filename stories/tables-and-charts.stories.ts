import type { Meta, StoryObj } from '@storybook/web-components-vite';
import { example } from './support/example.js';
import tables from './examples/tables.js';
import pivotTable from './examples/pivot-table.js';
import slicers from './examples/slicers.js';
import charts from './examples/charts.js';
import sparklines from './examples/sparklines.js';
import chartElement from './examples/chart-element.js';

const meta: Meta = {
  title: 'Examples/Tables, Pivots and Charts',
  tags: ['autodocs'],
  parameters: {
    docs: {
      description: {
        component: `What people build on a sheet of data: tables that grow and are used by name in formulas, pivot tables that summarise them, slicers that filter both, charts and sparklines that show them. Users make all of these themselves, from the toolbar or with Alt+Shift+N; the examples make them from code.`,
      },
    },
  },
};

export default meta;

export const Tables: StoryObj = {
  name: 'Tables',
  render: tables,
  parameters: example('tables', { height: 440 }),
};

export const PivotTable: StoryObj = {
  name: 'Pivot table',
  render: pivotTable,
  parameters: example('pivot-table', { height: 440 }),
};

export const Slicers: StoryObj = {
  name: 'Slicers',
  render: slicers,
  parameters: example('slicers', { height: 460 }),
};

export const Charts: StoryObj = {
  name: 'Charts',
  render: charts,
  parameters: example('charts', { height: 480 }),
};

export const Sparklines: StoryObj = {
  name: 'Sparklines',
  render: sparklines,
  parameters: example('sparklines', { height: 260 }),
};

export const ChartElement: StoryObj = {
  name: 'A chart without a grid',
  render: chartElement,
  parameters: example('chart-element', { height: 420 }),
};
