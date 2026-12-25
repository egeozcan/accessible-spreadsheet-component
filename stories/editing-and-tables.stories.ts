import type { Meta, StoryObj } from '@storybook/web-components-vite';
import { example } from './support/example.js';
import validation from './examples/validation.js';
import dataValidation from './examples/data-validation.js';
import comments from './examples/comments.js';
import severalFilters from './examples/several-filters.js';
import lineBreaks from './examples/line-breaks.js';
import findAndFill from './examples/find-and-fill.js';
import sorting from './examples/sorting.js';
import filter from './examples/filter.js';
import protectedSheet from './examples/protected-sheet.js';

const meta: Meta = {
  title: 'Examples/Editing and Tables',
  tags: ['autodocs'],
  parameters: {
    docs: {
      description: {
        component: `Controlling what users can enter, and the tools they get for working with a table of data: comments, find, fill, sort and filter. Most of this needs no code at all; the examples show the properties, methods and events that let your application take part.`,
      },
    },
  },
};

export default meta;

export const Validation: StoryObj = {
  name: 'Validation and locked cells',
  render: validation,
  parameters: example('validation', { height: 320 }),
};

export const DataValidation: StoryObj = {
  name: 'Data validation',
  render: dataValidation,
  parameters: example('data-validation'),
};

export const ProtectedSheet: StoryObj = {
  name: 'Protected sheet',
  render: protectedSheet,
  parameters: example('protected-sheet', { height: 360 }),
};

export const Comments: StoryObj = {
  name: 'Comments',
  render: comments,
  parameters: example('comments', { height: 360 }),
};

export const LineBreaks: StoryObj = {
  name: 'Line breaks in cells',
  render: lineBreaks,
  parameters: example('line-breaks', { height: 360 }),
};

export const FindAndFill: StoryObj = {
  name: 'Find, fill and row insertion',
  render: findAndFill,
  parameters: example('find-and-fill'),
};

export const Sorting: StoryObj = {
  name: 'Sorting',
  render: sorting,
  parameters: example('sorting', { height: 360 }),
};

export const Filter: StoryObj = {
  name: 'Filter',
  render: filter,
  parameters: example('filter'),
};

export const SeveralFilters: StoryObj = {
  name: 'Several filters',
  render: severalFilters,
  parameters: example('several-filters'),
};
