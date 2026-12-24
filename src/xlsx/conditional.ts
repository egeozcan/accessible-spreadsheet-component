/** What reading and writing conditional formats share. */

export const EXTENSION = '{78C0D931-6437-407D-A8EE-F0AAD7539E65}';
/** What bars look like without colours of their own */
export const BAR = '#8fb8ea';
export const NEGATIVE_BAR = '#f0a1a1';
export const PLAIN = {
  containsBlanks: 'blanks',
  notContainsBlanks: 'notBlanks',
  containsErrors: 'errors',
  notContainsErrors: 'notErrors',
  duplicateValues: 'duplicates',
  uniqueValues: 'unique',
} as const;
export const DRAWN = new Set(['colorScale', 'dataBar', 'iconSet']);
