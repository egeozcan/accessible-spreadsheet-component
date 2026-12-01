/**
 * Small JSON-data and validation helpers shared across the engine, workbook
 * codec and co-editing modules. DOM-free so the engine entry can import it.
 */

/** Deep-copy plain JSON-serialisable data so callers share no references. */
export function jsonClone<T>(value: T): T {
  return JSON.parse(JSON.stringify(value)) as T;
}

/** Own-property check: keys like `__proto__` or `constructor` in untrusted input stay data. */
export function hasOwn(object: object, key: string): boolean {
  return Object.prototype.hasOwnProperty.call(object, key);
}

/** Format the leading problems of a `WorkbookError` or `OperationError` message. */
export function formatValidationProblems(
  label: string,
  rootPath: string,
  problems: readonly { path: string; message: string }[]
): string {
  const summary = problems
    .slice(0, 3)
    .map((p) => `${p.path || rootPath}: ${p.message}`)
    .join('; ');
  return `${label}: ${summary}${problems.length > 3 ? ` (and ${problems.length - 3} more)` : ''}`;
}
