import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { ERROR_CODES, allErrorCodes, isErrorCode } from '../src/taskpane/error-codes';

/**
 * `docs/error-codes.md` is the page a user lands on after reading a code off
 * the task pane. A code with no row there is a dead end, and a row for a code
 * that no longer exists sends someone chasing a failure the app can't produce.
 * Neither shows up in any other test, so guard the two directions here — the
 * same approach `tests/csp.test.ts` takes for the deployed CSP.
 */

const DOCS = resolve(__dirname, '..', 'docs/error-codes.md');

/** The code cell of every table row in the registry doc. Codes are written as
 * `` `CODE` `` in the first column. */
function documentedCodes(): string[] {
  const md = readFileSync(DOCS, 'utf8');
  const rows = md.match(/^\|\s*`[A-Z_]+`\s*\|/gm) ?? [];
  return rows.map((row) => /`([A-Z_]+)`/.exec(row)![1]);
}

describe('error code registry', () => {
  it('EveryErrorCode_HasARowInTheDocs_NoDeadEnds', () => {
    const documented = documentedCodes();
    for (const code of allErrorCodes()) {
      expect(documented, `${code} is not documented in docs/error-codes.md`).toContain(code);
    }
  });

  it('EveryDocumentedCode_ExistsInTheRegistry_NoOrphanRows', () => {
    for (const code of documentedCodes()) {
      expect(isErrorCode(code), `docs/error-codes.md documents unknown code ${code}`).toBe(true);
    }
  });

  it('EveryErrorCode_HasANonEmptySummary', () => {
    for (const code of allErrorCodes()) {
      expect(ERROR_CODES[code].length).toBeGreaterThan(0);
    }
  });

  it('IsErrorCode_UnknownValue_ReturnsFalse', () => {
    expect(isErrorCode('NOT_A_REAL_CODE')).toBe(false);
    expect(isErrorCode(undefined)).toBe(false);
    expect(isErrorCode('toString')).toBe(false);
  });
});
