import type { TextRun } from './measure.js';

/** True when a run originates from a table cell — full p:graphicFrame deferred to U6. */
export function isTableCellRun(run: TextRun): boolean {
  return run.tag === 'th' || run.tag === 'td';
}

/** Split measured runs into table cells vs freestanding text boxes (U4 handles latter only). */
export function partitionTableRuns(runs: TextRun[]): { table: TextRun[]; freestanding: TextRun[] } {
  const table: TextRun[] = [];
  const freestanding: TextRun[] = [];
  for (const run of runs) {
    if (isTableCellRun(run)) {
      table.push(run);
    } else {
      freestanding.push(run);
    }
  }
  return { table, freestanding };
}

/** Placeholder for U6 native table cell placement. */
export function appendTableCellRuns(): void {
  // U6: map table runs into p:graphicFrame / a:tbl
}
