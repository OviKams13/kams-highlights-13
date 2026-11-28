/**
 * Word table cells → HTML cells: `gridSpan` becomes `colSpan`; a `vMerge`
 * "restart" cell spans the "continue" cells below it in the same grid column,
 * which are not drawn.
 */
import type { Block, TableCell } from '@/docx/types';

export type LaidCell = { cell: TableCell; colSpan: number; rowSpan: number };

type TableBlock = Extract<Block, { kind: 'table' }>;

export function layoutTable(rows: TableBlock['rows']): LaidCell[][] {
  /** Grid column → the cell that is currently merging downwards there. */
  let open = new Map<number, LaidCell>();
  return rows.map((row) => {
    const next = new Map<number, LaidCell>();
    const out: LaidCell[] = [];
    let column = 0;
    for (const cell of row.cells) {
      const above = cell.vMerge === 'continue' ? open.get(column) : undefined;
      if (above) {
        above.rowSpan += 1;
        next.set(column, above);
      } else {
        // A "continue" with nothing above (damaged file) is drawn as a normal cell.
        const laid: LaidCell = { cell, colSpan: cell.gridSpan, rowSpan: 1 };
        out.push(laid);
        if (cell.vMerge) next.set(column, laid);
      }
      column += cell.gridSpan;
    }
    open = next;
    return out;
  });
}
