import type { TableCellEdge } from "@pptkit/core";
import type { TableMerge } from "./table-scalar-bindings.js";

type Member = { merge: TableMerge; side: TableCellEdge };
type Stroke = { key: string; color?: string; extra: boolean; hidden: number };
const merged = (cell: TableMerge) => cell.rows > 1 || cell.columns > 1;

/** Walk opposite sides between consecutive common endpoints. A staggered
 * partition can require more than two logical cells to change together.
 * Index only anchor corners, never the full rectangular grid. */
export async function linkAdjacentBorders(
  cells: ReadonlyMap<TableMerge, unknown>, columns: number,
  stroke: (cell: TableMerge, side: TableCellEdge) => Stroke | undefined,
  checkpoint: () => Promise<void>,
) {
  const starts = new Map<number, TableMerge>();
  for (const cell of cells.keys()) {
    await checkpoint();
    starts.set(cell.row * columns + cell.column, cell);
  }
  for (const side of ["bottom", "right"] as const) {
    const horizontal = side === "bottom", opposite = horizontal ? "top" : "left";
    const ends = new Map<number, TableMerge>();
    const span = (cell: TableMerge) => horizontal ? cell.columns : cell.rows;
    const step = horizontal ? 1 : columns;
    for (const cell of cells.keys()) {
      await checkpoint();
      if (!horizontal && cell.column + cell.columns === columns) continue;
      const corner = cell.row * columns + cell.column + (horizontal ? cell.rows * columns : cell.columns);
      ends.set(corner, cell);
    }
    for (const [corner, first] of ends) {
      await checkpoint();
      const second = starts.get(corner);
      if (!second || !merged(first) && !merged(second)) continue;
      const members: Member[] = [{ merge: first, side }, { merge: second, side: opposite }];
      let a = span(first), b = span(second), leftMerged = merged(first), rightMerged = merged(second);
      while (a !== b) {
        await checkpoint();
        const left = a < b;
        const next = (left ? ends : starts).get(corner + Math.min(a, b) * step);
        if (!next) break;
        members.push({ merge: next, side: left ? side : opposite });
        if (left) { a += span(next); leftMerged ||= merged(next); }
        else { b += span(next); rightMerged ||= merged(next); }
      }
      if (!leftMerged || !rightMerged) continue;
      // Disable independent writes even if one participant is unsupported.
      const baseline = stroke(first, side);
      let valid = a === b && !!baseline, sourceCount = 2 * a;
      let incompleteSide: TableCellEdge | undefined;
      for (const member of members) {
        await checkpoint();
        const line = stroke(member.merge, member.side);
        valid &&= !!line && line.key === baseline?.key;
        if (line?.extra) sourceCount++;
        // Only a fully painted opposite side can confirm a hidden continuation.
        if (line?.hidden) {
          incompleteSide ??= member.side;
          valid &&= incompleteSide === member.side;
          sourceCount -= line.hidden;
        }
        (member.merge.blockedSides ??= new Set()).add(member.side);
      }
      if (!valid || !baseline) continue;
      const edge = { rowIndex: first.row, cellIndex: first.cellIndex, side, span: a, sourceCount, adjacent: true } as const;
      const colors = baseline.color && { edge, color: baseline.color };
      for (const member of members) {
        await checkpoint();
        (member.merge.sharedEdges ??= {})[member.side] = edge;
        if (colors) (member.merge.colorEdges ??= {})[member.side] = colors;
      }
    }
  }
}
