import type { NormalizedElement, NormalizedPresentation, NormalizedStrokeStyle, NormalizedTableElement, NormalizedTableCellStyle } from "@pptkit/core";
import { PptxImportError, type TableCellBorderWidthField } from "../types/import.js";
import type { TableScalarBinding } from "./table-scalar-bindings.js";
import { equalState } from "./state.js";

type Segment = NonNullable<TableCellBorderWidthField["segmentOf"]>;
const tableKey = (slide: string, element: string) => JSON.stringify([slide, element]);
const edgeKey = (binding: TableScalarBinding, segment: Segment) =>
  JSON.stringify([binding.slideId, binding.elementId, segment.rowIndex, segment.cellIndex, segment.side]);

function matchesRole(field: TableCellBorderWidthField, target: TableCellBorderWidthField, segment: Segment, span: number, extra: boolean) {
  const { rowIndex, cellIndex, side, index, role } = segment;
  const facing = role === "facing", shared = target.sharedEdge;
  if (target.segmentOf || target.rowIndex !== (facing ? field.rowIndex : rowIndex) ||
    target.cellIndex !== (facing ? field.cellIndex : cellIndex) || target.side !== (facing ? field.side : side) ||
    target.segmentIndex !== (role === "perimeter" ? index : undefined) || Boolean(target.mergedAnchor) !== (role === "anchor")) return false;
  return extra ? shared?.rowIndex === rowIndex && shared.cellIndex === cellIndex && shared.side === side && shared.span === span : !shared;
}

/** Only a complete set of matching neighbors can justify a newly projected anchor side.
 * Derive that side from the requested Core state, never from candidate XML. */
export async function verifyUniformSegments(
  candidate: NormalizedPresentation, original: readonly TableScalarBinding[],
  changed: ReadonlyMap<TableScalarBinding, string>, rebound: (binding: TableScalarBinding) => TableScalarBinding | undefined,
  maxSnapshotValues: number, checkpoint: () => Promise<void>,
): Promise<NormalizedPresentation> {
  const groups = new Map<string, TableScalarBinding[]>();
  for (const binding of changed.keys()) {
    await checkpoint();
    const field = binding.field;
    if (field.kind === "border-width" && field.segmentOf) groups.set(edgeKey(binding, field.segmentOf), []);
  }
  for (const binding of original) {
    await checkpoint();
    const field = binding.field;
    if (field.kind === "border-width" && field.segmentOf) groups.get(edgeKey(binding, field.segmentOf))?.push(binding);
  }

  // Keep the actual save plan's snapshot intact for stale-plan checks.
  const expected = { ...candidate, slides: structuredClone(candidate.slides) };
  const tables = new Map<string, NormalizedTableElement>();
  for (const slide of expected.slides) {
    await checkpoint();
    const stack: NormalizedElement[] = [...slide.elements];
    while (stack.length) {
      await checkpoint();
      const element = stack.pop()!;
      if (element.type === "group") for (const child of element.children) stack.push(child);
      if (element.type === "table") tables.set(tableKey(slide.id, element.id), element);
    }
  }
  const collapsed = new Set<NormalizedTableCellStyle>();
  for (const lines of groups.values()) {
    const first = lines[0];
    const segment = first?.field.kind === "border-width" && first.field.segmentOf;
    if (!first || !segment) throw new PptxImportError("save-candidate-invalid", "Missing segment sources.");
    const { rowIndex, cellIndex, side } = segment;
    const table = tables.get(tableKey(first.slideId, first.elementId));
    const anchor = table?.rows[rowIndex]?.cells[cellIndex];
    if (!table || !anchor || anchor.style.borders?.[side]) {
      throw new PptxImportError("save-candidate-invalid", "Expected an unprojected merged edge.", first.source);
    }
    const span = side === "left" || side === "right" ? anchor.rowSpan : anchor.colSpan;
    const extra = side === "right" && anchor.colSpan > 1 || side === "bottom" && anchor.rowSpan > 1;
    const roles = new Set<string>();
    let stroke: NormalizedStrokeStyle | undefined;
    for (const line of lines) {
      await checkpoint();
      const field = line.field, actual = rebound(line);
      if (field.kind !== "border-width" || !field.segmentOf || actual?.field.kind !== "border-width") {
        throw new PptxImportError("save-candidate-invalid", "Missing rebound segment width.", line.source);
      }
      const { role, index } = field.segmentOf, target = actual.field;
      const key = JSON.stringify([index, role]);
      const neighbor = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style;
      const visible = neighbor?.borders?.[field.side];
      if (index < 0 || index >= span || roles.has(key) || (role === "anchor" && (!extra || index !== 0)) ||
        actual.slideId !== line.slideId || actual.elementId !== line.elementId || actual.namespace !== line.namespace ||
        actual.source.path !== line.source.path || actual.expected !== (changed.get(line) ?? line.expected) ||
        !matchesRole(field, target, field.segmentOf, span, extra) ||
        !visible || visible.width !== actual.baseline || (stroke && !equalState(stroke, visible, maxSnapshotValues))) {
        throw new PptxImportError("save-candidate-invalid", "Uniform border differs from the requested segment sources.", line.source);
      }
      if (target.uniform) collapsed.add(role === "facing" ? neighbor : anchor.style);
      roles.add(key);
      stroke = visible;
    }
    if (!stroke || roles.size !== span * 2 + Number(extra)) {
      throw new PptxImportError("save-candidate-invalid", "Incomplete uniform border sources.", first.source);
    }
    (anchor.style.borders ??= {})[side] = stroke;
  }
  // A cell can acquire several sides in this edit. Compact it only once all
  // four requested strokes are available and independently agree.
  for (const style of collapsed) {
    await checkpoint();
    const borders = style.borders;
    if (!borders?.left || ![borders.right, borders.top, borders.bottom].every(side => equalState(borders.left, side, maxSnapshotValues))) {
      throw new PptxImportError("save-candidate-invalid", "Reimport collapsed distinct table strokes.");
    }
    style.stroke = borders.left;
    delete style.borders;
  }
  return expected;
}
