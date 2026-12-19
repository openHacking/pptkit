import type { PresentationElement, PresentationElementInput, PresentationSlide, TableCellStyleInput, TableElementInput } from "@pptkit/core";
import type { ImportedPresentation, TableCellBorderColorField, TableCellEdgeColorField, TableCellBorderWidthField, TableCellFillField, TableCellTextLayoutField, TableScalarField } from "@pptkit/pptx-parser";
import { CliError } from "./arguments.js";
import { checkAbort } from "./read-file.js";

const versions = { v1: "pptkit-table-edits-v1", v2: "pptkit-table-edits-v2", v3: "pptkit-table-edits-v3", v4: "pptkit-table-edits-v4", v5: "pptkit-table-edits-v5", v6: "pptkit-table-edits-v6", v7: "pptkit-table-edits-v7", v8: "pptkit-table-edits-v8", v9: "pptkit-table-edits-v9" } as const;
type Version = keyof typeof versions;
const hasPerimeters = (version: Version) => version === "v8" || version === "v9";
const hasEdgeColors = (version: Version) => version === "v7" || hasPerimeters(version);
const hasColors = (version: Version) => version === "v6" || hasEdgeColors(version);
const hasSegments = (version: Version) => version === "v5" || hasColors(version);
const hasSharedWidths = (version: Version) => version === "v4" || hasSegments(version);
const hasWidths = (version: Version) => version === "v3" || hasSharedWidths(version);
export const tableSaveOptions = (version: Version) => ({
  editSaveProfile: "text-runs-v3",
  tableCellMarginSaveProfile: "direct-v1",
  tableGridSizeSaveProfile: "exact-v1",
  ...(version !== "v1" ? { tableCellTextLayoutSaveProfile: "direct-v1", tableCellFillSaveProfile: "solid-rgb-v1" } as const : {}),
  ...(hasColors(version) ? { tableCellBorderColorSaveProfile:
    hasPerimeters(version) ? "perimeter-rgb-v3" : version === "v7" ? "edges-rgb-v2" : "segments-rgb-v1" } as const : {}),
  ...(hasSegments(version) ? { tableCellBorderWidthSaveProfile: version === "v9" ? "adjacent-v5" : "segments-v4" } as const :
    version === "v4" ? { tableCellBorderWidthSaveProfile: "shared-v3" } as const :
    version === "v3" ? { tableCellBorderWidthSaveProfile: "merged-v2" } as const : {}),
} as const);
type BorderField = Pick<TableCellBorderWidthField, "kind" | "rowIndex" | "cellIndex"> & { side: TableCellBorderWidthField["side"] | "all" };
type SharedField = { kind: "shared-border-width" } & Pick<NonNullable<TableCellBorderWidthField["sharedEdge"]>, "rowIndex" | "cellIndex" | "side">;
type SegmentField = { kind: "segment-border-width" } & Omit<NonNullable<TableCellBorderWidthField["segmentOf"]>, "role">;
type ColorField = { kind: "segment-border-color" } & Omit<TableCellBorderColorField["segmentOf"], "role">;
type EdgeField = { kind: "edge-border-color" } & Omit<BorderField, "kind">;
type Member = BorderField | TableCellBorderColorField | TableCellEdgeColorField;
type Field = EdgeField | ColorField | SegmentField | SharedField | BorderField | TableScalarField | TableCellTextLayoutField | TableCellFillField;
type Target = { slideId: string; elementId: string; field: Field; expected: string | number };
type Edit = Target & { replacement: string | number };
const alignments = ["top", "middle", "bottom"] as const satisfies readonly NonNullable<TableCellStyleInput["verticalAlign"]>[];
const directions = ["horizontal", "rotate90", "rotate270", "eastAsianVertical", "mongolianVertical", "stackedVertical", "stackedVerticalRtl"] as const satisfies readonly NonNullable<TableCellStyleInput["textDirection"]>[];
const record = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
const index = (value: unknown): value is number => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && !Object.is(value, -0);
const ownerKey = (slideId: string, id: string) => JSON.stringify([slideId, id]);
const numericField = (field: Field): field is TableScalarField | BorderField | SharedField | SegmentField => field.kind === "segment-border-width" || field.kind === "shared-border-width" || field.kind === "border-width" || field.kind === "margin" || field.kind === "size";
function targetKey({ slideId, elementId, field }: Target): string {
  if (field.kind === "segment-border-width" || field.kind === "segment-border-color") return JSON.stringify([slideId, elementId, field.kind, field.rowIndex, field.cellIndex, field.side, field.index]);
  if (field.kind === "size") return JSON.stringify([slideId, elementId, field.kind, field.axis, field.index]);
  return JSON.stringify([slideId, elementId, field.kind, field.rowIndex, field.cellIndex, "side" in field ? field.side : field.property]);
}
const invalid = (message: string): never => { throw new CliError("table-edits-invalid", message, 3); };

function parseField(value: unknown, version: Version): Field {
  if (record(value)) {
    const { kind, rowIndex, cellIndex, side, axis, index: track, property } = value;
    if ((hasSegments(version) && kind === "segment-border-width" || hasColors(version) && kind === "segment-border-color") &&
      index(rowIndex) && index(cellIndex) && index(track) &&
      (side === "left" || side === "right" || side === "top" || side === "bottom") && Object.keys(value).length === 5) {
      return { kind, rowIndex, cellIndex, side, index: track };
    }
    if (Object.keys(value).every(key => ["kind", "rowIndex", "cellIndex", "side"].includes(key)) &&
      index(rowIndex) && index(cellIndex)) {
      if (hasEdgeColors(version) && kind === "edge-border-color" && (hasPerimeters(version) && side === "all" || side === "left" || side === "right" || side === "top" || side === "bottom")) return { kind, rowIndex, cellIndex, side };
      if (hasSharedWidths(version) && kind === "shared-border-width" && (side === "bottom" || side === "right")) return { kind, rowIndex, cellIndex, side };
      if (kind === "margin" || hasWidths(version) && kind === "border-width") {
        if (kind === "border-width" && side === "all") return { kind, rowIndex, cellIndex, side };
        if (side === "left" || side === "right" || side === "top" || side === "bottom") return { kind, rowIndex, cellIndex, side };
      }
    }
    if (kind === "size" && Object.keys(value).every(key => ["kind", "axis", "index"].includes(key)) &&
      (axis === "width" || axis === "height") && (track === undefined || index(track))) {
      return { kind, axis, ...(track === undefined ? {} : { index: track }) };
    }
    if (version !== "v1" && index(rowIndex) && index(cellIndex) && Object.keys(value).every(key => ["kind", "rowIndex", "cellIndex", "property"].includes(key))) {
      if (kind === "text-layout" && (property === "verticalAlign" || property === "textDirection")) return { kind, rowIndex, cellIndex, property };
      if (kind === "fill" && (property === "color" || property === "opacity")) return { kind, rowIndex, cellIndex, property };
    }
  }
  return invalid("Table edits require a field supported by the manifest version.");
}

function readValue(field: Field, value: unknown): string | number {
  if (numericField(field)) {
    const [min, max] = field.kind === "segment-border-width" || field.kind === "shared-border-width" ? [1, 20116800] : field.kind === "border-width" ? [0, 20116800] : field.kind === "margin" ? [0, 2147483647] : [1, 27273042316900];
    if (index(value) && value >= min && value <= max) return value;
    return invalid("Table values must be integer EMUs within the range for the selected field.");
  }
  if (field.kind === "text-layout") {
    const supported = field.property === "verticalAlign" ? alignments : directions;
    const result = supported.find(item => item === value);
    if (result !== undefined) return result;
  } else if (field.kind === "segment-border-color" || field.kind === "edge-border-color" || field.property === "color") {
    if (typeof value === "string" && /^[0-9A-F]{6}$/.test(value)) return value;
  } else if (typeof value === "number" && Number.isFinite(value) && !Object.is(value, -0) && value >= 0 && value <= 1) {
    return value;
  }
  return invalid("Table style values must match the selected layout, fill or border property.");
}

export function parseTableEdits(bytes: Uint8Array, sourceSha256: string): { version: Version; edits: Edit[] } {
  let value: unknown;
  try { value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)); }
  catch { return invalid("Table edits must be valid UTF-8 JSON."); }
  const version = record(value) && (Object.keys(versions) as Version[]).find(key => versions[key] === value.version);
  if (!record(value) || !version || Object.keys(value).some(key => !["version", "sourceSha256", "edits"].includes(key)) ||
    typeof value.sourceSha256 !== "string" || !/^[a-f0-9]{64}$/.test(value.sourceSha256) ||
    !Array.isArray(value.edits) || !value.edits.length || value.edits.length > 10000) {
    return invalid("Expected a bounded pptkit-table-edits-v1, v2, v3, v4, v5, v6, v7, v8 or v9 manifest.");
  }
  if (value.sourceSha256 !== sourceSha256) throw new CliError("table-edits-source-mismatch", "Table edits do not match the captured source SHA-256.", 3);
  const edits = value.edits.map((edit: unknown) => {
    if (!record(edit) || typeof edit.slideId !== "string" || !edit.slideId || typeof edit.elementId !== "string" || !edit.elementId) {
      return invalid("Table edits need a slide and drawing identity.");
    }
    const field = parseField(edit.field, version);
    const [before, after] = numericField(field) ? ["expectedEmu", "replacementEmu"] as const : ["expected", "replacement"] as const;
    if (Object.keys(edit).some(key => !["slideId", "elementId", "field", before, after].includes(key))) return invalid("Unexpected property in a table edit.");
    return { slideId: edit.slideId, elementId: edit.elementId, field, expected: readValue(field, edit[before]), replacement: readValue(field, edit[after]) };
  });
  return { version, edits };
}

function boundTargets(session: ImportedPresentation, version: Version, signal?: AbortSignal) {
  const targets = new Map<string, Target & { members?: Member[] }>();
  const add = (target: Target, members?: Member[]) => {
    checkAbort(signal);
    const key = targetKey(target);
    if (targets.has(key)) throw new CliError("table-candidates-inconsistent", "Table target identity is ambiguous.", 3);
    targets.set(key, members ? { ...target, members } : target);
  };
  for (const { slideId, elementId, field, expectedEmu } of session.report.tableScalarSources ?? []) add({ slideId, elementId, field, expected: expectedEmu });
  if (version !== "v1") {
    for (const { slideId, elementId, field, expected } of session.report.tableCellTextLayoutSources ?? []) add({ slideId, elementId, field, expected });
    for (const { slideId, elementId, field, expected } of session.report.tableCellFillSources ?? []) add({ slideId, elementId, field, expected });
  }
  const addShared = (target: Target, member: Member) => {
    const previous = targets.get(targetKey(target));
    if (!previous) return add(target, [member]);
    if (!previous.members || previous.expected !== target.expected) throw new CliError("table-candidates-inconsistent", "Shared table owners disagree on their baseline.", 3);
    previous.members.push(member);
  };
  if (hasEdgeColors(version)) {
    for (const { slideId, elementId, field, expected } of session.report.tableCellEdgeColorSources ?? []) {
      checkAbort(signal);
      if (field.role === "perimeter") continue;
      const { rowIndex, cellIndex, side } = field.edge;
      addShared({ slideId, elementId, expected, field: { kind: "edge-border-color", rowIndex, cellIndex, side: field.uniformPerimeter ? "all" : side } }, field);
    }
  }
  if (hasColors(version)) {
    for (const { slideId, elementId, field, expected } of session.report.tableCellBorderColorSources ?? []) {
      checkAbort(signal);
      const { role, ...segment } = field.segmentOf;
      if (role === "facing") add({ slideId, elementId, expected, field: { kind: "segment-border-color", ...segment } }, [field]);
    }
  }
  if (hasWidths(version)) {
    // Segment widths can disagree with the displayed anchor. Only Core owners
    // contribute to the shared target's baseline and receive staged edits.
    for (const { slideId, elementId, field, expectedEmu } of session.report.tableCellBorderWidthSources ?? []) {
      checkAbort(signal);
      const { kind, rowIndex, cellIndex, uniform, side } = field;
      if (field.segmentOf) {
        const { role, ...segment } = field.segmentOf;
        if (role === "facing") add({ slideId, elementId, expected: expectedEmu,
          field: { kind: "segment-border-width", ...segment } }, [{ kind, rowIndex, cellIndex, side }]);
        continue;
      }
      if (field.sharedEdge) {
        const edge = field.sharedEdge;
        // Each adjacent merged cell owns its first slot. Extra anchor
        // declarations and subsequent slots follow that same Core path.
        if (edge.adjacent ? field.mergedAnchor || (field.segmentIndex ?? 0) !== 0 : field.segmentIndex !== undefined) continue;
        const target: Target = { slideId, elementId, expected: expectedEmu,
          field: { kind: "shared-border-width", rowIndex: edge.rowIndex, cellIndex: edge.cellIndex, side: edge.side } };
        addShared(target, { kind, rowIndex, cellIndex, side });
        continue;
      }
      const target: Target = { slideId, elementId, field: { kind, rowIndex, cellIndex, side: uniform ? "all" : side }, expected: expectedEmu };
      const previous = targets.get(targetKey(target));
      if (!previous) add(target);
      else if (previous.expected !== expectedEmu) throw new CliError("table-candidates-inconsistent", "Table border sources disagree on their width.", 3);
    }
  }
  return targets;
}
export function tableCandidates(session: ImportedPresentation, sourceSha256: string, version: Version, signal?: AbortSignal) {
  const targets = [...boundTargets(session, version, signal).values()].map(({ slideId, elementId, field, expected }) =>
    ({ slideId, elementId, field, ...(numericField(field) ? { expectedEmu: expected } : { expected }) }));
  return { version: versions[version], sourceSha256, targets };
}

const checkBaseline = (value: unknown, expected: string | number) => {
  if (!Object.is(value, expected)) throw new CliError("table-edits-baseline-mismatch", "Expected table value does not match the imported baseline.", 3);
};

function replaceStyle(table: TableElementInput, field: TableCellTextLayoutField | TableCellFillField, expected: string | number, replacement: string | number): void {
  const style = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style;
  if (!style) throw new CliError("table-edits-target-unbound", "Table cell style is unavailable.", 3);
  if (field.kind === "text-layout") {
    checkBaseline(style[field.property], expected);
    if (field.property === "verticalAlign") {
      style.verticalAlign = alignments.find(item => item === replacement) ?? invalid("Invalid vertical alignment.");
    } else {
      style.textDirection = directions.find(item => item === replacement) ?? invalid("Invalid text direction.");
    }
    return;
  }
  if (style.fill?.type !== "solid") throw new CliError("table-edits-target-unbound", "Table solid fill is unavailable.", 3);
  const original = field.property === "opacity" ? style.fill.opacity ?? 1 : style.fill.color;
  checkBaseline(original, expected);
  if (field.property === "color" && typeof replacement === "string") style.fill.color = replacement;
  else if (field.property === "opacity" && typeof replacement === "number") style.fill.opacity = replacement;
  else invalid("Table style values must match the selected fill property.");
}

function replaceValue(table: TableElementInput, field: Exclude<Field, SharedField | SegmentField | ColorField | EdgeField> | Member, expected: string | number, replacement: string | number): void {
  if (field.kind === "border-color" || field.kind === "edge-color") {
    const style = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style;
    const uniform = field.kind === "edge-color" && field.uniformPerimeter && field.role === "merged";
    const paint = (uniform ? style?.stroke : style?.borders?.[field.side])?.paint;
    if (paint?.type !== "solid" || typeof replacement !== "string") throw new CliError("table-edits-target-unbound", "Border paint is unavailable.", 3);
    checkBaseline(paint.color, expected);
    paint.color = replacement;
    return;
  }
  if (!numericField(field)) return replaceStyle(table, field, expected, replacement);
  const before = Number(expected) / 12700, after = Number(replacement) / 12700;
  if (field.kind === "border-width") {
    const style = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style;
    const stroke = field.side === "all" ? style?.stroke : style?.borders?.[field.side];
    if (!stroke) throw new CliError("table-edits-target-unbound", "Table border is unavailable.", 3);
    checkBaseline(stroke.width, before); stroke.width = after;
  } else if (field.kind === "margin") {
    const margin = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style?.margin;
    if (!margin || typeof margin !== "object") throw new CliError("table-edits-target-unbound", "Table margin object is unavailable.", 3);
    checkBaseline(margin[field.side], before); margin[field.side] = after;
  } else if (field.index === undefined) {
    if (!table.box) throw new CliError("table-edits-target-unbound", "Table frame is unavailable.", 3);
    checkBaseline(table.box[field.axis], before); table.box[field.axis] = after;
  } else if (field.axis === "width") {
    checkBaseline(table.columns[field.index], before); table.columns[field.index] = after;
  } else {
    const row = table.rows[field.index];
    if (!row) throw new CliError("table-edits-target-unbound", "Table row is unavailable.", 3);
    checkBaseline(row.height, before); row.height = after;
  }
}

export function applyTableEdits(session: ImportedPresentation, { version, edits }: ReturnType<typeof parseTableEdits>, signal?: AbortSignal) {
  const bound = boundTargets(session, version, signal), seen = new Set<string>();
  const owners = new Map<string, { slide: PresentationSlide; root: PresentationElement; indices: number[] } | null>();
  for (const slide of session.document.slides) for (const root of slide.elements) {
    const pending = [{ element: root, indices: [] as number[] }];
    while (pending.length) {
      checkAbort(signal);
      const { element, indices } = pending.pop()!;
      if (element.type === "table") {
        const key = ownerKey(slide.id, element.id);
        owners.set(key, owners.has(key) ? null : { slide, root, indices });
      } else if (element.type === "group") {
        for (const [index, child] of element.children.entries()) pending.push({ element: child, indices: [...indices, index] });
      }
    }
  }
  const staged = new Map<string, { slide: PresentationSlide; root: PresentationElementInput; id: string }>();
  for (const edit of edits) {
    checkAbort(signal);
    const key = targetKey(edit), target = bound.get(key), owner = owners.get(ownerKey(edit.slideId, edit.elementId));
    if (seen.has(key)) invalid("Duplicate table target in manifest.");
    seen.add(key);
    if (!target || !owner) throw new CliError("table-edits-target-unbound", "Table target is missing, ambiguous or not source-bound.", 3);
    checkBaseline(target.expected, edit.expected);
    const rootKey = ownerKey(edit.slideId, owner.root.id);
    let entry = staged.get(rootKey);
    if (!entry) {
      entry = { slide: owner.slide, id: owner.root.id, root: structuredClone(owner.root) as PresentationElementInput };
      staged.set(rootKey, entry);
    }
    let table = entry.root;
    for (const i of owner.indices) {
      if (table.type !== "group" || !table.children[i]) throw new CliError("table-edits-target-unbound", "Imported table ancestry is inconsistent.", 3);
      table = table.children[i]!;
    }
    if (table.type !== "table" || table.id !== edit.elementId) throw new CliError("table-edits-target-unbound", "Imported table ancestry is inconsistent.", 3);
    if (edit.field.kind === "shared-border-width" || edit.field.kind === "segment-border-width" || edit.field.kind === "segment-border-color" || edit.field.kind === "edge-border-color") {
      if (!target.members) throw new CliError("table-candidates-inconsistent", "Missing shared table owners.", 3);
      for (const member of target.members) {
        checkAbort(signal);
        replaceValue(table, member, edit.expected, edit.replacement);
      }
    } else replaceValue(table, edit.field, edit.expected, edit.replacement);
  }
  for (const { slide, id, root } of staged.values()) {
    checkAbort(signal);
    slide.replaceElement(id, root);
  }
}
