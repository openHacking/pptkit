import type { PresentationElement, PresentationElementInput, PresentationSlide, TableElementInput } from "@pptkit/core";
import type { ImportedPresentation, TableScalarField } from "@pptkit/pptx-parser";
import { CliError } from "./arguments.js";
import { checkAbort } from "./read-file.js";

const version = "pptkit-table-edits-v1";
export const tableSaveOptions = {
  editSaveProfile: "text-runs-v3",
  tableCellMarginSaveProfile: "direct-v1",
  tableGridSizeSaveProfile: "exact-v1",
} as const;
type Target = { slideId: string; elementId: string; field: TableScalarField; expectedEmu: number };
type Edit = Target & { replacementEmu: number };
const record = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
const index = (value: unknown): value is number => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && !Object.is(value, -0);
const ownerKey = (slideId: string, id: string) => JSON.stringify([slideId, id]);
const targetKey = (item: Target) => JSON.stringify([item.slideId, item.elementId, item.field]);
const invalid = (message: string): never => { throw new CliError("table-edits-invalid", message, 3); };

function parseField(value: unknown): TableScalarField {
  if (record(value)) {
    const { kind, rowIndex, cellIndex, side, axis, index: track } = value;
    if (kind === "margin" && Object.keys(value).every(key => ["kind", "rowIndex", "cellIndex", "side"].includes(key)) &&
      index(rowIndex) && index(cellIndex) && (side === "left" || side === "right" || side === "top" || side === "bottom")) {
      return { kind, rowIndex, cellIndex, side };
    }
    if (kind === "size" && Object.keys(value).every(key => ["kind", "axis", "index"].includes(key)) &&
      (axis === "width" || axis === "height") && (track === undefined || index(track))) {
      return { kind, axis, ...(track === undefined ? {} : { index: track }) };
    }
  }
  return invalid("Table edits require a valid margin side, track size or frame dimension.");
}

export function parseTableEdits(bytes: Uint8Array, sourceSha256: string): Edit[] {
  let value: unknown;
  try { value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)); }
  catch { return invalid("Table edits must be valid UTF-8 JSON."); }
  if (!record(value) || value.version !== version || Object.keys(value).some(key => !["version", "sourceSha256", "edits"].includes(key)) ||
    typeof value.sourceSha256 !== "string" || !/^[a-f0-9]{64}$/.test(value.sourceSha256) ||
    !Array.isArray(value.edits) || !value.edits.length || value.edits.length > 10000) {
    return invalid("Expected a bounded pptkit-table-edits-v1 manifest.");
  }
  if (value.sourceSha256 !== sourceSha256) throw new CliError("table-edits-source-mismatch", "Table edits do not match the captured source SHA-256.", 3);
  return value.edits.map((edit: unknown) => {
    if (!record(edit) || Object.keys(edit).some(key => !["slideId", "elementId", "field", "expectedEmu", "replacementEmu"].includes(key)) ||
      typeof edit.slideId !== "string" || !edit.slideId || typeof edit.elementId !== "string" || !edit.elementId) {
      return invalid("Table edits need a slide and drawing identity.");
    }
    const field = parseField(edit.field), { expectedEmu, replacementEmu } = edit;
    const [min, max] = field.kind === "margin" ? [0, 2147483647] : [1, 27273042316900];
    if (!index(expectedEmu) || !index(replacementEmu) || expectedEmu < min || expectedEmu > max || replacementEmu < min || replacementEmu > max) {
      return invalid("Table values must be integer EMUs within the range for the selected field.");
    }
    return { slideId: edit.slideId, elementId: edit.elementId, field, expectedEmu, replacementEmu };
  });
}

function boundTargets(session: ImportedPresentation, signal?: AbortSignal) {
  const targets = new Map<string, Target>();
  for (const { slideId, elementId, field, expectedEmu } of session.report.tableScalarSources ?? []) {
    checkAbort(signal);
    const target = { slideId, elementId, field, expectedEmu }, key = targetKey(target);
    if (targets.has(key)) throw new CliError("table-candidates-inconsistent", "Table target identity is ambiguous.", 3);
    targets.set(key, target);
  }
  return targets;
}
export function tableCandidates(session: ImportedPresentation, sourceSha256: string, signal?: AbortSignal) {
  return { version, sourceSha256, targets: [...boundTargets(session, signal).values()] };
}

function replaceValue(table: TableElementInput, { field, expectedEmu, replacementEmu }: Edit): void {
  const before = expectedEmu / 12700, after = replacementEmu / 12700;
  const check = (value: number | undefined) => {
    if (value !== before) throw new CliError("table-edits-baseline-mismatch", "Expected table value does not match the imported baseline.", 3);
  };
  if (field.kind === "margin") {
    const margin = table.rows[field.rowIndex]?.cells[field.cellIndex]?.style?.margin;
    if (!margin || typeof margin !== "object") throw new CliError("table-edits-target-unbound", "Table margin object is unavailable.", 3);
    check(margin[field.side]); margin[field.side] = after;
  } else if (field.index === undefined) {
    if (!table.box) throw new CliError("table-edits-target-unbound", "Table frame is unavailable.", 3);
    check(table.box[field.axis]); table.box[field.axis] = after;
  } else if (field.axis === "width") {
    check(table.columns[field.index]); table.columns[field.index] = after;
  } else {
    const row = table.rows[field.index];
    if (!row) throw new CliError("table-edits-target-unbound", "Table row is unavailable.", 3);
    check(row.height); row.height = after;
  }
}

export function applyTableEdits(session: ImportedPresentation, edits: readonly Edit[], signal?: AbortSignal) {
  const bound = boundTargets(session, signal), seen = new Set<string>();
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
    if (target.expectedEmu !== edit.expectedEmu) throw new CliError("table-edits-baseline-mismatch", "Expected table value does not match the imported baseline.", 3);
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
    replaceValue(table, edit);
  }
  for (const { slide, id, root } of staged.values()) {
    checkAbort(signal);
    slide.replaceElement(id, root);
  }
}
