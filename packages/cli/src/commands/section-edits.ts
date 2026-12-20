import type { ImportedPresentation } from "@pptkit/pptx-parser";
import { CliError } from "./arguments.js";
import { checkAbort } from "./read-file.js";

const nameVersion = "pptkit-section-name-edits-v1";
const boundaryVersion = "pptkit-section-boundary-edits-v1";
const mergeVersion = "pptkit-section-boundary-edits-v2";
export const sectionMergeOptions = { sectionProjection: "collection-v2", sectionSaveProfile: "merge-v2" } as const;
export const sectionBoundaryOptions = { sectionProjection: "collection-v2", sectionSaveProfile: "boundaries-v1" } as const;
export const sectionNameOptions = { sectionProjection: "collection-v2", sectionNameSaveProfile: "mixed-v2" } as const;
const record = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
const name = (value: unknown): value is string | null => value === null || typeof value === "string";
const inconsistent = (kind: "name" | "boundary") => new CliError(`section-${kind}-candidates-inconsistent`, "Section source identity is missing or ambiguous.", 3);

// Join the public edit-save findings to the independent Core collection by source GUID.
function bindings(session: ImportedPresentation, kind: "name" | "boundary", signal?: AbortSignal) {
  const feature = kind === "name" ? "section.native-name" : "section.native-membership";
  const writable = new Map<string, string>();
  for (const finding of session.report.findings) {
    checkAbort(signal);
    if (finding.feature !== feature || finding.operation !== "edit-save" || finding.tier !== "editable") continue;
    const { sourceObjectId, part } = finding.source;
    if (!sourceObjectId || !part || writable.has(sourceObjectId)) throw inconsistent(kind);
    writable.set(sourceObjectId, part);
  }
  const sections = session.document.sections ?? [];
  const byId = new Map(sections.map(section => [section.id, section]));
  const bound = new Map<string, typeof sections[number]>();
  if (byId.size !== sections.length) throw inconsistent(kind);
  for (const { id, source } of session.report.sectionSources ?? []) {
    checkAbort(signal);
    const section = byId.get(id);
    if (!section) throw inconsistent(kind);
    byId.delete(id);
    const guid = source.sourceObjectId;
    if (!guid || !writable.has(guid)) continue;
    if (bound.has(guid) || writable.get(guid) !== source.part) throw inconsistent(kind);
    bound.set(guid, section);
  }
  if (byId.size || bound.size !== writable.size) throw inconsistent(kind);
  return bound;
}

export function sectionNameCandidates(session: ImportedPresentation, sourceSha256: string, signal?: AbortSignal) {
  const bound = bindings(session, "name", signal);
  const targets = Array.from(bound, ([sectionGuid, section]) => ({ sectionGuid, expected: section.name ?? null }));
  return { version: nameVersion, sourceSha256, targets, unboundCount: (session.document.sections?.length ?? 0) - targets.length };
}

function parseSectionEdits<T>(bytes: Uint8Array, sourceSha256: string, kind: "name" | "boundary", valid: (item: unknown) => item is T) {
  const version = kind === "name" ? nameVersion : boundaryVersion;
  const invalid = () => new CliError(`section-${kind}-edits-invalid`, `Expected unique section GUIDs and valid expected and replacement values in a bounded ${version} manifest.`, 3);
  let value: unknown;
  try { value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)); }
  catch { throw invalid(); }
  const merge = kind === "boundary" && record(value) && value.version === mergeVersion;
  if (!record(value) || (!merge && value.version !== version) || Object.keys(value).some(k => !["version", "sourceSha256", "edits"].includes(k)) ||
    typeof value.sourceSha256 !== "string" || !/^[0-9a-f]{64}$/.test(value.sourceSha256) ||
    !Array.isArray(value.edits) || !value.edits.length || value.edits.length > 10000) throw invalid();
  if (value.sourceSha256 !== sourceSha256) throw new CliError(`section-${kind}-edits-source-mismatch`, "Section edits do not match the captured source SHA-256.", 3);
  const edits = new Map<string, { expected: T; replacement: T | null }>();
  for (const edit of value.edits) {
    if (!record(edit) || Object.keys(edit).some(k => !["sectionGuid", "expected", "replacement"].includes(k)) ||
      typeof edit.sectionGuid !== "string" || !edit.sectionGuid || edits.has(edit.sectionGuid) || !valid(edit.expected) || (!valid(edit.replacement) && !(merge && edit.replacement === null))) throw invalid();
    edits.set(edit.sectionGuid, { expected: edit.expected, replacement: edit.replacement });
  }
  return { edits, merge };
}

export function parseSectionNameEdits(bytes: Uint8Array, sourceSha256: string) {
  return parseSectionEdits(bytes, sourceSha256, "name", name).edits;
}

export function applySectionNameEdits(session: ImportedPresentation, edits: ReturnType<typeof parseSectionNameEdits>, signal?: AbortSignal) {
  const bound = bindings(session, "name", signal), replacements = new Map<string, string | null>();
  for (const [guid, edit] of edits) {
    checkAbort(signal);
    const target = bound.get(guid);
    if (!target) throw new CliError("section-name-edits-target-unbound", "Section has no writable source name.", 3);
    if (edit.expected !== (target.name ?? null)) throw new CliError("section-name-edits-baseline-mismatch", "Expected section name differs from the imported baseline.", 3);
    replacements.set(target.id, edit.replacement);
  }
  if (!session.document.setSections) throw new CliError("save-unsupported", "The imported document cannot update sections.", 3);
  session.document.setSections((session.document.sections ?? []).map(section => {
    checkAbort(signal);
    const replacement = replacements.get(section.id);
    if (replacement === undefined) return section;
    const { id, slideIds } = section;
    return { id, slideIds, ...(replacement === null ? {} : { name: replacement }) };
  }));
}

const slideId = (id: unknown): id is number => typeof id === "number" && Number.isInteger(id) && id >= 256 && id <= 2147483647;

export function parseSectionBoundaryEdits(bytes: Uint8Array, sourceSha256: string) {
  return parseSectionEdits(bytes, sourceSha256, "boundary", (ids): ids is number[] => Array.isArray(ids) && ids.every(slideId));
}

// Use public identities, never parse a Core ID or infer ownership from section names.
function boundaryTargets(session: ImportedPresentation, signal?: AbortSignal) {
  const bound = bindings(session, "boundary", signal), sections = session.document.sections ?? [];
  if (!bound.size) return [];
  if (bound.size !== sections.length) throw inconsistent("boundary");
  const sources = new Map<string, number>(), seen = new Set<number>();
  for (const identity of session.report.identities) {
    checkAbort(signal);
    if (identity.kind !== "slide") continue;
    const id = Number(identity.source.sourceObjectId);
    if (!slideId(id) || String(id) !== identity.source.sourceObjectId || sources.has(identity.id) || seen.has(id)) throw inconsistent("boundary");
    sources.set(identity.id, id);
    seen.add(id);
  }
  let position = 0;
  const slides = session.document.slides;
  const targets = Array.from(bound, ([sectionGuid, section], index) => {
    if (section.id !== sections[index]?.id) throw inconsistent("boundary");
    const expected = section.slideIds.map(id => {
      checkAbort(signal);
      const numeric = sources.get(id);
      if (numeric === undefined || slides[position++]?.id !== id) throw inconsistent("boundary");
      return numeric;
    });
    return { sectionGuid, expected };
  });
  if (position !== slides.length || position !== sources.size) throw inconsistent("boundary");
  return targets;
}

function removableGuids(session: ImportedPresentation) {
  return new Set(session.report.findings.flatMap(f => f.feature === "section.native-removal" &&
    f.operation === "edit-save" && f.tier === "editable" && f.source.sourceObjectId ? [f.source.sourceObjectId] : []));
}

export function sectionBoundaryCandidates(session: ImportedPresentation, sourceSha256: string, signal?: AbortSignal, merge = false) {
  const targets = boundaryTargets(session, signal);
  const removable = merge ? removableGuids(session) : undefined;
  return { version: merge ? mergeVersion : boundaryVersion, sourceSha256, targets,
    ...(removable ? { removableSectionGuids: targets.flatMap(t => removable.has(t.sectionGuid) ? [t.sectionGuid] : []) } : {}),
    unboundCount: (session.document.sections?.length ?? 0) - targets.length };
}

export function applySectionBoundaryEdits(session: ImportedPresentation, { edits, merge }: ReturnType<typeof parseSectionBoundaryEdits>,
  signal?: AbortSignal, names?: ReturnType<typeof parseSectionNameEdits>) {
  const removable = merge ? removableGuids(session) : undefined;
  const targets = boundaryTargets(session, signal);
  const byGuid = new Map(targets.map(target => [target.sectionGuid, target.expected]));
  for (const [guid, edit] of edits) {
    checkAbort(signal);
    const original = byGuid.get(guid);
    if (!original) throw new CliError("section-boundary-edits-target-unbound", "Section has no writable source membership.", 3);
    if (edit.replacement === null && (!removable?.has(guid) || names?.has(guid)))
      throw new CliError("section-boundary-edits-removal", "Only a removable section without a simultaneous rename can be removed.", 3);
    if (original.length !== edit.expected.length || original.some((id, i) => edit.expected[i] !== id))
      throw new CliError("section-boundary-edits-baseline-mismatch", "Expected slide IDs differ from the original section.", 3);
  }
  const order = targets.flatMap(target => target.expected), slides = session.document.slides;
  const invalid = () => new CliError("section-boundary-edits-order", "Keep every source slide exactly once in its original order across all sections.", 3);
  let position = 0;
  const sections = (session.document.sections ?? []).flatMap((section, i) => {
    const target = targets[i]!;
    const replacement = edits.get(target.sectionGuid)?.replacement;
    if (replacement === null) return [];
    const slideIds = (replacement ?? target.expected).map(id => {
      checkAbort(signal);
      if (order[position] !== id) throw invalid();
      return slides[position++]!.id;
    });
    return { ...section, slideIds };
  });
  if (!sections.length) throw new CliError("section-boundary-edits-removal", "Keep at least one source section.", 3);
  if (position !== order.length) throw invalid();
  if (!session.document.setSections) throw new CliError("save-unsupported", "The imported document cannot update sections.", 3);
  session.document.setSections(sections);
}
