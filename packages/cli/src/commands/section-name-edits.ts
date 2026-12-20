import type { ImportedPresentation } from "@pptkit/pptx-parser";
import { CliError } from "./arguments.js";
import { checkAbort } from "./read-file.js";

const version = "pptkit-section-name-edits-v1";
export const sectionNameOptions = { sectionProjection: "collection-v2", sectionNameSaveProfile: "attribute-v1" } as const;
const record = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
const name = (value: unknown): value is string | null => value === null || typeof value === "string";
const inconsistent = () => new CliError("section-name-candidates-inconsistent", "Section source identity is missing or ambiguous.", 3);

// Join the public edit-save findings to the independent Core collection by source GUID.
function bindings(session: ImportedPresentation, signal?: AbortSignal) {
  const writable = new Map<string, string>();
  for (const finding of session.report.findings) {
    checkAbort(signal);
    if (finding.feature !== "section.native-name" || finding.operation !== "edit-save" || finding.tier !== "editable") continue;
    const { sourceObjectId, part } = finding.source;
    if (!sourceObjectId || !part || writable.has(sourceObjectId)) throw inconsistent();
    writable.set(sourceObjectId, part);
  }
  const sections = session.document.sections ?? [];
  const byId = new Map(sections.map(section => [section.id, section]));
  const bound = new Map<string, { id: string; expected: string | null }>();
  if (byId.size !== sections.length) throw inconsistent();
  for (const { id, source } of session.report.sectionSources ?? []) {
    checkAbort(signal);
    const section = byId.get(id);
    if (!section) throw inconsistent();
    byId.delete(id);
    const guid = source.sourceObjectId;
    if (!guid || !writable.has(guid)) continue;
    if (bound.has(guid) || writable.get(guid) !== source.part) throw inconsistent();
    bound.set(guid, { id, expected: section.name ?? null });
  }
  if (byId.size || bound.size !== writable.size) throw inconsistent();
  return bound;
}

export function sectionNameCandidates(session: ImportedPresentation, sourceSha256: string, signal?: AbortSignal) {
  const bound = bindings(session, signal);
  const targets = Array.from(bound, ([sectionGuid, { expected }]) => ({ sectionGuid, expected }));
  return { version, sourceSha256, targets, unboundCount: (session.document.sections?.length ?? 0) - targets.length };
}

export function parseSectionNameEdits(bytes: Uint8Array, sourceSha256: string) {
  const invalid = () => new CliError("section-name-edits-invalid", "Expected unique section GUIDs and string or null names in a bounded pptkit-section-name-edits-v1 manifest.", 3);
  let value: unknown;
  try { value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)); }
  catch { throw invalid(); }
  if (!record(value) || value.version !== version || Object.keys(value).some(k => !["version", "sourceSha256", "edits"].includes(k)) ||
    typeof value.sourceSha256 !== "string" || !/^[0-9a-f]{64}$/.test(value.sourceSha256) ||
    !Array.isArray(value.edits) || !value.edits.length || value.edits.length > 10000) throw invalid();
  if (value.sourceSha256 !== sourceSha256) throw new CliError("section-name-edits-source-mismatch", "Section names do not match the captured source SHA-256.", 3);
  const edits = new Map<string, { expected: string | null; replacement: string | null }>();
  for (const edit of value.edits) {
    if (!record(edit) || Object.keys(edit).some(k => !["sectionGuid", "expected", "replacement"].includes(k)) ||
      typeof edit.sectionGuid !== "string" || !edit.sectionGuid || edits.has(edit.sectionGuid) || !name(edit.expected) || !name(edit.replacement)) throw invalid();
    edits.set(edit.sectionGuid, { expected: edit.expected, replacement: edit.replacement });
  }
  return edits;
}

export function applySectionNameEdits(session: ImportedPresentation, edits: ReturnType<typeof parseSectionNameEdits>, signal?: AbortSignal) {
  const bound = bindings(session, signal), replacements = new Map<string, string | null>();
  for (const [guid, edit] of edits) {
    checkAbort(signal);
    const target = bound.get(guid);
    if (!target) throw new CliError("section-name-edits-target-unbound", "Section has no writable source name.", 3);
    if (edit.expected !== target.expected) throw new CliError("section-name-edits-baseline-mismatch", "Expected section name differs from the imported baseline.", 3);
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
