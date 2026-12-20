import type { ImportedCoreMetadataSource, ImportedPresentation } from "@pptkit/pptx-parser";
import type { PresentationMetadataInput } from "@pptkit/core";
import { CliError } from "./arguments.js";
import { metadataProfiles, type MetadataProfile } from "./metadata-profiles.js";
import { checkAbort } from "./read-file.js";

type Field = ImportedCoreMetadataSource["field"];
type ExplicitInsertion = "title" | "author" | "language" | "subject" | "description" | "revision";
type ExplicitRemoval = "title" | "author" | "language" | "revision";

// First manifest version that accepts a replacement, insertion or removal.
// The Parser independently determines whether the actual source is eligible.
const rules = {
  title: [1, 5, 17], author: [1, 5, 17], language: [1, 5, 17],
  subject: [1, 5, 13], description: [1, 5, 13],
  revision: [2, 9, 16], keywords: [3, 10, 15], company: [4, 11, 13],
  createdAt: [6, 7, 14], modifiedAt: [6, 7, 14],
  category: [18, 18, 18], contentStatus: [18, 18, 18], identifier: [18, 18, 18],
  lastModifiedBy: [18, 18, 18], version: [18, 18, 18], lastPrintedAt: [18, 18, 18],
  manager: [19, 19, 19], templateName: [19, 19, 19],
} as const satisfies Record<Field, readonly [replace: number, insert: number, remove: number]>;

const record = (value: unknown): value is Record<string, unknown> => typeof value === "object" && value !== null && !Array.isArray(value);
function isField(value: unknown, level: number): value is Field {
  return typeof value === "string" && Object.hasOwn(rules, value) && rules[value as Field][0] <= level;
}
function validValue(field: Field, value: unknown): value is string | number {
  if (field === "revision") return typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && !Object.is(value, -0);
  if (typeof value !== "string") return false;
  if (field === "createdAt" || field === "modifiedAt" || field === "lastPrintedAt") {
    return /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/.test(value) && Number.isFinite(Date.parse(value)) && new Date(value).toISOString() === value;
  }
  return true;
}
function currentValue(session: ImportedPresentation, field: Field) {
  const metadata = session.document.metadata;
  return field === "keywords" ? metadata.keywords?.length === 1 ? metadata.keywords[0] : undefined : metadata[field];
}
function sources(session: ImportedPresentation, level: number, signal?: AbortSignal) {
  const result = new Map<Field, ImportedCoreMetadataSource>();
  for (const binding of session.report.coreMetadataSources ?? []) {
    checkAbort(signal);
    if (!isField(binding.field, level) || result.has(binding.field)) throw new CliError("metadata-candidates-inconsistent", "Core metadata field identity is ambiguous or unknown.", 3);
    result.set(binding.field, binding);
  }
  return result;
}

export function metadataCandidates(session: ImportedPresentation, sourceSha256: string, signal?: AbortSignal, profile: MetadataProfile = metadataProfiles[0]!) {
  const { level, version } = profile;
  const bindings = sources(session, level, signal);
  const targets: { field: Field; segmentIndex?: number; expected: string | number | null }[] = [];
  const removableFields: Field[] = [];
  let unboundCount = 0;
  for (const [field, binding] of bindings) {
    checkAbort(signal);
    if (level >= 20 && field === "keywords" && binding.keywordValues?.length) {
      for (const { segmentIndex } of binding.keywordValues) {
        checkAbort(signal);
        const segment = session.document.metadata.keywordContent?.segments[segmentIndex];
        if (segment?.kind !== "value") throw new CliError("metadata-candidates-inconsistent", "Bound keyword value is unavailable.", 3);
        targets.push({ field, segmentIndex, expected: segment.value });
      }
      continue;
    }
    if (binding.status === "insertable" && level >= rules[field][1]) {
      targets.push({ field, expected: null });
      continue;
    }
    if (binding.status !== "bound") { unboundCount++; continue; }
    const expected = currentValue(session, field);
    if (!validValue(field, expected) || typeof session.document.setMetadata !== "function") throw new CliError("metadata-candidates-inconsistent", "Bound core metadata is unavailable.", 3);
    targets.push({ field, expected });
    if (binding.removable && level >= rules[field][2]) removableFields.push(field);
  }
  return { version, sourceSha256, targets, unboundCount, ...(level >= 13 ? { removableFields } : {}) };
}

export function parseMetadataEdits(bytes: Uint8Array, sourceSha256: string) {
  let value: unknown;
  try { value = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)); }
  catch { throw new CliError("metadata-edits-invalid", "Metadata edits must be valid UTF-8 JSON.", 3); }
  const profile = record(value) && metadataProfiles.find(item => item.version === value.version);
  if (!record(value) || !profile || Object.keys(value).some(k => !["version", "sourceSha256", "edits"].includes(k)) ||
      typeof value.sourceSha256 !== "string" || !/^[0-9a-f]{64}$/.test(value.sourceSha256) ||
      !Array.isArray(value.edits) || !value.edits.length || value.edits.length > (profile.level >= 20 ? 10000 : Object.values(rules).filter(([start]) => start <= profile.level).length)) {
    throw new CliError("metadata-edits-invalid", "Expected a bounded metadata edit manifest.", 3);
  }
  if (value.sourceSha256 !== sourceSha256) throw new CliError("metadata-edits-source-mismatch", "Metadata edits do not match the captured source SHA-256.", 3);
  return { profile, edits: value.edits as readonly unknown[] };
}

export function applyMetadataEdits(session: ImportedPresentation, plan: ReturnType<typeof parseMetadataEdits>, signal?: AbortSignal) {
  const { level } = plan.profile;
  const bindings = sources(session, level, signal), seen = new Set<Field>();
  const insertions: ExplicitInsertion[] = [], removals: ExplicitRemoval[] = [];
  const staged: PresentationMetadataInput = structuredClone(session.document.metadata);
  if (typeof session.document.setMetadata !== "function") throw new CliError("metadata-edits-target-unbound", "Document metadata cannot be edited.", 3);
  const writable = new Set(bindings.get("keywords")?.keywordValues?.map(item => item.segmentIndex));
  const changed = new Set<number>();
  const segments = staged.keywordContent?.segments.slice();
  for (const edit of plan.edits) {
    checkAbort(signal);
    if (level >= 20 && record(edit) && edit.field === "keywords" && Object.hasOwn(edit, "segmentIndex")) {
      const { segmentIndex, expected, replacement } = edit;
      if (Object.keys(edit).some(key => !["field", "segmentIndex", "expected", "replacement"].includes(key)) ||
          typeof segmentIndex !== "number" || !Number.isSafeInteger(segmentIndex) || segmentIndex < 0 || Object.is(segmentIndex, -0) ||
          typeof expected !== "string" || typeof replacement !== "string" || changed.has(segmentIndex))
        throw new CliError("metadata-edits-invalid", "Keyword value edits require distinct segment indices and string values.", 3);
      const segment = segments?.[segmentIndex];
      if (!segments || !writable.has(segmentIndex) || segment?.kind !== "value")
        throw new CliError("metadata-edits-target-unbound", "Keyword value is not source-bound.", 3);
      if (expected !== segment.value) throw new CliError("metadata-edits-baseline-mismatch", "Expected keyword does not match the imported baseline.", 3);
      segments[segmentIndex] = { ...segment, value: replacement };
      changed.add(segmentIndex);
      continue;
    }
    if (!record(edit) || Object.keys(edit).some(k => !["field", "expected", "replacement"].includes(k)) || !isField(edit.field, level)) {
      throw new CliError("metadata-edits-invalid", "Metadata edits require a supported field and correctly typed values.", 3);
    }
    const { field, expected, replacement } = edit;
    const [, insert, remove] = rules[field];
    if ((expected === null ? level < insert : !validValue(field, expected)) ||
        (replacement === null ? level < remove : !validValue(field, replacement))) {
      throw new CliError("metadata-edits-invalid", "Metadata edits require a supported field and correctly typed values.", 3);
    }
    if (seen.has(field)) throw new CliError("metadata-edits-invalid", "Duplicate metadata field in manifest.", 3);
    seen.add(field);
    const binding = bindings.get(field);
    if (replacement === null) {
      if (binding?.status !== "bound" || !binding.removable || expected === null || currentValue(session, field) !== expected) {
        throw new CliError("metadata-edits-target-unbound", "Metadata removal requires an eligible source and matching baseline.", 3);
      }
      if (field === "keywords") staged.keywords = [];
      else delete staged[field];
      if (field === "revision" || field === "title" || field === "author" || field === "language") removals.push(field);
      continue;
    }
    if (binding?.status === "insertable" && expected === null) {
      // Only these original fields have explicit insertion requests in the Parser API.
      if (field === "title" || field === "author" || field === "language" || field === "subject" || field === "description" || field === "revision") insertions.push(field);
    } else {
      if (binding?.status !== "bound") throw new CliError("metadata-edits-target-unbound", "Metadata field is missing or not source-bound.", 3);
      if (currentValue(session, field) !== expected) throw new CliError("metadata-edits-baseline-mismatch", "Expected metadata does not match the imported baseline.", 3);
    }
    if (field === "revision") staged.revision = replacement as number;
    else if (field === "keywords") staged.keywords = [replacement as string];
    else staged[field] = replacement as string;
  }
  checkAbort(signal);
  if (changed.size && segments && staged.keywordContent) {
    staged.keywordContent = { ...staged.keywordContent, segments };
    delete staged.keywords;
  }
  session.document.setMetadata(staged);
  return { insertions, removals };
}
