import type { PresentationDocument } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { comparePackages } from "../comparison/compare-packages.js";
import { inspectClosure } from "../preservation/inspect-closure.js";
import { PackageInspectionError } from "../types/archive.js";
import { PptxImportError, type ImportDiagnostic, type ImportReport, type PptxSessionLimits, type SaveLoss } from "../types/import.js";
import type { OpcInspectionOptions } from "../types/opc.js";

type PreparedRebuild = { bytes: Uint8Array; losses: SaveLoss[] } | { diagnostic: ImportDiagnostic };

/** Admit output only after comparing it with the untouched imported source. */
export async function prepareRebuildCandidate(
  document: PresentationDocument,
  source: Uint8Array,
  report: ImportReport,
  options: OpcInspectionOptions,
  limits: Required<PptxSessionLimits>,
): Promise<PreparedRebuild> {
  const blocked = (message: string, sourceLocation?: ImportDiagnostic["source"]): PreparedRebuild => ({
    diagnostic: { code: "rebuild-candidate-unverified", severity: "error", message, ...(sourceLocation ? { source: sourceLocation } : {}) },
  });
  let generated: Awaited<ReturnType<typeof generatePptx>>;
  try {
    generated = await generatePptx(document, {
      ...(options.signal ? { signal: options.signal } : {}),
      maxAssetBytes: limits.maxPreparedOutputBytes,
      resolveAsset: ({ source }) => {
        if (source.type !== "bytes" || source.value.length > Math.ceil(limits.maxPreparedOutputBytes / 3) * 4) return undefined;
        const bytes = Uint8Array.from(atob(source.value), character => character.charCodeAt(0));
        return { bytes };
      },
    });
  } catch (cause) {
    if (options.signal?.aborted) throw new PptxImportError("operation-aborted", "Rebuild generation was aborted.");
    return blocked("Exporter could not serialize the source projection.");
  }
  if (generated.warnings.length) return blocked("Exporter reported changes whose effect on retained source content has not been verified.");
  const bytes = generated.bytes;
  if (bytes.length > limits.maxPreparedOutputBytes) throw new PptxImportError("save-limit-exceeded", "Rebuilt output exceeds maxPreparedOutputBytes.");
  try {
    const comparison = await comparePackages(source, bytes, {
      ...options,
      profile: "opc-xml-v1",
      comparisonLimits: {
        maxDifferences: limits.maxSaveChanges,
        maxTotalExpandedBytes: limits.maxSaveValidationBytes,
        maxWorkUnits: limits.maxSaveValidationWork,
      },
    });
    if (comparison.truncated) throw new PptxImportError("save-limit-exceeded", "Rebuild comparison exceeds maxSaveChanges.");
    const changed = comparison.differences.find(difference => difference.code !== "part-removed");
    if (changed) return blocked("A retained package part or relationship differs from the source projection.", { part: changed.part });
    const removed = comparison.differences.map(difference => difference.part);
    let validationWork = comparison.workUnits;
    if (removed.length) {
      const selected = new Set(removed);
      if (report.inspection.package.parts.some(part => selected.has(part.name) && part.relationshipPart)) {
        return blocked("Rebuild would remove a source relationship set.");
      }
      const remainingWork = limits.maxSaveValidationWork - validationWork;
      if (remainingWork <= 0) throw new PptxImportError("save-limit-exceeded", "Rebuild comparison exhausted maxSaveValidationWork.");
      const closure = await inspectClosure(source, { ...options, roots: removed, closureLimits: {
        maxWorkUnits: remainingWork, maxClosureExpandedBytes: limits.maxSaveValidationBytes, maxFindings: limits.maxSaveChanges,
      } });
      validationWork += closure.workUnits;
      if (!closure.coverage.outgoingComplete || !closure.coverage.incomingComplete || closure.relationships.length || closure.incomingRelationships.length) {
        return blocked("An omitted source part has relationships or incomplete original relationship coverage.");
      }
    }
    const losses: Omit<SaveLoss, "id">[] = removed.map(part => ({
      feature: "rebuild.isolated-part", source: { part },
      reason: "The source part has no original OPC relationships and no counterpart in the rebuilt package.",
      impact: "The part payload will be omitted.",
    }));
    if (source.length === bytes.length && source.length > limits.maxSaveValidationWork - validationWork) {
      throw new PptxImportError("save-limit-exceeded", "Rebuild byte comparison exceeds maxSaveValidationWork.");
    }
    if (source.length !== bytes.length || source.some((value, index) => value !== bytes[index])) {
      losses.push({
        feature: "rebuild.package-serialization", source: { part: "/" },
        reason: "The package was serialized again from the Core projection.",
        impact: "Original ZIP bytes and incidental XML serialization details may differ.",
      });
    }
    if (losses.length > limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Rebuild losses exceed maxSaveChanges.");
    const nonce = losses.length ? Array.from(crypto.getRandomValues(new Uint32Array(4)), value => value.toString(16).padStart(8, "0")).join("") : "";
    return { bytes, losses: losses.map((loss, index) => ({ ...loss, id: `rebuild-${nonce}-${index + 1}` })) };
  } catch (cause) {
    if (!(cause instanceof PackageInspectionError)) throw cause;
    const code = cause.code === "operation-aborted" ? "operation-aborted" : cause.code.endsWith("limit-exceeded") ? "save-limit-exceeded" : "save-candidate-invalid";
    throw new PptxImportError(code, cause.message, cause.entry ? { part: cause.entry } : undefined, { cause });
  }
}
