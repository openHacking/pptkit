import type { NormalizedPresentation, PresentationDocument } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { comparePackagesWithXmlOmissions } from "../comparison/compare-packages.js";
import { inspectClosure } from "../preservation/inspect-closure.js";
import { snapshotOptions } from "../opc/read-package.js";
import { asciiKey } from "../opc/names.js";
import { structureContext } from "../presentation/structure-context.js";
import { PackageInspectionError } from "../types/archive.js";
import { PptxImportError, type ImportDiagnostic, type ImportReport, type PptxImportOptions, type PptxRebuildIdentity, type PptxSessionLimits, type PptxSourceLocation, type SaveLoss } from "../types/import.js";
import type { OpcInspectionOptions } from "../types/opc.js";
import { readImportStructure } from "./read-import-structure.js";
import { projectContent, type MediaProjectionOptions } from "./project-content.js";
import { projectExactDecimals } from "./project-custom-properties.js";
import { projectStructure, type PropertyProjections } from "./project-structure.js";
import { chartXmlOmissions } from "./rebuild-chart-xml-losses.js";
import { materializedSectionNames } from "./rebuild-section-names.js";
import { slideXmlOmissions } from "./rebuild-slide-xml-losses.js";
import { rebuildTimelineLosses, type AuthoredTimelineLoss } from "./rebuild-timeline-losses.js";
import { equalState, snapshot } from "./state.js";
import { verifyRebuildIdentities } from "./verify-rebuild-identities.js";

type PreparedRebuild = { bytes: Uint8Array; losses: SaveLoss[]; diagnostics: ImportDiagnostic[]; identities?: PptxRebuildIdentity[] } | { diagnostic: ImportDiagnostic };
export type RebuildProjectionOptions = MediaProjectionOptions & PropertyProjections & Pick<PptxImportOptions, "sectionProjection" | "customDecimalProjection">;

function rebuildLossKey(loss: Omit<SaveLoss, "id">): string {
  if (loss.feature === "rebuild.section-name-materialized") {
    return JSON.stringify(["rebuild", loss.feature, loss.source?.sourceObjectId ?? loss.documentPath]);
  }
  return JSON.stringify(loss.documentPath !== undefined
    ? ["rebuild", loss.feature, "document", loss.slideId, loss.stageId ?? null]
    : ["rebuild", loss.feature, loss.source?.part ?? "/", loss.source?.sourceObjectId ?? null, loss.source?.path ?? null]);
}

/** Verify source reproducibility and, for edits, the reopened Core state. */
export async function prepareRebuildCandidate(
  document: PresentationDocument,
  source: Uint8Array,
  report: ImportReport,
  options: OpcInspectionOptions & RebuildProjectionOptions,
  limits: Required<PptxSessionLimits>,
  requested: NormalizedPresentation,
  editedBaseline?: NormalizedPresentation,
): Promise<PreparedRebuild> {
  const blocked = (message: string, sourceLocation?: ImportDiagnostic["source"]): PreparedRebuild => ({
    diagnostic: { code: "rebuild-candidate-unverified", severity: "error", message, ...(sourceLocation ? { source: sourceLocation } : {}) },
  });
  let validationBytes = 0, validationWork = 0, steps = 0;
  const checkpoint = async () => {
    if (++validationWork > limits.maxSaveValidationWork) throw new PptxImportError("save-limit-exceeded", "Rebuild projection exceeds maxSaveValidationWork.");
    if (options.signal?.aborted) throw new PptxImportError("operation-aborted", "Rebuild projection was aborted.");
    if (++steps % 64 === 0) await new Promise<void>(resolve => setTimeout(resolve, 0));
  };
  const sourceSections = new Map<string, PptxSourceLocation>();
  for (const { id, source } of report.sectionSources ?? []) {
    await checkpoint();
    if (source.sourceObjectId !== undefined) sourceSections.set(id, source);
  }
  const generate = async (projection: PresentationDocument, state: NormalizedPresentation, timelineLosses: readonly AuthoredTimelineLoss[] = []) => {
    const pending = state.slides.map(slide => slide.elements);
    let nativeConnectors = false;
    while (pending.length && !nativeConnectors) {
      for (const element of pending.pop()!) {
        if (++validationWork > limits.maxSaveValidationWork) throw new PptxImportError("save-limit-exceeded", "Rebuild connector inspection exceeds maxSaveValidationWork.");
        if (element.type === "group") pending.push(element.children);
        if (element.type === "connector" && ("elementId" in element.start || "elementId" in element.end)) {
          nativeConnectors = true;
          break;
        }
      }
    }
    const sectionGuidOverrides: { sectionId: string; guid: string }[] = [];
    for (const section of state.sections ?? []) {
      await checkpoint();
      const guid = sourceSections.get(section.id)?.sourceObjectId;
      if (guid !== undefined) sectionGuidOverrides.push({ sectionId: section.id, guid });
    }
    let result: Awaited<ReturnType<typeof generatePptx>>;
    try {
      result = await generatePptx(projection, {
        ...(options.signal ? { signal: options.signal } : {}),
        ...(nativeConnectors ? { connectorMode: "native" } : {}),
        ...(options.audioProjection ? { audioMode: options.audioProjection } : {}),
        ...(options.videoProjection ? { videoMode: options.videoProjection } : {}),
        ...(timelineLosses.length ? { eventTimelineMode: "omit" } : {}),
        ...(sectionGuidOverrides.length ? { sectionGuidOverrides } : {}),
        maxAssetBytes: limits.maxPreparedOutputBytes,
        resolveAsset: ({ source }) => {
          if (source.type !== "bytes" || source.value.length > Math.ceil(limits.maxPreparedOutputBytes / 3) * 4) return undefined;
          const bytes = Uint8Array.from(atob(source.value), character => character.charCodeAt(0));
          return { bytes };
        },
      });
    } catch {
      if (options.signal?.aborted) throw new PptxImportError("operation-aborted", "Rebuild generation was aborted.");
      return undefined;
    }
    if (result.bytes.length > limits.maxPreparedOutputBytes) throw new PptxImportError("save-limit-exceeded", "Rebuilt output exceeds maxPreparedOutputBytes.");
    const warnings: typeof result.warnings[number][] = [];
    let stageIndex = 0;
    for (const warning of result.warnings) {
      if (warning.code === "event-timeline-omitted") {
        const expected = timelineLosses[stageIndex++];
        if (!expected || warning.slideId !== expected.slideId || warning.path !== expected.documentPath ||
          warning.stageId !== expected.stageId || warning.elementId !== expected.elementId) return undefined;
      } else if (warning.code === "section-name-materialized" || warning.code === "section-name-empty" ||
        warning.code === "keyword-content-compatibility" && warning.path === "metadata.keywordContent" ||
        options.audioProjection && warning.code === "audio-playback-unverified" ||
        options.videoProjection && warning.code === "video-playback-unverified" ||
        // Both the reference and direct formatting remain subject to source and candidate verification.
        warning.code === "native-table-preset-direct-formatting" && warning.slideId !== undefined &&
          warning.elementId !== undefined && warning.layoutId === undefined && warning.masterId === undefined) {
        if (warnings.length >= limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Rebuild diagnostics exceed maxSaveChanges.");
        warnings.push(warning);
      } else return undefined;
    }
    if (stageIndex !== timelineLosses.length) return undefined;
    return { bytes: result.bytes, warnings };
  };
  const { staticState, losses: timelineLosses } = await rebuildTimelineLosses(requested, limits.maxSaveChanges, checkpoint);
  const generated = await generate(document, requested, timelineLosses);
  if (!generated) return blocked("Exporter could not serialize the projection within the rebuild profile.");
  const { bytes, warnings } = generated;
  const remainingBytes = () => {
    const remaining = limits.maxSaveValidationBytes - validationBytes;
    if (remaining <= 0) throw new PptxImportError("save-limit-exceeded", "Rebuild verification exceeds maxSaveValidationBytes.");
    return remaining;
  };
  const remainingWork = () => {
    const remaining = limits.maxSaveValidationWork - validationWork;
    if (remaining <= 0) throw new PptxImportError("save-limit-exceeded", "Rebuild verification exceeds maxSaveValidationWork.");
    return remaining;
  };
  const captured = snapshotOptions(options);
  const project = async (input: Uint8Array, editedOutput = false) => {
    const sectionProjection = options.sectionProjection ?? (editedOutput ? "collection-v2" : undefined);
    const exactDecimals = options.customDecimalProjection !== undefined ||
      (editedOutput && staticState.metadata.customProperties?.some(property => property.type === "decimal"));
    const fieldTextProfile = editedOutput ? "date-time-and-number-v1" : report.fieldTextProfile;
    const projectOptions = {
      ...options, fieldTextProfile,
      zipLimits: { ...captured.zipLimits, maxExpandedBytes: Math.min(captured.zipLimits.maxExpandedBytes, remainingBytes()) },
    };
    const context = await structureContext(input, projectOptions, true);
    const inspection = await readImportStructure(context);
    validationBytes += inspection.package.archive.expandedBytes;
    const decimalValues = exactDecimals ? await projectExactDecimals(inspection.metadata.custom?.properties ?? [], checkpoint) : undefined;
    const projection = await projectStructure(inspection, limits.maxReportFindings, checkpoint, undefined, false, undefined, decimalValues, sectionProjection, undefined, editedOutput ? { corePropertyProjection: "additional-v1", extendedPropertyProjection: "descriptive-v1", keywordProjection: "segments-v1" } : options);
    await projectContent(projection.document, projection.report, context, limits, checkpoint, projectOptions);
    return { document: projection.document, inspection };
  };
  try {
    let sourceCandidate = bytes;
    if (editedBaseline) {
      const original = await project(source);
      const originalState = snapshot(original.document, limits.maxSnapshotValues);
      if (!equalState(editedBaseline, originalState, limits.maxSnapshotValues)) return blocked("The source baseline requires projection options outside edited rebuild verification.");
      const originalOutput = await generate(original.document, originalState);
      if (!originalOutput) return blocked("Exporter could not reproduce the source baseline within the rebuild profile.");
      sourceCandidate = originalOutput.bytes;
    }
    const xmlLosses: Omit<SaveLoss, "id">[] = [];
    const recordXmlLoss = (loss: Omit<SaveLoss, "id">) => {
      if (xmlLosses.length >= limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Rebuild losses exceed maxSaveChanges.");
      xmlLosses.push(loss);
    };
    const omitSlideXml = slideXmlOmissions(report.inspection, recordXmlLoss, [
      ...(options.audioProjection ? report.audioSources ?? [] : []),
      ...(options.videoProjection ? report.videoSources ?? [] : []),
    ]);
    const omitChartXml = chartXmlOmissions(report.inspection, recordXmlLoss);
    const generatedNames = options.sectionProjection === "collection-v2" ? materializedSectionNames(report.inspection) : undefined;
    const comparison = await comparePackagesWithXmlOmissions(source, sourceCandidate, {
      ...options,
      profile: "opc-xml-v1",
      comparisonLimits: {
        maxDifferences: limits.maxSaveChanges,
        maxTotalExpandedBytes: remainingBytes(),
        maxWorkUnits: remainingWork(),
      },
    }, async (part, document, work) => await omitSlideXml(part, document, work) ?? await omitChartXml(part, document, work), generatedNames);
    if (comparison.truncated) throw new PptxImportError("save-limit-exceeded", "Rebuild comparison exceeds maxSaveChanges.");
    const changed = comparison.differences.find(difference => difference.code !== "part-removed");
    if (changed) return blocked("A retained package part or relationship differs from the source projection.", {
      part: changed.part,
      ...(changed.path === undefined ? {} : { path: changed.path }),
      ...(changed.relationshipId === undefined ? {} : { relationshipId: changed.relationshipId }),
    });
    const removed = comparison.differences.map(difference => difference.part);
    validationBytes += comparison.before.expandedBytes + comparison.after.expandedBytes;
    validationWork += comparison.workUnits;
    if (removed.length) {
      const selected = new Set(removed);
      if (report.inspection.package.parts.some(part => selected.has(part.name) && part.relationshipPart)) {
        return blocked("Rebuild would remove a source relationship set.");
      }
      const closure = await inspectClosure(source, { ...options, roots: removed, closureLimits: {
        maxWorkUnits: remainingWork(), maxClosureExpandedBytes: remainingBytes(), maxFindings: limits.maxSaveChanges,
      } });
      validationWork += closure.workUnits;
      validationBytes += closure.expandedBytes;
      if (!closure.coverage.outgoingComplete || !closure.coverage.incomingComplete || closure.relationships.length || closure.incomingRelationships.length) {
        return blocked("An omitted source part has relationships or incomplete original relationship coverage.");
      }
    }
    const sectionLosses: Omit<SaveLoss, "id">[] = [];
    let identities: PptxRebuildIdentity[] | undefined;
    if (editedBaseline || timelineLosses.length || staticState.sections?.length) {
      const reopened = await project(bytes, true), removedKeys = new Set(removed.map(asciiKey));
      if (reopened.inspection.package.parts.some(part => removedKeys.has(asciiKey(part.name)))) return blocked("The edited output reuses the name of an omitted source part.");
      const nativeSections = reopened.inspection.sectionList?.sections ?? [];
      const expectedSections = staticState.sections ?? [];
      const nativeLocation = { part: reopened.inspection.mainPart, path: "presentation/extLst/ext/sectionLst" };
      if (nativeSections.length !== expectedSections.length) return blocked("The reopened native section count differs from the requested collection.", nativeLocation);
      const originalGuids = new Set(Array.from(sourceSections.values(), item => item.sourceObjectId));
      for (const [index, section] of expectedSections.entries()) {
        await checkpoint();
        if (section.name === undefined) {
          if (nativeSections[index]!.name !== "") return blocked("An unnamed section did not reopen with an empty name.", nativeLocation);
          if (sectionLosses.length >= limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Section name losses exceed maxSaveChanges.");
          const origin = sourceSections.get(section.id);
          sectionLosses.push({
            ...(origin ? { source: origin } : {}),
            feature: "rebuild.section-name-materialized", documentPath: `sections.${index}.name`,
            reason: "Omitting a native section name can trigger PowerPoint repair.",
            impact: "The rebuilt section has an explicit empty name instead of an absent attribute.",
            alternative: "Assign a nonempty section name before rebuilding.",
          });
        }
        const guid = nativeSections[index]!.id, original = sourceSections.get(section.id)?.sourceObjectId;
        if (guid === undefined || (original === undefined ? originalGuids.has(guid) : guid !== original)) {
          return blocked("The reopened native section GUID differs from its expected binding.", {
            ...nativeLocation, path: `${nativeLocation.path}/section[${index + 1}]`,
          });
        }
      }
      const expectedState = sectionLosses.length ? {
        ...staticState, sections: expectedSections.map(section => section.name === undefined ? { ...section, name: "" } : section),
      } : staticState;
      identities = await verifyRebuildIdentities(expectedState, snapshot(reopened.document, limits.maxSnapshotValues), limits, checkpoint);
      if (!identities) {
        return blocked("The reopened candidate does not reproduce the requested Core state.");
      }
    }
    const losses: Omit<SaveLoss, "id">[] = removed.map<Omit<SaveLoss, "id">>(part => ({
      feature: "rebuild.isolated-part", source: { part },
      reason: "The source part has no original OPC relationships and no counterpart in the rebuilt package.",
      impact: "The part payload will be omitted.",
    })).concat(xmlLosses, timelineLosses, sectionLosses);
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
    const diagnostics = warnings.map<ImportDiagnostic>(warning => ({
      code: `rebuild-${warning.code}`,
      severity: "warning",
      message: warning.message,
      ...(warning.slideId === undefined ? {} : { slideId: warning.slideId }),
      ...(warning.elementId === undefined ? {} : { elementId: warning.elementId }),
    }));
    return { bytes, diagnostics, losses: losses.map((loss, index) => ({
      ...loss,
      key: rebuildLossKey(loss),
      id: `rebuild-${nonce}-${index + 1}`,
    })), ...(identities?.length ? { identities } : {}) };
  } catch (cause) {
    if (cause instanceof PptxImportError) {
      if (cause.code === "import-limit-exceeded") throw new PptxImportError("save-limit-exceeded", cause.message, cause.source, { cause });
      if (cause.code.startsWith("import-")) return blocked("A verification import could not reproduce the projection.", cause.source);
      throw cause;
    }
    if (!(cause instanceof PackageInspectionError)) throw cause;
    const code = cause.code === "operation-aborted" ? "operation-aborted" : cause.code.endsWith("limit-exceeded") ? "save-limit-exceeded" : "save-candidate-invalid";
    throw new PptxImportError(code, cause.message, cause.entry ? { part: cause.entry } : undefined, { cause });
  }
}
