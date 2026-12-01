import { PptxImportError, type ImportDiagnostic, type ImportReport, type PptxSessionLimits } from "../types/import.js";
import type { OpcRelationshipInfo } from "../types/opc.js";

/** Source-side evidence for a blocked rebuild. Candidate-specific losses require a verified output. */
export async function rebuildDiagnostics(
  report: ImportReport,
  limits: Required<PptxSessionLimits>,
  checkpoint: () => Promise<void>,
): Promise<readonly ImportDiagnostic[]> {
  const diagnostics: ImportDiagnostic[] = [];
  let work = 0;
  const charge = (units: number, source?: ImportDiagnostic["source"]) => {
    work += units;
    if (work > limits.maxSaveAnalysisWork) throw new PptxImportError("save-limit-exceeded", "Rebuild source analysis exceeds maxSaveAnalysisWork.", source);
  };
  const add = (diagnostic: ImportDiagnostic) => {
    // Leave one entry for the session's blocked-mode diagnostic.
    if (diagnostics.length + 1 >= limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Rebuild diagnostics exceed maxSaveChanges.", diagnostic.source);
    charge(diagnostic.message.length + (diagnostic.source?.part.length ?? 0) + (diagnostic.source?.path?.length ?? 0), diagnostic.source);
    diagnostics.push(diagnostic);
  };

  if (report.projection !== "content") {
    add({
      code: "rebuild-content-projection-required", severity: "error", source: { part: report.inspection.mainPart },
      message: "Rebuild requires content projection to assess which source drawings have a Core representation.",
    });
    return diagnostics;
  }
  for (const slide of report.slideDrawingCoverage ?? []) {
    await checkpoint();
    charge(1, slide.source);
    if (slide.status === "missing-tree") {
      add({ code: "rebuild-drawing-tree-missing", severity: "warning", source: slide.source, slideId: slide.slideId,
        message: "The source slide has no effective drawing tree to inspect." });
    }
    for (const source of slide.unclassifiedRoots) {
      await checkpoint();
      charge(1, source);
      add({ code: "rebuild-drawing-root-unclassified", severity: "warning", source, slideId: slide.slideId,
        message: "The source drawing-tree child is outside the recognized object inventory." });
    }
  }
  let relationshipsByOwner: Map<string, Map<string, OpcRelationshipInfo>> | undefined;
  for (const finding of report.findings) {
    await checkpoint();
    charge(1, finding.source);
    if (finding.operation !== "import" && finding.operation !== "export") continue;
    if (finding.feature === "source-part-content" || (finding.tier !== "fallback" && finding.tier !== "unsupported")) continue;
    let sourceRelationship: ImportDiagnostic["sourceRelationship"];
    if (finding.source.relationshipId !== undefined) {
      if (!relationshipsByOwner) {
        relationshipsByOwner = new Map();
        for (const relationship of report.inspection.package.relationships) {
          await checkpoint();
          charge(1 + relationship.source.length + relationship.id.length, finding.source);
          let owner = relationshipsByOwner.get(relationship.source);
          if (!owner) {
            owner = new Map();
            relationshipsByOwner.set(relationship.source, owner);
          }
          owner.set(relationship.id, relationship);
        }
      }
      const relationship = relationshipsByOwner.get(finding.source.part)?.get(finding.source.relationshipId);
      sourceRelationship = relationship ? { status: "resolved", relationship } : { status: "missing" };
    }
    add({
      code: "rebuild-source-observation", severity: "warning", source: finding.source, importFindingId: finding.id,
      ...(finding.slideId ? { slideId: finding.slideId } : {}),
      ...(finding.elementId ? { elementId: finding.elementId } : {}),
      ...(sourceRelationship ? { sourceRelationship } : {}),
      message: `The ${finding.operation} report marks ${finding.feature} as ${finding.tier}. ${finding.reason}`,
    });
  }
  return diagnostics;
}
