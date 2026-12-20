import type { NormalizedPresentation } from "@pptkit/core";
import { PptxImportError, type PptxSaveChange, type ImportDiagnostic } from "../types/import.js";
import type { SectionNameBinding } from "./section-name-bindings.js";

export interface SectionBoundaryEdit {
  readonly binding: SectionNameBinding;
  readonly after: readonly string[];
  readonly remove?: boolean;
}

/** Align names for the ordinary snapshot diff, retaining source paths in reports.
 * The caller still validates the unaligned candidate against the reopened file. */
export async function analyzeSectionBoundaries(
  baseline: NormalizedPresentation, candidate: NormalizedPresentation,
  sectionBindings: readonly SectionNameBinding[], maxChanges: number, charge: (units: number) => Promise<void>,
  changes: PptxSaveChange[], diagnostics: ImportDiagnostic[],
) {
  const sectionBoundaries: SectionBoundaryEdit[] = [];
  let sectionSurvivors: SectionNameBinding[] | undefined;
  const removed = new Set<number>();
  // Compare surviving records at their original ordinals. Only a subsequence
  // of the source IDs can be aligned, so insertions and permutations fail.
  if (sectionBindings[0]?.members?.removable !== undefined && candidate.sections?.length &&
      candidate.sections.length < sectionBindings.length && baseline.sections?.length === sectionBindings.length) {
    await charge(sectionBindings.length);
    const requested = candidate.sections, survivors: SectionNameBinding[] = [];
    const aligned = baseline.sections.map((original, index) => {
      const next = requested[survivors.length];
      if (original.id === next?.id) {
        survivors.push(sectionBindings[index]!);
        return next;
      }
      removed.add(index);
      return { ...original, slideIds: [] };
    });
    if (survivors.length === requested.length) {
      sectionSurvivors = survivors;
      candidate = { ...candidate, sections: aligned };
    }
  }
  if (sectionBindings[0]?.members && candidate.sections?.length === sectionBindings.length) {
    let position = 0, contiguous = true;
    for (const binding of sectionBindings) {
      const before = binding.members!.ids, section = candidate.sections[binding.index]!, after = section.slideIds;
      if (section.id !== baseline.sections?.[binding.index]?.id) contiguous = false;
      await charge(before.length + after.length + 1);
      for (const id of after) if (baseline.slides[position++]?.id !== id) contiguous = false;
      if (removed.has(binding.index)) {
        if (changes.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section changes exceed maxSaveChanges.");
        const source = { ...binding.source, path: binding.source.path!.replace(/\/@name$/, "") };
        changes.push({ kind: "structure", documentPath: `/sections/${binding.index}`, source,
          sectionRemoval: { ...(binding.baseline === undefined ? {} : { name: binding.baseline }), slideIds: before } });
        if (!binding.members!.removable) {
          if (diagnostics.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section diagnostics exceed maxSaveChanges.");
          diagnostics.push({ code: "save-section-removal-unsupported", severity: "error", source,
            message: "Removing this section would also discard unbound markup." });
        }
        sectionBoundaries.push({ binding, after, remove: true });
      } else if (before.length !== after.length || before.some((id, i) => id !== after[i])) {
        if (changes.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section changes exceed maxSaveChanges.");
        const source = { ...binding.source, elementIndex: binding.members!.listIndex, path: binding.source.path!.replace(/@name$/, "sldIdLst") };
        changes.push({ kind: "structure", documentPath: `/sections/${binding.index}/slideIds`, source, sectionMembership: { before, after } });
        sectionBoundaries.push({ binding, after });
      }
    }
    if (sectionBoundaries.length && (!contiguous || position !== baseline.slides.length)) {
      if (diagnostics.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section diagnostics exceed maxSaveChanges.");
      diagnostics.push({ code: "save-edit-unsupported", severity: "error", documentPath: "/sections",
        message: "A section boundary edit requires every original slide exactly once in presentation order and the original order of surviving sections." });
    }
  }
  return { aligned: candidate, sectionSurvivors, sectionBoundaries };
}
