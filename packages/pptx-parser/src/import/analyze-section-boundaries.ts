import { deriveSectionGuid } from "@pptkit/pptx-exporter";
import { validXmlCharacters } from "../preservation/replace-xml-relationship-id.js";
import type { NormalizedPresentation } from "@pptkit/core";
import { PptxImportError, type PptxSaveChange, type ImportDiagnostic } from "../types/import.js";
import type { SectionNameBinding } from "./section-name-bindings.js";

export interface SectionInsertion {
  readonly anchor: SectionNameBinding;
  readonly append: boolean;
  readonly section: NonNullable<PptxSaveChange["sectionAddition"]>;
}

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
  const sectionAdditions: SectionInsertion[] = [];
  const requested = candidate.sections;
  const members = sectionBindings[0]?.members;
  const reject = (message: string) => {
    if (diagnostics.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section diagnostics exceed maxSaveChanges.");
    diagnostics.push({ code: "save-edit-unsupported", severity: "error", documentPath: "/sections", message });
  };
  // Keep the original ordinals for the name diff, including when a split and
  // merge leave the total number of sections unchanged.
  if (members?.removable !== undefined && requested?.length && baseline.sections?.length === sectionBindings.length &&
      (members.split || requested.length < sectionBindings.length)) {
    await charge(sectionBindings.length + requested.length);
    const source = new Map(baseline.sections.map((s, i) => [s.id, sectionBindings[i]!]));
    const used = new Set(sectionBindings.map(b => b.source.sourceObjectId));
    const survivors: SectionNameBinding[] = [];
    const added: { slot: number; section: SectionInsertion["section"] }[] = [];
    const retained = new Map<number, typeof requested[number]>();
    for (const [index, section] of requested.entries()) {
      const binding = source.get(section.id);
      if (binding) {
        if (binding.index <= (survivors.at(-1)?.index ?? -1)) {
          reject("Preserve the relative order of the original sections.");
          break;
        }
        survivors.push(binding);
        retained.set(binding.index, section);
      } else {
        const { id, name, slideIds } = section;
        await charge(id.length + (name?.length ?? 0) + slideIds.length);
        if (!members.split || !name || !validXmlCharacters(name) || !validXmlCharacters(id)) {
          reject("Adding a section requires split-v3 and a nonempty XML-compatible name and ID.");
          break;
        }
        const guid = deriveSectionGuid(id);
        if (used.has(guid)) {
          reject("A new section GUID would collide with an existing or newly assigned GUID.");
          break;
        }
        used.add(guid);
        if (added.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section changes exceed maxSaveChanges.");
        added.push({ slot: survivors.length, section: { index, id, guid, name, slideIds } });
      }
    }
    if (!survivors.length) reject("Keep at least one original section.");
    if (!diagnostics.length && (added.length || survivors.length !== sectionBindings.length)) {
      sectionSurvivors = survivors;
      for (const { slot, section } of added) {
        const anchor = survivors[slot] ?? survivors.at(-1)!;
        sectionAdditions.push({ anchor, append: slot === survivors.length, section });
        changes.push({ kind: "structure", documentPath: `/sections/${section.index}`, sectionAddition: section });
      }
      const aligned = baseline.sections.map((original, index) => {
        const next = retained.get(index);
        if (next) return next;
        removed.add(index);
        return { ...original, slideIds: [] };
      });
      candidate = { ...candidate, sections: aligned };
    }
  }
  if (members && candidate.sections?.length === sectionBindings.length) {
    let position = 0, contiguous = true;
    for (const binding of sectionBindings) {
      const before = binding.members!.ids, section = candidate.sections[binding.index]!, after = section.slideIds;
      if (section.id !== baseline.sections?.[binding.index]?.id) contiguous = false;
      await charge(before.length + after.length + 1);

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
    for (const section of requested!) {
      for (const id of section.slideIds) if (baseline.slides[position++]?.id !== id) contiguous = false;
    }
    if ((sectionBoundaries.length || sectionAdditions.length) && (!contiguous || position !== baseline.slides.length)) {
      reject("A section boundary edit requires every original slide exactly once in presentation order and the original order of surviving sections.");
    }
  }
  return { aligned: candidate, sectionSurvivors, sectionBoundaries, sectionAdditions };
}
