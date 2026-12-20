import { PptxImportError, type ImportDiagnostic } from "../types/import.js";
import type { OpcPartInfo } from "../types/opc.js";
import type { XmlElement } from "../xml/read-xml.js";
import type { TextEditAnalysis } from "./analyze-text-edits.js";
import type { SectionNameBinding } from "./section-name-bindings.js";

/** A moved reference shifts later raw indices by one. A removed plain
 * section also takes its own wrapper and member list out of the raw tree. */
export async function verifySections(analysis: TextEditAnalysis, rebound: ReadonlyMap<number, SectionNameBinding>, checkpoint: () => Promise<void>) {
  const survivors = analysis.sectionSurvivors;
  if (survivors && survivors.length !== rebound.size) throw new PptxImportError("save-candidate-invalid", "Candidate section count differs from the merge plan.");
  const boundaries = new Map(analysis.sectionBoundaries?.map(edit => [edit.binding.index, edit]));
  const renamed = new Map(analysis.sectionNames?.map(edit => [edit.binding.index, edit]));
  const removed = [...boundaries.values()].filter(edit => edit.remove).length;
  const total = survivors ? survivors.length + removed : undefined;
  const indexes = total === undefined ? [...new Set([...boundaries.keys(), ...renamed.keys()])].sort((a, b) => a - b)
    : Array.from({ length: total }, (_, i) => i);
  let offset = 0, skipped = 0;
  for (const index of indexes) {
    await checkpoint();
    const edit = boundaries.get(index), rename = renamed.get(index);
    if (edit?.remove) {
      offset -= edit.binding.members!.ids.length + 2;
      skipped++;
      continue;
    }
    const binding = survivors?.[index - skipped] ?? edit?.binding ?? rename?.binding;
    const actual = rebound.get(index - skipped);
    if (!binding || binding.index !== index || !actual || actual.source.sourceObjectId !== binding.source.sourceObjectId ||
        actual.source.elementIndex !== binding.source.elementIndex + offset || actual.source.part !== binding.source.part ||
        actual.baseline !== (rename ? rename.value : binding.baseline))
      throw new PptxImportError("save-candidate-invalid", "Candidate section identity or name differs from the bound source.", binding?.source);
    if (analysis.sectionBoundaries) {
      const ids = edit?.after ?? binding.members!.ids;
      if (!actual.members || actual.members.listIndex !== binding.members!.listIndex + offset ||
          actual.members.ids.length !== ids.length || actual.members.ids.some((id, i) => id !== ids[i]))
        throw new PptxImportError("save-candidate-invalid", "Candidate section partition differs from the bound identities.", binding.source);
      offset += ids.length - binding.members!.ids.length;
    }
  }
}

/** Scan raw candidate XML, including inactive compatibility branches. A GUID
 * in opaque content is a possible reference even if its role is unknown. */
export async function findSectionReference(deleted: readonly string[], xml: ReadonlyMap<string, XmlElement>,
  parts: readonly OpcPartInfo[], checkpoint: () => Promise<void>, charge: (bytes: number) => void): Promise<ImportDiagnostic | undefined> {
  const ids = new Set(deleted.map(id => id.replace(/[{}-]/g, "").toUpperCase()));
  const mentions = (text: string) => {
    if (text.length < 32) return false;
    const value = text.replace(/%([a-f0-9]{2})/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
    for (const match of value.matchAll(/(?=([a-f0-9]{8}(?:-?[a-f0-9]{4}){3}-?[a-f0-9]{12}))/gi))
      if (ids.has(match[1]!.replace(/-/g, "").toUpperCase())) return true;
    return false;
  };
  for (const part of parts) {
    await checkpoint();
    const root = xml.get(part.name);
    if (!root) {
      if (/^image\/(?:png|jpeg|gif|bmp|tiff)$/i.test(part.contentType)) continue;
      return { code: "save-section-reference-unknown", severity: "error", source: { part: part.name },
        message: "An opaque package part prevents verification of removed section references." };
    }
    charge(part.expandedBytes);
    const pending = [root];
    while (pending.length) {
      await checkpoint();
      const node = pending.pop()!;
      let text = "";
      for (const child of node.children) {
        if (child.kind === "element") pending.push(child);
        else if (child.kind === "text" || child.kind === "cdata") text += child.value;
      }
      if (mentions(text) || node.attributes.some(a => mentions(a.value)))
        return { code: "save-section-reference-remaining", severity: "error", source: { part: part.name },
          message: "A removed section GUID still occurs in the candidate XML." };
    }
  }
  return undefined;
}
