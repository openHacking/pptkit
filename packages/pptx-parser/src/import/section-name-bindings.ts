import { SECTION_NS, isSectionExtension } from "../presentation/sections.js";
import type { structureContext } from "../presentation/structure-context.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { ImportDiagnostic, PptxImportOptions, PptxSourceLocation } from "../types/import.js";
import type { PptxInspection } from "../types/structure.js";

export interface SectionNameBinding {
  readonly index: number;
  readonly baseline?: string;
  readonly members?: { readonly split?: boolean; readonly removable?: boolean; readonly listIndex: number; readonly ids: readonly string[] };
  readonly source: PptxSourceLocation & { readonly part: string; readonly elementIndex: number; readonly sourceObjectId: string };
}

/** Only bind sections whose effective ancestry is also direct in the raw source. */
export async function bindSectionNames(
  context: Awaited<ReturnType<typeof structureContext>>, inspection: PptxInspection, checkpoint: () => Promise<void>, profile?: PptxImportOptions["sectionSaveProfile"],
): Promise<SectionNameBinding[]> {
  const collection = inspection.sectionList;
  if (!collection) return [];
  const part = collection.part;
  const root = await context.root(part, "presentation");
  const list = children(root).find(node => node.namespaceUri === context.p && node.local === "extLst")!;
  const ext = children(list).find(node => isSectionExtension(node, context.p))!;
  const sectionList = children(ext)[0]!;
  const rawRoot = await context.sourceElement(part, root);
  const rawList = await context.sourceElement(part, list);
  const rawExt = await context.sourceElement(part, ext);
  const rawSections = await context.sourceElement(part, sectionList);
  if (rawRoot.parent || rawList.parent !== rawRoot.node || rawExt.parent !== rawList.node || rawSections.parent !== rawExt.node || !isSectionExtension(rawExt.node, context.p)) return [];
  const bindings: SectionNameBinding[] = [];
  for (const [index, node] of children(sectionList).entries()) {
    await checkpoint();
    const section = collection.sections[index]!;
    if (!section.id) continue;
    const raw = await context.sourceElement(part, node);
    const name = attribute(raw.node, "name");
    if (raw.parent !== rawSections.node || raw.node.namespaceUri !== SECTION_NS || raw.node.local !== "section" || attribute(raw.node, "id")?.replace(/^[\t\r\n ]+|[\t\r\n ]+$/g, "") !== section.id || name !== section.name) continue;
    bindings.push({ index, ...(name !== undefined ? { baseline: name } : {}), source: {
      part, elementIndex: raw.elementIndex, sourceObjectId: section.id,
      path: `presentation/extLst/ext[@uri="${collection.extensionUri}"]/sectionLst/section[${index + 1}]/@name`,
    } });
  }
  const merge = profile === "merge-v2" || profile === "split-v3";
  if (!profile || bindings.length !== collection.sections.length || children(rawSections.node).length !== bindings.length) return bindings;

  // Transferred raw references must keep their namespace in the destination list.
  const bound: SectionNameBinding[] = [];
  let position = 0, prefix: string | undefined;
  const sections = children(sectionList);
  for (const binding of bindings) {
    await checkpoint();
    const section = sections[binding.index]!, raw = await context.sourceElement(part, section);
    const list = await context.sourceElement(part, children(section)[0]!);
    prefix ??= list.node.prefix;
    if (children(raw.node).length !== children(section).length || list.parent !== raw.node || list.node !== children(raw.node)[0] || list.node.prefix !== prefix ||
        list.node.namespaceUri !== SECTION_NS || list.node.local !== "sldIdLst" ||
        list.node.children.some(n => n.kind !== "element" && (n.kind !== "text" || /[^ \t\r\n]/.test(n.value)))) return bindings;
    const ids: string[] = [], slides = collection.sections[binding.index]!.slides;
    for (const [i, member] of children(list.node).entries()) {
      await checkpoint();
      const id = slides[i]?.id;
      if (id === undefined || inspection.slides[position++]?.id !== id || member.namespaceUri !== SECTION_NS ||
          member.local !== "sldId" || member.prefix !== prefix || member.attributes.length !== 1 ||
          Number(attribute(member, "id")) !== id || member.children.length) return bindings;
      ids.push(`source-slide-${id}`);
    }
    if (ids.length !== slides.length) return bindings;
    // Removing a section discards its wrapper. Never consume an extension,
    // comment, processing instruction or unknown attribute along with it.
    const removable = merge && children(raw.node).length === 1 &&
      raw.node.children.every(n => n.kind === "element" || (n.kind === "text" && !/[^ \t\r\n]/.test(n.value))) &&
      raw.node.attributes.every(a => a.namespaceUri === "http://www.w3.org/2000/xmlns/" || (!a.namespaceUri && (a.local === "id" || a.local === "name"))) &&
      list.node.attributes.every(a => a.namespaceUri === "http://www.w3.org/2000/xmlns/");
    bound.push({ ...binding, members: { listIndex: list.elementIndex, ids, ...(merge ? { removable } : {}), ...(profile === "split-v3" ? { split: true } : {}) } });
  }
  return position === inspection.slides.length ? bound : bindings;
}

/** Keep literal attribute edits distinct from the behavior of native applications. */
export function sectionNameWarnings(edits: readonly { binding: SectionNameBinding; value?: string }[] = []): ImportDiagnostic[] {
  return edits.flatMap(({ binding, value }) => value ? [] : [{
    severity: "warning" as const,
    source: binding.source,
    code: value === undefined ? "save-section-name-absent" : "save-section-name-empty",
    message: value === undefined
      ? "Removing the section name can trigger PowerPoint repair. Use a nonempty name for reliable display."
      : "PowerPoint may replace an empty section name with a localized title on save.",
  }]);
}
