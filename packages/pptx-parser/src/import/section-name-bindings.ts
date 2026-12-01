import { SECTION_NS, isSectionExtension } from "../presentation/sections.js";
import type { structureContext } from "../presentation/structure-context.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { PptxSourceLocation } from "../types/import.js";
import type { PptxInspection } from "../types/structure.js";

export interface SectionNameBinding {
  readonly index: number;
  readonly baseline?: string;
  readonly source: PptxSourceLocation & { readonly part: string; readonly elementIndex: number; readonly sourceObjectId: string };
}

/** Only bind sections whose effective ancestry is also direct in the raw source. */
export async function bindSectionNames(
  context: Awaited<ReturnType<typeof structureContext>>, inspection: PptxInspection, checkpoint: () => Promise<void>,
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
  return bindings;
}
