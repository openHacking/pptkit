import type { GeneratedAttributePolicy } from "../comparison/compare-packages.js";
import { ROOT_NAMESPACES } from "../presentation/inspect.js";
import { SECTION_NS, isSectionExtension } from "../presentation/sections.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { PptxInspection } from "../types/structure.js";
import type { XmlAttribute, XmlElement } from "../xml/read-xml.js";

/**
 * Old exports could omit native names. Compare the generated baseline without
 * exactly those newly materialized empty attributes. All source tokens, even
 * inactive markup and the original GUIDs and positions, still have to match.
 */
export function materializedSectionNames(inspection: PptxInspection): GeneratedAttributePolicy {
  const collection = inspection.sectionList, p = ROOT_NAMESPACES[inspection.dialect];
  return async (part, document, work) => {
    if (!collection || part !== collection.part || part !== inspection.mainPart) return undefined;
    await work(document.children.length + 1);
    const root = document.children.find((node): node is XmlElement => node.kind === "element");
    if (root?.namespaceUri !== p || root.local !== "presentation") return undefined;
    const sole = async (parent: XmlElement, matches: (node: XmlElement) => boolean) => {
      await work(parent.children.length + 1);
      const found = children(parent).filter(matches);
      return found.length === 1 ? found[0] : undefined;
    };
    const extensions = await sole(root, node => node.namespaceUri === p && node.local === "extLst");
    const ext = extensions && await sole(extensions, node => isSectionExtension(node, p));
    const list = ext && await sole(ext, node => node.namespaceUri === SECTION_NS && node.local === "sectionLst");
    if (!list) return undefined;
    await work(list.children.length + 1);
    const sections = children(list);
    if (sections.length !== collection.sections.length) return undefined;
    const attributes = new Set<XmlAttribute>();
    for (const [index, node] of sections.entries()) {
      await work(node.attributes.length + 1);
      const original = collection.sections[index]!;
      if (node.namespaceUri !== SECTION_NS || node.local !== "section" || !original.id || attribute(node, "id") !== original.id) return undefined;
      if (original.name !== undefined) continue;
      const name = node.attributes.find(a => a.namespaceUri === "" && a.local === "name");
      if (name?.value !== "") return undefined;
      attributes.add(name);
    }
    return attributes.size ? attributes : undefined;
  };
}
