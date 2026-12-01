import type { SourceXmlOmissionPolicy } from "../comparison/compare-packages.js";
import { MCE } from "../compatibility/configuration.js";
import { ROOT_NAMESPACES } from "../presentation/inspect.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { PptxInspection } from "../types/structure.js";
import type { SaveLoss } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";

type Effect = { node: XmlElement; name: "glow" | "softEdge" };
const hasCompatibilityRule = (node: XmlElement) => node.attributes.some(attr => attr.namespaceUri === MCE);
const sole = (parent: XmlElement, namespaceUri: string, local: string): XmlElement | undefined => {
  const matches = children(parent).filter(node => node.namespaceUri === namespaceUri && node.local === local);
  return matches.length === 1 ? matches[0] : undefined;
};

/** A closed profile for local effects without object references, MCE, foreign payloads or inheritance inputs. */
export function shapeEffectOmissions(inspection: PptxInspection, record: (loss: Omit<SaveLoss, "id">) => void): SourceXmlOmissionPolicy {
  const slideParts = new Set(inspection.slides.map(slide => slide.part));
  const p = ROOT_NAMESPACES[inspection.dialect];
  const a = inspection.dialect === "strict" ? "http://purl.oclc.org/ooxml/drawingml/main" : "http://schemas.openxmlformats.org/drawingml/2006/main";
  return async (part, document, work) => {
    if (!slideParts.has(part)) return undefined;
    const root = document.children.find((node): node is XmlElement => node.kind === "element");
    if (!root || root.namespaceUri !== p || root.local !== "sld") return undefined;
    const content = sole(root, p, "cSld");
    const tree = content && sole(content, p, "spTree");
    if (!content || !tree || hasCompatibilityRule(root) || hasCompatibilityRule(content)) return undefined;

    const pending = [{ node: tree, path: `/${root.name}[1]/${content.name}[1]/${tree.name}[1]` }];
    const omit = new Map<XmlElement, number>();
    const losses: Omit<SaveLoss, "id">[] = [];
    while (pending.length) {
      const { node, path } = pending.pop()!;
      await work(1 + node.children.length + node.attributes.length + path.length);
      if (node.namespaceUri !== p || hasCompatibilityRule(node)) continue;
      if (node.local === "spTree" || node.local === "grpSp") {
        const counts = new Map<string, number>();
        const drawings = children(node).filter(child => child.namespaceUri === p && (child.local === "sp" || child.local === "grpSp")).map(child => {
          const index = (counts.get(child.local) ?? 0) + 1;
          counts.set(child.local, index);
          return { node: child, path: `${path}/${child.name}[${index}]` };
        });
        for (let index = drawings.length - 1; index >= 0; index--) pending.push(drawings[index]!);
        continue;
      }
      if (node.local !== "sp") continue;
      const properties = sole(node, p, "spPr");
      const nonvisual = sole(node, p, "nvSpPr");
      const identity = nonvisual && sole(nonvisual, p, "cNvPr");
      const sourceObjectId = identity && attribute(identity, "id");
      if (!nonvisual || !identity || !sourceObjectId || !properties ||
        [nonvisual, identity, properties].some(hasCompatibilityRule)) continue;
      await work(properties.children.length);
      const list = sole(properties, a, "effectLst");
      if (!list || children(properties).some(child => child.namespaceUri === a && child.local === "effectDag")) continue;
      const effects = await localEffects(list, a, work);
      if (!effects) continue;
      // A validated glow has one color child. A validated soft edge has no children.
      omit.set(list, 1 + effects.reduce((size, effect) => size + (effect.name === "glow" ? 2 : 1), 0));
      for (const effect of effects) {
        const effectPath = `${path}/${properties.name}[1]/${list.name}[1]/${effect.node.name}[1]`;
        await work(effectPath.length + sourceObjectId.length);
        losses.push({
          feature: `rebuild.shape-effect.${effect.name}`,
          source: { part, path: effectPath, sourceObjectId },
          reason: effect.name === "glow" ? "The source shape's explicit glow is omitted." : "The source shape's explicit soft edge is omitted.",
          impact: "The rebuilt shape's appearance may change.",
        });
      }
    }
    return omit.size ? { omit, accept: () => { for (const loss of losses) record(loss); } } : undefined;
  };
}

async function localEffects(list: XmlElement, a: string, work: (units: number) => Promise<void>): Promise<Effect[] | undefined> {
  const onlyElements = async (node: XmlElement) => {
    for (const child of node.children) {
      await work(1 + ("value" in child ? child.value.length : 0));
      if (child.kind !== "element" && (child.kind !== "text" || !/^[\t\r\n ]*$/.test(child.value))) return false;
    }
    return true;
  };
  const effects = children(list);
  if (list.attributes.length || effects.length < 1 || effects.length > 2 || !await onlyElements(list)) return undefined;
  if (effects.length === 2 && (effects[0]!.local !== "glow" || effects[1]!.local !== "softEdge")) return undefined;
  const result: Effect[] = [];
  for (const node of effects) {
    if (node.namespaceUri !== a || node.local !== "glow" && node.local !== "softEdge" || node.attributes.length !== 1 || !await onlyElements(node)) return undefined;
    const radius = attribute(node, "rad");
    if (radius === undefined || !/^\d{1,14}$/.test(radius) || Number(radius) > 27273042316900) return undefined;
    const colors = children(node);
    if (node.local === "softEdge" && colors.length) return undefined;
    if (node.local === "glow") {
      const [color] = colors;
      if (colors.length !== 1 || !color || color.namespaceUri !== a || color.local !== "srgbClr" ||
        color.attributes.length !== 1 || color.children.length ||
        !/^[0-9A-Fa-f]{6}$/.test(attribute(color, "val") ?? "")) return undefined;
    }
    result.push({ node, name: node.local });
  }
  return result;
}
