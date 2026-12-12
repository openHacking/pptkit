import type { SourceXmlOmissionPolicy } from "../comparison/compare-packages.js";
import { MCE } from "../compatibility/configuration.js";
import { OFFICE_RELATIONSHIP_NAMESPACES, ROOT_NAMESPACES } from "../presentation/inspect.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { PptxInspection } from "../types/structure.js";
import type { SaveLoss } from "../types/import.js";
import type { XmlAttribute, XmlElement } from "../xml/read-xml.js";
import { redundantMediaContentType, type MediaSource } from "./media-content-type.js";

type Effect = { node: XmlElement; name: "glow" | "softEdge" };
type Work = (units: number) => Promise<void>;
type LocatedElement = { node: XmlElement; path: string };
type SlideLosses = {
  readonly elements: Map<XmlElement, number>;
  readonly attributes: Set<XmlAttribute>;
  add(feature: string, path: string, sourceObjectId: string, reason: string, impact: string, relationshipId?: string): Promise<void>;
};
const hasCompatibilityRule = (node: XmlElement) => node.attributes.some(attr => attr.namespaceUri === MCE);
const sole = (parent: XmlElement, namespaceUri: string, local: string): XmlElement | undefined => {
  const matches = children(parent).filter(node => node.namespaceUri === namespaceUri && node.local === local);
  return matches.length === 1 ? matches[0] : undefined;
};
const located = (parent: LocatedElement, node: XmlElement, index = 1): LocatedElement => ({ node, path: `${parent.path}/${node.name}[${index}]` });
const plainSrgb = (node: XmlElement, a: string): boolean => node.namespaceUri === a && node.local === "srgbClr" &&
  node.attributes.length === 1 && node.children.length === 0 && /^[0-9A-Fa-f]{6}$/.test(attribute(node, "val") ?? "");

/** Admit named local properties only at their raw slide locations. */
export function slideXmlOmissions(inspection: PptxInspection, record: (loss: Omit<SaveLoss, "id">) => void, media: readonly MediaSource[] = []): SourceXmlOmissionPolicy {
  const slideParts = new Set(inspection.slides.map(slide => slide.part));
  const p = ROOT_NAMESPACES[inspection.dialect];
  const a = inspection.dialect === "strict" ? "http://purl.oclc.org/ooxml/drawingml/main" : "http://schemas.openxmlformats.org/drawingml/2006/main";
  const r = OFFICE_RELATIONSHIP_NAMESPACES[inspection.dialect];
  const mediaLocations = new Map<string, MediaSource>();
  for (const item of media) {
    if (item.relationshipAttribute !== "link" || !item.source.path) continue;
    mediaLocations.set(JSON.stringify([item.source.part, item.source.path]), item);
  }
  return async (part, document, work) => {
    if (!slideParts.has(part)) return undefined;
    const root = document.children.find((node): node is XmlElement => node.kind === "element");
    if (!root || root.namespaceUri !== p || root.local !== "sld") return undefined;
    const content = sole(root, p, "cSld");
    const tree = content && sole(content, p, "spTree");
    if (!content || !tree || hasCompatibilityRule(root) || hasCompatibilityRule(content)) return undefined;

    const pending = [{ node: tree, path: `/${root.name}[1]/${content.name}[1]/${tree.name}[1]` }];
    const losses: Omit<SaveLoss, "id">[] = [];
    const omit: SlideLosses = {
      elements: new Map(),
      attributes: new Set(),
      async add(feature, path, sourceObjectId, reason, impact, relationshipId) {
        await work(path.length + sourceObjectId.length);
        losses.push({ feature, source: { part, path, sourceObjectId, ...(relationshipId === undefined ? {} : { relationshipId }) }, reason, impact });
      },
    };
    while (pending.length) {
      const owner = pending.pop()!;
      const { node, path } = owner;
      await work(1 + node.children.length + node.attributes.length + path.length);
      if (node.namespaceUri !== p || hasCompatibilityRule(node)) continue;
      if (node.local === "spTree" || node.local === "grpSp") {
        const counts = new Map<string, number>();
        const drawings = children(node).filter(child => child.namespaceUri === p &&
          (child.local === "sp" || child.local === "grpSp" || child.local === "pic" && mediaLocations.size > 0)).map(child => {
          const index = (counts.get(child.local) ?? 0) + 1;
          counts.set(child.local, index);
          return located(owner, child, index);
        });
        for (let index = drawings.length - 1; index >= 0; index--) pending.push(drawings[index]!);
        continue;
      }
      const nonvisual = sole(node, p, node.local === "pic" ? "nvPicPr" : "nvSpPr");
      const identity = nonvisual && sole(nonvisual, p, "cNvPr");
      const sourceObjectId = identity && attribute(identity, "id");
      if (!nonvisual || !identity || !sourceObjectId || [nonvisual, identity].some(hasCompatibilityRule)) continue;
      if (node.local === "pic") {
        const application = sole(nonvisual, p, "nvPr");
        if (application && !hasCompatibilityRule(application)) {
          const location = located(located(owner, nonvisual), application);
          await mediaContentType(location, part, sourceObjectId, a, r, mediaLocations, omit, work);
        }
        continue;
      }
      const properties = sole(node, p, "spPr");
      if (properties && !hasCompatibilityRule(properties)) {
        await shapeEffects(located(owner, properties), sourceObjectId, a, omit, work);
      }
      const body = sole(node, p, "txBody");
      if (body && !hasCompatibilityRule(body)) await textRunProperties(located(owner, body), sourceObjectId, a, omit, work);
    }
    return losses.length ? { omit, accept: () => { for (const loss of losses) record(loss); } } : undefined;
  };
}

async function mediaContentType(owner: LocatedElement, part: string, sourceObjectId: string, a: string, r: string,
  media: ReadonlyMap<string, MediaSource>, omit: SlideLosses, work: Work) {
  await work(owner.node.children.length);
  const declarations = children(owner.node).filter(node => node.namespaceUri === a && (node.local === "audioFile" || node.local === "videoFile"));
  const [declaration] = declarations;
  if (declarations.length !== 1 || !declaration || hasCompatibilityRule(declaration)) return;
  const { path } = located(owner, declaration);
  await work(path.length + declaration.attributes.length);
  const item = media.get(JSON.stringify([part, path]));
  if (item?.source.sourceObjectId !== sourceObjectId) return;
  const hint = redundantMediaContentType(declaration, r, item);
  if (!hint) return;
  await work(hint.value.length);
  omit.attributes.add(hint);
  await omit.add("rebuild.media.content-type-hint", `${path}/@${hint.name}`, sourceObjectId,
    "The source media declaration's explicit content type hint is omitted.",
    "The regenerated source baseline retains the embedded media's OPC content type and relationships.", item.relationshipId);
}

async function shapeEffects(properties: LocatedElement, sourceObjectId: string, a: string, omit: SlideLosses, work: Work) {
  await work(properties.node.children.length);
  const list = sole(properties.node, a, "effectLst");
  if (!list || children(properties.node).some(child => child.namespaceUri === a && child.local === "effectDag")) return;
  const effects = await localEffects(list, a, work);
  if (!effects) return;
  // A validated glow has one color child. A validated soft edge has no children.
  omit.elements.set(list, 1 + effects.reduce((size, effect) => size + (effect.name === "glow" ? 2 : 1), 0));
  const effectList = located(properties, list);
  for (const effect of effects) {
    await omit.add(`rebuild.shape-effect.${effect.name}`, located(effectList, effect.node).path, sourceObjectId,
      effect.name === "glow" ? "The source shape's explicit glow is omitted." : "The source shape's explicit soft edge is omitted.",
      "The rebuilt shape's appearance may change.");
  }
}

async function localEffects(list: XmlElement, a: string, work: Work): Promise<Effect[] | undefined> {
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
      if (colors.length !== 1 || !color || !plainSrgb(color, a)) return undefined;
    }
    result.push({ node, name: node.local });
  }
  return result;
}

const runAttributeLabels = {
  baseline: "baseline shift",
  cap: "capitalization",
  kern: "kerning threshold",
  spc: "character spacing",
};

function validRunAttribute(attribute: XmlAttribute): attribute is XmlAttribute & { local: keyof typeof runAttributeLabels } {
  const { local, value, namespaceUri } = attribute;
  if (namespaceUri !== "" || !Object.hasOwn(runAttributeLabels, local)) return false;
  if (local === "cap") return value === "none" || value === "small" || value === "all";
  if (!/^[+-]?\d{1,10}$/.test(value)) return false;
  const number = Number(value);
  if (local === "baseline") return number >= -2147483648 && number <= 2147483647;
  return number >= (local === "kern" ? 0 : -400000) && number <= 400000;
}

async function textRunProperties(body: LocatedElement, sourceObjectId: string, a: string, omit: SlideLosses, work: Work) {
  const impact = "The rebuilt text's appearance may change.";
  await work(body.node.children.length);
  let paragraphIndex = 0;
  for (const paragraph of children(body.node)) {
    if (paragraph.namespaceUri !== a || paragraph.local !== "p") continue;
    const owner = located(body, paragraph, ++paragraphIndex);
    await work(paragraph.children.length + paragraph.attributes.length + owner.path.length);
    if (hasCompatibilityRule(paragraph)) continue;
    let runIndex = 0;
    for (const run of children(paragraph)) {
      if (run.namespaceUri !== a || run.local !== "r") continue;
      const runLocation = located(owner, run, ++runIndex);
      await work(run.children.length + run.attributes.length + runLocation.path.length);
      if (hasCompatibilityRule(run)) continue;
      const properties = sole(run, a, "rPr"), text = sole(run, a, "t");
      if (!properties || !text || hasCompatibilityRule(properties) || hasCompatibilityRule(text)) continue;
      const propertyLocation = located(runLocation, properties);
      await work(properties.children.length + properties.attributes.length);
      for (const attribute of [...properties.attributes].sort((left, right) => left.name < right.name ? -1 : left.name > right.name ? 1 : 0)) {
        await work(attribute.name.length + attribute.value.length);
        if (!validRunAttribute(attribute)) continue;
        omit.attributes.add(attribute);
        await omit.add(`rebuild.text-run.${attribute.local}`, `${propertyLocation.path}/@${attribute.name}`, sourceObjectId,
          `The source text run's explicit ${runAttributeLabels[attribute.local]} is omitted.`, impact);
      }
      const outline = sole(properties, a, "ln");
      if (outline && children(properties)[0] === outline && await simpleTextOutline(outline, a, work)) {
        omit.elements.set(outline, 3);
        await omit.add("rebuild.text-run.outline", located(propertyLocation, outline).path, sourceObjectId,
          "The source text run's explicit glyph outline is omitted.", impact);
      }
      const highlight = sole(properties, a, "highlight");
      if (!highlight || highlight.attributes.length || highlight.children.length !== 1) continue;
      const [color] = highlight.children;
      if (color?.kind !== "element" || !plainSrgb(color, a)) continue;
      omit.elements.set(highlight, 2);
      await omit.add("rebuild.text-run.highlight", located(propertyLocation, highlight).path, sourceObjectId,
        "The source text run's explicit highlight is omitted.", impact);
    }
  }
}

async function simpleTextOutline(outline: XmlElement, a: string, work: Work): Promise<boolean> {
  if (outline.attributes.length !== 1 || outline.children.length !== 1) return false;
  const width = attribute(outline, "w");
  if (width === undefined) return false;
  await work(width.length);
  if (!/^\d{1,8}$/.test(width) || Number(width) > 20116800) return false;
  const [fill] = outline.children;
  if (fill?.kind !== "element" || fill.namespaceUri !== a || fill.local !== "solidFill" ||
    fill.attributes.length || fill.children.length !== 1) return false;
  const [color] = fill.children;
  if (color?.kind !== "element") return false;
  await work(attribute(color, "val")?.length ?? 0);
  return plainSrgb(color, a);
}
