import type { KeywordContent } from "@pptkit/core";
import { CORE_NS, textValue } from "../metadata/xml.js";
import type { structureContext } from "../presentation/structure-context.js";
import { PptxImportError } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";
import type { CoreMetadataBinding } from "./analyze-text-edits.js";

/** Literal text can coalesce in Core. Only value elements have stable ordinal identities. */
export async function bindKeywordValues(
  context: Awaited<ReturnType<typeof structureContext>>, part: string, parent: XmlElement,
  parentIndex: number, content: KeywordContent, maxValues: number, checkpoint: () => Promise<void>,
) {
  const bindings: CoreMetadataBinding[] = [];
  const targets: { segmentIndex: number; elementIndex: number }[] = [];
  let index = 0;
  for (const child of parent.children) {
    await checkpoint();
    if (child.kind !== "element") continue;
    while (content.segments[index]?.kind === "text") index++;
    const segmentIndex = index++, segment = content.segments[segmentIndex];
    if (child.namespaceUri !== CORE_NS || child.local !== "value" || segment?.kind !== "value" || textValue(child, part) !== segment.value)
      throw new PptxImportError("import-unsupported", "Keyword values disagree with the ordered projection.", { part });
    if (!child.children.every(item => item.kind === "text" || item.kind === "cdata")) continue;
    const raw = await context.sourceElement(part, child);
    if (raw.parent !== parent) continue;
    if (targets.length >= maxValues) throw new PptxImportError("import-limit-exceeded", "Keyword values exceed maxReportFindings.", { part });
    targets.push({ segmentIndex, elementIndex: raw.elementIndex });
    bindings.push({ field: "keywords", part, namespace: CORE_NS, local: "value", rootElementIndex: 1,
      elementIndex: raw.elementIndex, baseline: segment.value, keywordValue: { segmentIndex, parentIndex } });
  }
  if (index < content.segments.length && content.segments[index]?.kind === "text") index++;
  if (index !== content.segments.length)
    throw new PptxImportError("import-unsupported", "Projected keyword values have no direct source.", { part });
  return { bindings, targets };
}
