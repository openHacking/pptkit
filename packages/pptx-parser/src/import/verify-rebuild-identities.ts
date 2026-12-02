import type { ElementAction, NormalizedElement, NormalizedPresentation, NormalizedTextParagraph } from "@pptkit/core";
import { equalState } from "./state.js";
import { PptxImportError, type PptxRebuildIdentity } from "../types/import.js";

/** Compare ordered Core content after binding rewritten slide, section, drawing and asset IDs. */
export async function verifyRebuildIdentities(
  requested: NormalizedPresentation,
  reopened: NormalizedPresentation,
  limits: { maxSnapshotValues: number; maxSaveChanges: number },
  checkpoint: () => Promise<void>,
): Promise<PptxRebuildIdentity[] | undefined> {
  if (equalState(requested, reopened, limits.maxSnapshotValues)) return [];
  if (requested.slides.length !== reopened.slides.length || requested.assets.length !== reopened.assets.length) return undefined;
  // Default content projection does not establish identity correspondence for shared artwork or timelines.
  if (reopened.masters?.length || reopened.layouts.some(layout => layout.elements.length || layout.placeholders.length) ||
    reopened.slides.some(slide => slide.eventTimeline)) return undefined;

  const report: PptxRebuildIdentity[] = [], slideIds = new Map<string, string>(), requestedSlides = new Set<string>();
  const requestedAssets = new Set(requested.assets.map(asset => asset.id));
  const reopenedAssets = new Map(reopened.assets.map(asset => [asset.id, asset]));
  if (requestedAssets.size !== requested.assets.length || reopenedAssets.size !== reopened.assets.length) return undefined;
  const requestedByOutput = new Map<string, string>(), outputByRequested = new Map<string, string>();
  const bindAsset = (outputId: string | undefined, requestedId: string | undefined) => {
    if (outputId === undefined || requestedId === undefined) return outputId === requestedId;
    if (!reopenedAssets.has(outputId) || !requestedAssets.has(requestedId)) return false;
    if ((requestedByOutput.get(outputId) ?? requestedId) !== requestedId ||
      (outputByRequested.get(requestedId) ?? outputId) !== outputId) return false;
    requestedByOutput.set(outputId, requestedId);
    outputByRequested.set(requestedId, outputId);
    return true;
  };
  const record = (item: PptxRebuildIdentity) => {
    if (item.requestedId === item.outputId) return;
    if (report.length >= limits.maxSaveChanges) throw new PptxImportError("save-limit-exceeded", "Rebuild identity mapping exceeds maxSaveChanges.");
    report.push(item);
  };
  for (const [index, slide] of reopened.slides.entries()) {
    await checkpoint();
    const requestedId = requested.slides[index]!.id;
    if (slideIds.has(slide.id) || requestedSlides.has(requestedId)) return undefined;
    requestedSlides.add(requestedId);
    slideIds.set(slide.id, requestedId);
    record({ kind: "slide", requestedId, outputId: slide.id });
  }

  let missingReference = false;
  const remap = (ids: ReadonlyMap<string, string>, id: string) => {
    const value = ids.get(id);
    if (value === undefined) missingReference = true;
    return value ?? id;
  };
  const action = (owner: { action?: ElementAction }) => {
    if (owner.action?.type === "slide") owner.action = { ...owner.action, slideId: remap(slideIds, owner.action.slideId) };
  };
  const text = async (paragraphs: readonly NormalizedTextParagraph[]) => {
    for (const paragraph of paragraphs) for (const run of paragraph.runs) {
      await checkpoint();
      action(run);
    }
  };

  for (const [index, slide] of reopened.slides.entries()) {
    const expected = requested.slides[index]!, elementIds = new Map<string, string>(), requestedElements = new Set<string>();
    const pending: { output: NormalizedElement[]; input: NormalizedElement[]; index: number }[] = [{ output: slide.elements, input: expected.elements, index: 0 }];
    const ordered: NormalizedElement[] = [];
    while (pending.length) {
      const frame = pending[pending.length - 1]!;
      if (frame.input.length !== frame.output.length) return undefined;
      if (frame.index === frame.output.length) { pending.pop(); continue; }
      await checkpoint();
      const actual = frame.output[frame.index]!, intended = frame.input[frame.index++]!;
      if (actual.type !== intended.type || elementIds.has(actual.id) || requestedElements.has(intended.id)) return undefined;
      elementIds.set(actual.id, intended.id);
      requestedElements.add(intended.id);
      record({ kind: "element", slideId: expected.id, requestedId: intended.id, outputId: actual.id });
      actual.id = intended.id;
      if (actual.type === "image" && intended.type === "image") {
        if (!bindAsset(actual.assetId, intended.assetId)) return undefined;
        actual.assetId = intended.assetId;
      } else if (actual.type === "audio" && intended.type === "audio") {
        if (!bindAsset(actual.audioAssetId, intended.audioAssetId) || !bindAsset(actual.posterAssetId, intended.posterAssetId)) return undefined;
        actual.audioAssetId = intended.audioAssetId;
        if (intended.posterAssetId !== undefined) actual.posterAssetId = intended.posterAssetId;
      } else if (actual.type === "video" && intended.type === "video") {
        if (!bindAsset(actual.videoAssetId, intended.videoAssetId) || !bindAsset(actual.posterAssetId, intended.posterAssetId)) return undefined;
        actual.videoAssetId = intended.videoAssetId;
        if (intended.posterAssetId !== undefined) actual.posterAssetId = intended.posterAssetId;
      }
      ordered.push(actual);
      if (actual.type === "group" && intended.type === "group") pending.push({ output: actual.children, input: intended.children, index: 0 });
    }
    slide.id = expected.id;
    for (const element of ordered) {
      await checkpoint();
      action(element);
      if (element.type === "connector") {
        if ("elementId" in element.start) element.start = { ...element.start, elementId: remap(elementIds, element.start.elementId) };
        if ("elementId" in element.end) element.end = { ...element.end, elementId: remap(elementIds, element.end.elementId) };
      } else if (element.type === "text") await text(element.content);
      else if (element.type === "shape" && element.text) await text(element.text.content);
      else if (element.type === "table") for (const row of element.rows) for (const cell of row.cells) await text(cell.content);
    }
    await text(slide.notes);
    if (slide.readingOrder) slide.readingOrder = slide.readingOrder.map(scope => ({
      ...(scope.groupId === undefined ? {} : { groupId: remap(elementIds, scope.groupId) }),
      elementIds: scope.elementIds.map(id => remap(elementIds, id)),
    }));
  }
  if (reopened.sections && requested.sections) {
    if (reopened.sections.length !== requested.sections.length) return undefined;
    const sections: NonNullable<NormalizedPresentation["sections"]> = [];
    for (const [index, section] of reopened.sections.entries()) {
      await checkpoint();
      const expected = requested.sections[index]!;
      record({ kind: "section", requestedId: expected.id, outputId: section.id });
      sections.push({ ...section, id: expected.id, slideIds: section.slideIds.map(id => remap(slideIds, id)) });
    }
    reopened.sections = sections;
  }
  const assets: NormalizedPresentation["assets"] = [];
  for (const requestedId of requestedAssets) {
    await checkpoint();
    const outputId = outputByRequested.get(requestedId) ?? requestedId;
    if (!bindAsset(outputId, requestedId)) return undefined;
    assets.push({ ...reopenedAssets.get(outputId)!, id: requestedId });
    record({ kind: "asset", requestedId, outputId });
  }
  reopened.assets = assets;
  return !missingReference && equalState(requested, reopened, limits.maxSnapshotValues) ? report : undefined;
}
