import type { NormalizedPresentation } from "@pptkit/core";
import { PptxImportError, type SaveLoss } from "../types/import.js";

export type AuthoredTimelineLoss = Omit<SaveLoss, "id"> & { documentPath: string; slideId: string };

/** Inventory the authored timing omitted from the expected output without changing the save snapshot. */
export async function rebuildTimelineLosses(
  requested: NormalizedPresentation,
  maxLosses: number,
  checkpoint: () => Promise<void>,
): Promise<{ staticState: NormalizedPresentation; losses: AuthoredTimelineLoss[] }> {
  const losses: AuthoredTimelineLoss[] = [];
  let slides: NormalizedPresentation["slides"] | undefined;
  const record = async (loss: AuthoredTimelineLoss) => {
    await checkpoint();
    if (losses.length >= maxLosses) throw new PptxImportError("save-limit-exceeded", "Rebuild losses exceed maxSaveChanges.");
    losses.push(loss);
  };
  for (const [index, slide] of requested.slides.entries()) {
    await checkpoint();
    if (!slide.eventTimeline) continue;
    const { eventTimeline, ...staticSlide } = slide;
    (slides ??= requested.slides.slice())[index] = staticSlide;
    const documentPath = `slides.${index}.eventTimeline`;
    if (!eventTimeline.source.stages.length) {
      await record({
        feature: "rebuild.authored-event-timeline", documentPath, slideId: slide.id,
        reason: "The authored empty event timeline is omitted.",
        impact: "The rebuilt slide has no authored timeline container.",
      });
    }
    for (const [stageIndex, stage] of eventTimeline.source.stages.entries()) {
      await record({
        feature: "rebuild.authored-event-timeline.stage",
        documentPath: `${documentPath}.stages.${stageIndex}`,
        slideId: slide.id, elementId: stage.target.elementId, stageId: stage.id,
        reason: "The authored timeline stage is omitted from static PPTX output.",
        impact: "The stage's target, trigger and timing are absent from the rebuilt timeline.",
      });
    }
  }
  return { staticState: slides ? { ...requested, slides } : requested, losses };
}
