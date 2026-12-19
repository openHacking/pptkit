import { importPptx } from "@pptkit/pptx-parser";

/** Edit one visible segment on an imported top-level table. Width is in points. */
export async function editSegmentWidth(
  source: Uint8Array, slideId: string, elementId: string, rowIndex: number, cellIndex: number,
  side: "left" | "right" | "top" | "bottom", index: number, width: number,
) {
  const session = await importPptx(source, {
    projection: "content", editSaveProfile: "text-runs-v3",
    tableCellBorderWidthSaveProfile: "segments-v4",
  });
  try {
    const slide = session.document.slides.find(item => item.id === slideId);
    const element = slide?.elements.find(item => item.id === elementId);
    if (!slide || element?.type !== "table") throw new Error("No matching top-level table.");
    const field = session.report.tableCellBorderWidthSources?.find(item => {
      const segment = item.field.segmentOf;
      return item.slideId === slideId && item.elementId === elementId && segment?.role === "facing" &&
        segment.rowIndex === rowIndex && segment.cellIndex === cellIndex && segment.side === side && segment.index === index;
    })?.field;
    if (!field) throw new Error("No matching segment.");
    const updated = structuredClone(element);
    const line = updated.rows[field.rowIndex]?.cells[field.cellIndex]?.style?.borders?.[field.side];
    if (!line) throw new Error("Missing facing border.");
    line.width = width;
    slide.replaceElement(element.id, updated);
    const prepared = await session.prepareSave({ mode: "edit" });
    if (prepared.status !== "ready") throw new Error(prepared.report.diagnostics.map(item => item.message).join("\n"));
    return await session.save(prepared.plan);
  } finally {
    session.dispose();
  }
}
