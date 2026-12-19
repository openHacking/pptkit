import { importPptx } from "@pptkit/pptx-parser";

/** Update one shared edge of a top-level imported table. Width is in points. */
export async function editSharedTableWidth(
  source: Uint8Array, slideId: string, elementId: string,
  rowIndex: number, cellIndex: number, side: "bottom" | "right", width: number,
) {
  const session = await importPptx(source, {
    projection: "content", editSaveProfile: "text-runs-v3",
    tableCellBorderWidthSaveProfile: "adjacent-v5",
  });
  try {
    const slide = session.document.slides.find(item => item.id === slideId);
    const element = slide?.elements.find(item => item.id === elementId);
    if (!slide || element?.type !== "table") throw new Error("No matching top-level table.");
    const updated = structuredClone(element);
    const targets = session.report.tableCellBorderWidthSources?.filter(item => {
      const group = item.field.sharedEdge;
      return item.slideId === slideId && item.elementId === elementId &&
        group?.rowIndex === rowIndex && group.cellIndex === cellIndex && group.side === side;
    });
    if (!targets?.length) throw new Error("No complete shared edge.");
    for (const { field } of targets) {
      // Each adjacent owner uses its first physical slot. Older groups use the anchor.
      if (field.sharedEdge?.adjacent
        ? field.mergedAnchor || (field.segmentIndex ?? 0) !== 0
        : field.segmentIndex !== undefined) continue;
      const cell = updated.rows[field.rowIndex]?.cells[field.cellIndex];
      const line = cell?.style?.borders?.[field.side];
      if (!line) throw new Error("Missing direct border.");
      line.width = width;
    }
    slide.replaceElement(element.id, updated);
    const prepared = await session.prepareSave({ mode: "edit" });
    if (prepared.status !== "ready") {
      throw new Error(prepared.report.diagnostics.map(item => item.message).join("\n"));
    }
    return await session.save(prepared.plan);
  } finally {
    session.dispose();
  }
}
