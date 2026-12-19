import { importPptx } from "@pptkit/pptx-parser";

/** Recolor one complete side or the uniform perimeter of a top-level merged cell. Use six uppercase RGB digits. */
export async function editMergedEdgeColor(
  source: Uint8Array, slideId: string, elementId: string,
  rowIndex: number, cellIndex: number, side: "bottom" | "right" | "top" | "left" | "all", color: string,
) {
  const session = await importPptx(source, {
    projection: "content", editSaveProfile: "text-runs-v3",
    tableCellBorderWidthSaveProfile: "segments-v4", tableCellBorderColorSaveProfile: side === "all" ? "perimeter-rgb-v3" : "edges-rgb-v2",
  });
  try {
    const slide = session.document.slides.find(item => item.id === slideId);
    const element = slide?.elements.find(item => item.id === elementId);
    if (!slide || element?.type !== "table") throw new Error("No matching top-level table.");
    const updated = structuredClone(element);
    const targets = session.report.tableCellEdgeColorSources?.filter(item => {
      const group = item.field.edge;
      return item.slideId === slideId && item.elementId === elementId &&
        group.rowIndex === rowIndex && group.cellIndex === cellIndex &&
        (item.field.uniformPerimeter ? side === "all" : group.side === side);
    });
    if (!targets?.length) throw new Error("No complete shared edge.");
    for (const { field } of targets) {
      // The anchor already represents every perimeter segment in Core.
      if (field.role === "perimeter") continue;
      const cell = updated.rows[field.rowIndex]?.cells[field.cellIndex];
      const line = field.uniformPerimeter && field.role === "merged"
        ? cell?.style?.stroke : cell?.style?.borders?.[field.side];
      if (line?.paint?.type !== "solid") throw new Error("Missing direct color.");
      line.paint.color = color;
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
