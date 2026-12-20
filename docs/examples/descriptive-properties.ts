import { importPptx } from "@pptkit/pptx-parser";

export async function updateReviewProperties(bytes: Uint8Array, manager: string, templateName: string) {
  const session = await importPptx(bytes, {
    projection: "content",
    metadataSaveProfile: "extended-descriptive-v19",
  });
  try {
    const doc = session.document;
    if (!doc.setMetadata) throw new Error("Metadata editing is unavailable.");
    doc.setMetadata({ ...doc.metadata, manager, templateName });
    const prepared = await session.prepareSave({ mode: "edit" });
    if (prepared.status === "blocked") return prepared;
    return await session.save(prepared.plan);
  } finally {
    session.dispose();
  }
}
