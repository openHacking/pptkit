import { importPptx } from "@pptkit/pptx-parser";

export async function markApproved(source: Uint8Array) {
  const session = await importPptx(source, {
    projection: "content",
    metadataSaveProfile: "core-properties-v18",
  });
  try {
    if (!session.document.setMetadata) throw new Error("Metadata editing is unavailable.");
    session.document.setMetadata({
      ...session.document.metadata,
      contentStatus: "Approved",
      version: "02.00",
    });
    const prepared = await session.prepareSave({ mode: "edit" });
    if (prepared.status === "blocked") return prepared;
    return await session.save(prepared.plan);
  } finally {
    session.dispose();
  }
}
