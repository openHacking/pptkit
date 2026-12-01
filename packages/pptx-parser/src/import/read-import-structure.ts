import { readStructureFromContext } from "../presentation/read-structure.js";
import type { structureContext } from "../presentation/structure-context.js";
import { PptxImportError } from "../types/import.js";

/** Admit a session using the effective entry and its declared main content type. */
export async function readImportStructure(context: Awaited<ReturnType<typeof structureContext>>) {
  const { kind, macroEnabled, mainPart, mainRelationshipId, suggestedExtension } = context.entry;
  if (kind !== "presentation" || macroEnabled) {
    // Keep the effective root check ahead of admission for mislabeled parts.
    await context.root(mainPart, "presentation");
    throw new PptxImportError(
      "import-unsupported",
      `The .${suggestedExtension} content type is inspection-only. Import sessions require an ordinary presentation (.pptx).`,
      { part: mainPart, relationshipId: mainRelationshipId },
    );
  }
  return readStructureFromContext(context);
}
