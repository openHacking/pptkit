import { inspectPptxPartTitles, type PartTitleInventory } from "@pptkit/pptx-parser";

export async function titleGroups(bytes: Uint8Array) {
  const result: PartTitleInventory = await inspectPptxPartTitles(bytes);
  const { headings, titles } = result;
  if (result.pairing !== "matched" || headings.status !== "read" || titles.status !== "read") return undefined;
  let offset = 0;
  return headings.items.map(({ label, count }) => {
    const group = titles.items.slice(offset, offset + count);
    offset += count;
    return { label, titles: group };
  });
}
