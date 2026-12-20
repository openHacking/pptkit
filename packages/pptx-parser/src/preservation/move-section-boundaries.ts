import { escapeAttribute } from "./replace-xml-relationship-id.js";
import { SECTION_NS } from "../presentation/sections.js";
import type { XmlInspectionOptions } from "../types/xml.js";
import { captureXmlTextSource, encodeXmlSource, XmlSourceEditError } from "./xml-text-source.js";

interface SectionBoundary {
  readonly remove?: boolean;
  readonly sectionIndex: number;
  readonly listIndex: number;
  readonly before: readonly string[];
  readonly after: readonly string[];
}

function conflict(): never {
  throw new XmlSourceEditError("xml-edit-conflict", "Bound section lists do not match their original slide references.");
}

/** Attribute changes may precede this pass. They keep every raw element index stable. */
export async function moveSectionBoundaries(bytes: Uint8Array, edits: readonly SectionBoundary[],
  additions: readonly { sectionIndex: number; listIndex: number; append: boolean; guid: string; name: string; slideIds: readonly string[] }[],
  options: XmlInspectionOptions & { maxOutputBytes: number }, checkpoint: () => Promise<void>): Promise<Uint8Array> {
  const xml = await captureXmlTextSource(bytes, options);
  try {
    const { encoding } = xml.inspection;
    const text = new TextDecoder(encoding, { fatal: true }).decode(bytes);
    let size = bytes.length;
    const references = new Map<string, string>();
    const patches: { start: number; end: number; index: number; edit: Pick<SectionBoundary, "before" | "after">; expand?: string; open?: string; close?: string }[] = [];
    for (const edit of edits) {
      const { listIndex, sectionIndex, before } = edit;
      const list = xml.elements[listIndex - 1];
      if (!list || list.parentElementIndex !== sectionIndex || list.local !== "sldIdLst" || list.namespaceUri !== SECTION_NS) conflict();
      let transferred = 0;
      for (const [index, id] of before.entries()) {
        await checkpoint();
        const child = xml.elements[listIndex + index];
        if (!child || child.parentElementIndex !== list.elementIndex || child.local !== "sldId" ||
            child.namespaceUri !== SECTION_NS || references.has(id)) conflict();
        references.set(id, text.slice(child.outerStart, child.outerEnd));
        if (edit.remove) transferred += encoding === "utf-8" ? new TextEncoder().encode(references.get(id)!).length : (child.outerEnd - child.outerStart) * 2;
        else patches.push({ start: child.outerStart, end: child.outerEnd, index, edit });
      }
      if (edit.remove) {
        const section = xml.elements[sectionIndex - 1];
        if (!section || section.namespaceUri !== SECTION_NS || section.local !== "section" ||
            listIndex !== sectionIndex + 1 || edit.after.length) conflict();
        const { outerStart: start, outerEnd: end } = section;
        size -= (encoding === "utf-8" ? new TextEncoder().encode(text.slice(start, end)).length : (end - start) * 2) - transferred;
        patches.push({ start, end, index: 0, edit });
      } else if (!before.length) {
        const raw = text.slice(list.outerStart, list.outerEnd);
        if (raw.endsWith("/>")) patches.push({ start: list.outerEnd - 2, end: list.outerEnd, index: 0, edit, expand: list.name });
        else {
          const start = list.outerStart + raw.lastIndexOf("</");
          if (start <= list.outerStart) conflict();
          patches.push({ start, end: start, index: 0, edit });
        }
      }
    }
    for (const item of additions) {
      await checkpoint();
      const section = xml.elements[item.sectionIndex - 1], list = xml.elements[item.listIndex - 1];
      if (section?.namespaceUri !== SECTION_NS || section.local !== "section" || list?.parentElementIndex !== item.sectionIndex ||
          list.namespaceUri !== SECTION_NS || list.local !== "sldIdLst") conflict();
      // A prefix declared on the old list need not be in scope at its sibling.
      const prefix = list.name.slice(0, -"sldIdLst".length);
      const ns = prefix ? "xmlns:" + prefix.slice(0, -1) : "xmlns";
      const open = `<${prefix}section ${ns}="${SECTION_NS}" id="${item.guid}" name="${escapeAttribute(item.name)}"><${list.name}>`;
      const close = `</${list.name}></${prefix}section>`;
      size += encoding === "utf-8" ? new TextEncoder().encode(open + close).length : (open.length + close.length) * 2;
      if (size > options.maxOutputBytes) throw new XmlSourceEditError("xml-edit-limit-exceeded", "Section insertion exceeds maxOutputBytes.");
      const start = item.append ? section.outerEnd : section.outerStart;
      patches.push({ start, end: start, index: 0, edit: { before: [], after: item.slideIds }, open, close });
    }
    if (additions.length) patches.sort((a, b) => a.start - b.start || a.end - b.end);
    let cursor = 0;
    const chunks: string[] = [];
    for (const { start, end, index, edit, expand, open, close } of patches) {
      await checkpoint();
      if (start < cursor) conflict();
      chunks.push(text.slice(cursor, start));
      if (open) chunks.push(open);
      if (expand) {
        const extra = `</${expand}>`;
        size += encoding === "utf-8" ? new TextEncoder().encode(extra).length - 1 : (extra.length - 1) * 2;
        chunks.push(">");
      }
      const last = index + 1 >= edit.before.length;
      const stop = last ? edit.after.length : Math.min(index + 1, edit.after.length);
      for (let i = index; i < stop; i++) {
        await checkpoint();
        const id = edit.after[i]!, raw = references.get(id);
        if (!raw) conflict();
        chunks.push(raw);
        references.delete(id);
      }
      if (expand) chunks.push(`</${expand}>`);
      if (close) chunks.push(close);
      cursor = end;
    }
    if (references.size) conflict();
    if (size > options.maxOutputBytes) throw new XmlSourceEditError("xml-edit-limit-exceeded", "Section list output exceeds maxOutputBytes.");
    chunks.push(text.slice(cursor));
    const bom = encoding === "utf-8" ? (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0) : 2;
    return encodeXmlSource(chunks.join(""), encoding, bytes.subarray(0, bom), size);
  } finally { xml.dispose(); }
}
