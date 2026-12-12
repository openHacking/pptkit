import type { TableCellStyleInput } from "@pptkit/core";
import type { structureContext } from "../presentation/structure-context.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { PptxSourceLocation } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";

const marginAttributes = { left: "marL", right: "marR", top: "marT", bottom: "marB" } as const;
type Side = keyof typeof marginAttributes;
export interface TableMarginBinding {
  slideId: string;
  elementId: string;
  rowIndex: number;
  cellIndex: number;
  side: Side;
  namespace: string;
  mainPart: string;
  source: PptxSourceLocation & { elementIndex: number };
  expected: string;
  baseline: number;
}

export function exactTableMargin(value: unknown): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined;
  const emu = Math.round(value * 12700);
  return emu >= 0 && emu <= 2147483647 && Object.is(emu / 12700, value) ? emu : undefined;
}

/** Only a direct source chain and an existing effective inset establish a write target. */
export async function tableMarginRecorder(
  context: Awaited<ReturnType<typeof structureContext>>,
  source: PptxSourceLocation, slideId: string, elementId: string, frame: XmlElement,
  record: (binding: TableMarginBinding) => void,
) {
  const { a, p } = context;
  const raw = (node: XmlElement) => context.sourceElement(source.part, node);
  const roots = (node: XmlElement, ns: string, local: string) => children(node).filter(child => child.namespaceUri === ns && child.local === local);
  const sole = (node: XmlElement, local: string) => {
    const matches = roots(node, a, local);
    return matches.length === 1 ? matches[0] : undefined;
  };
  const owner = await raw(frame);
  if (owner.node.namespaceUri !== p || owner.node.local !== "graphicFrame") return undefined;
  let parent = owner.parent;
  while (parent?.namespaceUri === p && parent.local === "grpSp") parent = (await raw(parent)).parent;
  if (parent?.namespaceUri !== p || parent.local !== "spTree") return undefined;
  const content = (await raw(parent)).parent;
  if (content?.namespaceUri !== p || content.local !== "cSld" || (await raw(content)).parent !== context.rawXml.get(source.part)) return undefined;
  const graphic = sole(owner.node, "graphic"), data = graphic && sole(graphic, "graphicData");
  const table = data && sole(data, "tbl");
  if (!graphic || !data || !table) return undefined;
  const tablePath = `${source.path}/${graphic.name}[1]/${data.name}[1]/${table.name}[1]`;
  const rows = roots(table, a, "tr");
  let lastRow = -1, rawCells: XmlElement[] = [];
  return async (cell: XmlElement, rowIndex: number, cellIndex: number, columnIndex: number, style: TableCellStyleInput) => {
    if (!style.margin || typeof style.margin !== "object") return;
    if (lastRow !== rowIndex) {
      rawCells = rows[rowIndex] ? roots(rows[rowIndex]!, a, "tc") : [];
      lastRow = rowIndex;
    }
    const cellSource = await raw(cell);
    const row = rows[rowIndex];
    if (!row || cellSource.node !== rawCells[columnIndex] || cellSource.parent !== row) return;
    const properties = sole(cell, "tcPr");
    if (!properties) return;
    const rawProperties = await raw(properties);
    if (rawProperties.node !== sole(cellSource.node, "tcPr") || rawProperties.parent !== cellSource.node) return;
    for (const side of Object.keys(marginAttributes) as Side[]) {
      const name = marginAttributes[side], expected = attribute(rawProperties.node, name);
      const baseline = style.margin[side];
      if (expected === undefined || expected !== attribute(properties, name) || !/^\d{1,10}$/.test(expected) ||
        baseline === undefined || exactTableMargin(baseline) !== Number(expected)) continue;
      record({ slideId, elementId, rowIndex, cellIndex, side, namespace: a, mainPart: context.entry.mainPart, expected, baseline,
        source: { ...source, elementIndex: rawProperties.elementIndex,
          path: `${tablePath}/${row.name}[${rowIndex + 1}]/${cellSource.node.name}[${columnIndex + 1}]/${rawProperties.node.name}[1]/@${name}` } });
    }
  };
}

export const tableMarginAttribute = (side: Side): typeof marginAttributes[Side] => marginAttributes[side];
