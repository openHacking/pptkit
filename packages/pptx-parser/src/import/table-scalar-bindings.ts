import type { Box, TableCellStyleInput, TableElementInput } from "@pptkit/core";
import type { structureContext } from "../presentation/structure-context.js";
import { attribute, children } from "../presentation/structure-xml.js";
import type { ImportedTableCellTextLayoutSource, PptxSourceLocation, TableCellTextLayoutField, TableScalarField } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";

const marginAttributes = { left: "marL", right: "marR", top: "marT", bottom: "marB" } as const;
type Side = keyof typeof marginAttributes;
export const tableVerticalAlign = { t: "top", ctr: "middle", b: "bottom" } as const;
export const tableTextDirection = { horz: "horizontal", vert: "rotate90", vert270: "rotate270", eaVert: "eastAsianVertical", mongolianVert: "mongolianVertical", wordArtVert: "stackedVertical", wordArtVertRtl: "stackedVerticalRtl" } as const;
const textLayout = {
  verticalAlign: { attribute: "anchor", values: tableVerticalAlign },
  textDirection: { attribute: "vert", values: tableTextDirection },
} as const;
type TextLayoutValue = ImportedTableCellTextLayoutSource["expected"];
type TableField = TableScalarField | TableCellTextLayoutField;
interface TableBindingSource {
  slideId: string;
  elementId: string;
  namespace: string;
  mainPart: string;
  source: PptxSourceLocation & { elementIndex: number };
  expected: string;
}
export type TableScalarBinding = TableBindingSource & (
  | { field: TableScalarField; baseline: number }
  | { field: TableCellTextLayoutField; baseline: TextLayoutValue }
);

export interface TableScalarCapture {
  margins: boolean;
  gridSize: boolean;
  textLayout: boolean;
  bindings: TableScalarBinding[];
}

function exactTableEmu(value: unknown, kind: TableScalarField["kind"]): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined;
  const emu = Math.round(value * 12700);
  const [min, max] = kind === "margin" ? [0, 2147483647] : [1, 27273042316900];
  return emu >= min && emu <= max && Object.is(emu / 12700, value) ? emu : undefined;
}

export function encodeTableValue(field: TableField, value: unknown): { replacement: string; value: TableScalarBinding["baseline"] } | undefined {
  if (field.kind === "text-layout") {
    const entry = Object.entries(textLayout[field.property].values).find(([, semantic]) => semantic === value);
    return entry && { replacement: entry[0], value: entry[1] };
  }
  const emu = exactTableEmu(value, field.kind);
  return emu === undefined ? undefined : { replacement: String(emu), value: emu / 12700 };
}

export function tableScalarTarget(field: TableField) {
  if (field.kind === "margin") return { local: "tcPr", attribute: marginAttributes[field.side],
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/margin/${field.side}` };
  if (field.kind === "text-layout") return { local: "tcPr", attribute: textLayout[field.property].attribute,
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/${field.property}` };
  if (field.index === undefined) return { local: "ext", attribute: field.axis === "width" ? "cx" : "cy", path: `box/${field.axis}` };
  return field.axis === "width" ? { local: "gridCol", attribute: "w", path: `columns/${field.index}` }
    : { local: "tr", attribute: "h", path: `rows/${field.index}/height` };
}

/** Only a direct source chain and an existing effective value establish a write target. */
export async function tableScalarSource(
  context: Awaited<ReturnType<typeof structureContext>>,
  source: PptxSourceLocation, slideId: string, elementId: string, frame: XmlElement,
  capture: Pick<TableScalarCapture, "margins" | "textLayout">,
  record: (binding: TableScalarBinding) => void,
) {
  const { a, p } = context;
  const raw = (node: XmlElement) => context.sourceElement(source.part, node);
  const roots = (node: XmlElement, ns: string, local: string) => children(node).filter(child => child.namespaceUri === ns && child.local === local);
  const sole = (node: XmlElement, local: string, ns = a) => {
    const matches = roots(node, ns, local);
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
  const bindSource = (field: TableField, target: Awaited<ReturnType<typeof raw>>, effective: XmlElement, baseline: unknown, path: string): TableBindingSource | undefined => {
    const name = tableScalarTarget(field).attribute, expected = attribute(target.node, name);
    const encoded = encodeTableValue(field, baseline)?.replacement;
    if (expected === undefined || encoded === undefined || expected !== attribute(effective, name)) return undefined;
    if (field.kind === "text-layout" ? expected !== encoded : !/^\d{1,14}$/.test(expected) || Number(expected) !== Number(encoded)) return undefined;
    return { slideId, elementId, namespace: a, mainPart: context.entry.mainPart, expected,
      source: { ...source, elementIndex: target.elementIndex, path: `${path}/@${name}` } };
  };
  const makeBinding = (field: TableScalarField, target: Awaited<ReturnType<typeof raw>>, effective: XmlElement, baseline: unknown, path: string): TableScalarBinding | undefined => {
    if (typeof baseline !== "number") return undefined;
    const binding = bindSource(field, target, effective, baseline, path);
    return binding && { ...binding, field, baseline };
  };
  const recordCell = async (cell: XmlElement, rowIndex: number, cellIndex: number, columnIndex: number, style: TableCellStyleInput) => {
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
    const path = `${tablePath}/${row.name}[${rowIndex + 1}]/${cellSource.node.name}[${columnIndex + 1}]/${rawProperties.node.name}[1]`;
    const margin = style.margin;
    if (capture.margins && margin && typeof margin === "object") for (const side of Object.keys(marginAttributes) as Side[]) {
      const binding = makeBinding({ kind: "margin", rowIndex, cellIndex, side }, rawProperties, properties, margin[side], path);
      if (binding) record(binding);
    }
    if (!capture.textLayout) return;
    const bodies = roots(cellSource.node, a, "txBody"), effectiveBodies = roots(cell, a, "txBody");
    if (bodies.length !== effectiveBodies.length || bodies.length > 1) return;
    const body = effectiveBodies[0], rawBody = bodies[0];
    if (body && (await raw(body)).node !== rawBody) return;
    const frames = rawBody ? roots(rawBody, a, "bodyPr") : [], effectiveFrames = body ? roots(body, a, "bodyPr") : [];
    if (frames.length !== effectiveFrames.length || frames.length > 1 ||
      (effectiveFrames[0] && (await raw(effectiveFrames[0])).node !== frames[0])) return;
    for (const property of ["verticalAlign", "textDirection"] as const) {
      const baseline = style[property], frameProperties = frames[0];
      // Legacy text-body declarations can compete with the cell's native property.
      if (baseline === undefined || (frameProperties && attribute(frameProperties, textLayout[property].attribute) !== undefined)) continue;
      const field = { kind: "text-layout", rowIndex, cellIndex, property } as const;
      const binding = bindSource(field, rawProperties, properties, baseline, path);
      if (binding) record({ ...binding, field, baseline });
    }
  };

  const recordGrid = async (box: Box, fields: Pick<TableElementInput, "columns" | "rows">, checkpoint: () => Promise<void>) => {
    const effectiveGraphic = sole(frame, "graphic"), effectiveData = effectiveGraphic && sole(effectiveGraphic, "graphicData");
    const effectiveTable = effectiveData && sole(effectiveData, "tbl");
    const effectiveGrid = effectiveTable && sole(effectiveTable, "tblGrid"), grid = sole(table, "tblGrid");
    const effectiveTransform = sole(frame, "xfrm", p), transform = sole(owner.node, "xfrm", p);
    const effectiveExtent = effectiveTransform && sole(effectiveTransform, "ext"), extent = transform && sole(transform, "ext");
    if (!effectiveTable || !effectiveGrid || !grid || !effectiveExtent || !extent ||
      (await raw(effectiveTable)).node !== table || (await raw(effectiveGrid)).node !== grid) return;
    const extentSource = await raw(effectiveExtent);
    if (extentSource.node !== extent) return;
    const columns = roots(grid, a, "gridCol"), columnsEffective = roots(effectiveGrid, a, "gridCol"), rowsEffective = roots(effectiveTable, a, "tr");
    for (const axis of ["width", "height"] as const) {
      const nodes = axis === "width" ? columns : rows;
      const effective = axis === "width" ? columnsEffective : rowsEffective;
      const count = axis === "width" ? fields.columns.length : fields.rows.length;
      if (count !== nodes.length || count !== effective.length) continue;
      const frameBinding = makeBinding({ kind: "size", axis }, extentSource, effectiveExtent, box[axis],
        `${source.path}/${transform!.name}[1]/${extent.name}[1]`);
      if (!frameBinding) continue;
      const tracks: TableScalarBinding[] = [];
      let sum = 0;
      for (const [index, node] of effective.entries()) {
        await checkpoint();
        const target = await raw(node);
        if (target.node !== nodes[index]) break;
        const path = axis === "width" ? `${tablePath}/${grid.name}[1]` : tablePath;
        const binding = makeBinding({ kind: "size", axis, index }, target, node,
          axis === "width" ? fields.columns[index] : fields.rows[index]?.height,
          `${path}/${target.node.name}[${index + 1}]`);
        if (!binding) break;
        tracks.push(binding);
        sum += Number(binding.expected);
      }
      if (tracks.length !== count || sum !== Number(frameBinding.expected)) continue;
      record(frameBinding);
      for (const binding of tracks) record(binding);
    }
  };
  return { recordCell, recordGrid };
}
