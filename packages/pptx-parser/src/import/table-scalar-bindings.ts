import type { Box, TableCellStyleInput, TableElementInput } from "@pptkit/core";
import type { structureContext } from "../presentation/structure-context.js";
import { attribute, children } from "../presentation/structure-xml.js";
import { PptxImportError } from "../types/import.js";
import type { ImportedTableCellTextLayoutSource, PptxSourceLocation, TableCellBorderColorField, TableCellEdgeColorField, TableCellBorderWidthField, TableCellFillField, TableCellTextLayoutField, TableScalarField } from "../types/import.js";
import type { XmlElement } from "../xml/read-xml.js";

const marginAttributes = { left: "marL", right: "marR", top: "marT", bottom: "marB" } as const;
export const borderNames = { left: "lnL", right: "lnR", top: "lnT", bottom: "lnB" } as const;
type SharedEdge = NonNullable<TableCellBorderWidthField["sharedEdge"]>;
type ColorEdge = { edge: TableCellEdgeColorField["edge"]; color: string };
type SegmentLink = { merge: TableMerge; side: Side; index: number; key: string; extra: boolean };
export type TableMerge = {
  row: number; column: number; rows: number; columns: number; cellIndex: number;
  blockedSides?: Set<Side>;
  colorEdges?: Partial<Record<Side, ColorEdge>>;
  sharedEdges?: Partial<Record<Side, SharedEdge>>;
  segmentLinks?: Partial<Record<Side, SegmentLink>>;
  segmentHints?: Set<Side>;
};
type Side = keyof typeof marginAttributes;
export const tableVerticalAlign = { t: "top", ctr: "middle", b: "bottom" } as const;
export const tableTextDirection = { horz: "horizontal", vert: "rotate90", vert270: "rotate270", eaVert: "eastAsianVertical", mongolianVert: "mongolianVertical", wordArtVert: "stackedVertical", wordArtVertRtl: "stackedVerticalRtl" } as const;
const textLayout = {
  verticalAlign: { attribute: "anchor", values: tableVerticalAlign },
  textDirection: { attribute: "vert", values: tableTextDirection },
} as const;
type TextLayoutValue = ImportedTableCellTextLayoutSource["expected"];
const textLayoutValues = new Set<unknown>([...Object.values(tableVerticalAlign), ...Object.values(tableTextDirection)]);
export const isTableTextLayoutValue = (value: unknown): value is TextLayoutValue => textLayoutValues.has(value);
type TableField = TableCellEdgeColorField | TableCellBorderColorField | TableCellBorderWidthField | TableScalarField | TableCellTextLayoutField | TableCellFillField;
interface TableBindingSource {
  slideId: string;
  elementId: string;
  namespace: string;
  mainPart: string;
  source: PptxSourceLocation & { elementIndex: number };
  expected: string;
}
type BorderBinding = TableBindingSource & { field: TableCellBorderWidthField; baseline: number; rgb?: TableBindingSource };
export type TableScalarBinding = TableBindingSource & (
  | { field: TableCellBorderColorField; baseline: string; widthBinding: BorderBinding }
  | { field: TableCellEdgeColorField; baseline: string }
  | BorderBinding
  | { field: TableScalarField; baseline: number }
  | { field: TableCellTextLayoutField; baseline: TextLayoutValue }
  | { field: TableCellFillField; baseline: string | number }
);

export interface TableScalarCapture {
  margins: boolean;
  gridSize: boolean;
  textLayout: boolean;
  fill: boolean;
  borderWidth: boolean;
  borderColor?: boolean;
  uniformColors?: boolean;
  mergedBorders: boolean;
  sharedBorders: boolean | "segments" | "colors" | "adjacent";
  /** During candidate validation only, retain direct sources even when the four sides now share a stroke. */
  verifyCollapsedBorders?: boolean;
  bindings: TableScalarBinding[];
}

function exactTableEmu(value: unknown, kind: TableScalarField["kind"] | "border-width"): number | undefined {
  if (typeof value !== "number" || !Number.isFinite(value)) return undefined;
  const emu = Math.round(value * 12700);
  const [min, max] = kind === "border-width" ? [0, 20116800] : kind === "margin" ? [0, 2147483647] : [1, 27273042316900];
  return emu >= min && emu <= max && Object.is(emu / 12700, value) ? emu : undefined;
}

export function encodeTableValue(field: TableField, value: unknown, expected: string): { replacement: string; value: TableScalarBinding["baseline"] } | undefined {
  if (field.kind === "text-layout") {
    const entry = Object.entries(textLayout[field.property].values).find(([, semantic]) => semantic === value);
    return entry && { replacement: entry[0], value: entry[1] };
  }
  if (field.kind === "edge-color" || field.kind === "border-color" || field.kind === "fill" && field.property === "color") {
    return typeof value === "string" && /^[0-9A-F]{6}$/.test(value) ? { replacement: value, value } : undefined;
  }
  if (field.kind === "fill") {
    if (typeof value !== "number" || !Number.isFinite(value) || value < 0 || value > 1) return undefined;
    const units = Math.round(value * 100000), percentage = expected.endsWith("%");
    const percent = units / 1000;
    const replacement = percentage ? `${percent}%` : String(units);
    return Object.is(value, percentage ? percent / 100 : units / 100000) ? { replacement, value } : undefined;
  }
  if (field.kind === "border-width" && field.segmentOf && value === 0) return undefined;
  const emu = exactTableEmu(value, field.kind);
  return emu === undefined ? undefined : { replacement: String(emu), value: emu / 12700 };
}

export function tableScalarTarget(field: TableField) {
  if (field.kind === "edge-color" && field.uniformPerimeter && field.role !== "facing") return { local: "srgbClr", attribute: "val",
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/stroke/paint/color` };
  if (field.kind === "edge-color" || field.kind === "border-color") return { local: "srgbClr", attribute: "val",
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/borders/${field.side}/paint/color` };
  if (field.kind === "border-width") return { local: borderNames[field.segmentOf && field.segmentOf.role !== "facing" ? field.segmentOf.side : field.side], attribute: "w",
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/${field.uniform ? "stroke" : "borders/" + field.side}/width` };
  if (field.kind === "margin") return { local: "tcPr", attribute: marginAttributes[field.side],
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/margin/${field.side}` };
  if (field.kind === "text-layout") return { local: "tcPr", attribute: textLayout[field.property].attribute,
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/${field.property}` };
  if (field.kind === "fill") return { local: field.property === "color" ? "srgbClr" : "alpha", attribute: "val",
    path: `rows/${field.rowIndex}/cells/${field.cellIndex}/style/fill/${field.property}` };
  if (field.index === undefined) return { local: "ext", attribute: field.axis === "width" ? "cx" : "cy", path: `box/${field.axis}` };
  return field.axis === "width" ? { local: "gridCol", attribute: "w", path: `columns/${field.index}` }
    : { local: "tr", attribute: "h", path: `rows/${field.index}/height` };
}

/** Only a direct source chain and an existing effective value establish a write target. */
export async function tableScalarSource(
  context: Awaited<ReturnType<typeof structureContext>>,
  source: PptxSourceLocation, slideId: string, elementId: string, frame: XmlElement,
  capture: Pick<TableScalarCapture, "margins" | "textLayout" | "fill" | "borderWidth" | "borderColor" | "uniformColors" | "mergedBorders" | "sharedBorders" | "verifyCollapsedBorders">,
  maxSegments: number, checkpoint: () => Promise<void>,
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
    if (expected === undefined || expected !== attribute(effective, name)) return undefined;
    const encoded = encodeTableValue(field, baseline, expected)?.replacement;
    if (encoded === undefined) return undefined;
    if (field.kind === "text-layout" && expected !== encoded) return undefined;
    if ((field.kind === "margin" || field.kind === "size" || field.kind === "border-width") && (!/^\d{1,14}$/.test(expected) || Number(expected) !== Number(encoded))) return undefined;
    if (field.kind === "fill" && field.property === "color" && (!/^[0-9a-f]{6}$/i.test(expected) || expected.toUpperCase() !== encoded)) return undefined;
    if (field.kind === "fill" && field.property === "opacity") {
      const percent = expected.endsWith("%");
      if (percent ? !/^\d{1,3}(?:\.\d{1,3})?%$/.test(expected) || Number(expected.slice(0, -1)) !== Number(encoded.slice(0, -1))
        : !/^\d{1,6}$/.test(expected) || Number(expected) !== Number(encoded)) return undefined;
    }
    return { slideId, elementId, namespace: a, mainPart: context.entry.mainPart, expected,
      source: { ...source, elementIndex: target.elementIndex, path: `${path}/@${name}` } };
  };
  const makeBinding = (field: TableScalarField, target: Awaited<ReturnType<typeof raw>>, effective: XmlElement, baseline: unknown, path: string): TableScalarBinding | undefined => {
    if (typeof baseline !== "number") return undefined;
    const binding = bindSource(field, target, effective, baseline, path);
    return binding && { ...binding, field, baseline };
  };
  const directRgb = async (properties: XmlElement, rawProperties: XmlElement, path: string) => {
    const fill = sole(properties, "solidFill"), sourceFill = sole(rawProperties, "solidFill");
    if (!fill || !sourceFill || (await raw(fill)).node !== sourceFill) return;
    const exactAttributes = (node: XmlElement, name?: string) => node.attributes.every(item =>
      item.namespaceUri === "http://www.w3.org/2000/xmlns/" || item.namespaceUri === "" && item.local === name);
    const ordinaryContent = (node: XmlElement) => node.children.every(item => item.kind === "element" ||
      item.kind === "comment" || item.kind === "text" && /^\s*$/.test(item.value));
    if (!exactAttributes(sourceFill) || !ordinaryContent(sourceFill)) return;
    const color = sole(fill, "srgbClr"), sourceColor = sole(sourceFill, "srgbClr");
    if (!color || !sourceColor || children(sourceFill).length !== 1 ||
      !exactAttributes(sourceColor, "val") || !ordinaryContent(sourceColor)) return;
    const colorSource = await raw(color);
    if (colorSource.node !== sourceColor) return;
    const modifiers = children(sourceColor), effectiveModifiers = children(color);
    if (modifiers.length !== effectiveModifiers.length || modifiers.length > 1) return;
    const alpha = modifiers[0], effectiveAlpha = effectiveModifiers[0];
    const alphaSource = effectiveAlpha && await raw(effectiveAlpha);
    if (alpha && (alpha.namespaceUri !== a || alpha.local !== "alpha" || !effectiveAlpha ||
      alphaSource?.node !== alpha || children(alpha).length || !ordinaryContent(alpha) || !exactAttributes(alpha, "val"))) return;
    const colorPath = `${path}/${sourceFill.name}[1]/${sourceColor.name}[1]`;
    return { colorSource, color, colorPath, alpha, effectiveAlpha, alphaSource };
  };
  const recordFill = async (properties: XmlElement, rawProperties: XmlElement, paint: NonNullable<TableCellStyleInput["fill"]>, rowIndex: number, cellIndex: number, path: string) => {
    if (paint.type !== "solid" || typeof paint.color !== "string") return;
    const rgb = await directRgb(properties, rawProperties, path);
    if (!rgb) return;
    const { colorSource, color, colorPath, alpha, effectiveAlpha, alphaSource } = rgb;
    const field = { kind: "fill", rowIndex, cellIndex, property: "color" } as const;
    const colorBinding = bindSource(field, colorSource, color, paint.color, colorPath);
    // A malformed/unsupported explicit alpha also keeps the color unbound.
    if (!colorBinding) return;
    let opacityBinding: TableScalarBinding | undefined;
    if (alpha && effectiveAlpha && alphaSource) {
      const opacity = paint.opacity ?? 1;
      const field = { kind: "fill", rowIndex, cellIndex, property: "opacity" } as const;
      const binding = bindSource(field, alphaSource, effectiveAlpha, opacity, `${colorPath}/${alpha.name}[1]`);
      if (!binding) return;
      opacityBinding = { ...binding, field, baseline: opacity };
    }
    record({ ...colorBinding, field, baseline: paint.color });
    if (opacityBinding) record(opacityBinding);
  };
  const directCell = async (cell: XmlElement, rowIndex: number, columnIndex: number) => {
    if (lastRow !== rowIndex) {
      rawCells = rows[rowIndex] ? roots(rows[rowIndex]!, a, "tc") : [];
      lastRow = rowIndex;
    }
    const cellSource = await raw(cell);
    const row = rows[rowIndex];
    if (!row || cellSource.node !== rawCells[columnIndex] || cellSource.parent !== row) return;
    return { row, cellSource };
  };
  const directProperties = async (cell: XmlElement, rowIndex: number, columnIndex: number, { row, cellSource }: NonNullable<Awaited<ReturnType<typeof directCell>>>) => {
    const properties = sole(cell, "tcPr");
    if (!properties) return;
    const rawProperties = await raw(properties);
    if (rawProperties.node !== sole(cellSource.node, "tcPr") || rawProperties.parent !== cellSource.node) return;
    const path = `${tablePath}/${row.name}[${rowIndex + 1}]/${cellSource.node.name}[${columnIndex + 1}]/${rawProperties.node.name}[1]`;
    return { properties, rawProperties, path };
  };
  const borderRgb = async (line: XmlElement, original: XmlElement, path: string): Promise<TableBindingSource | undefined> => {
    const rgb = await directRgb(line, original, path);
    if (!rgb) return;
    const { colorSource, color, colorPath, alpha, effectiveAlpha } = rgb;
    const expected = attribute(colorSource.node, "val");
    if (!expected || !/^[0-9a-f]{6}$/i.test(expected) || expected !== attribute(color, "val")) return;
    if (alpha) {
      const value = attribute(alpha, "val");
      if (!value || !effectiveAlpha || value !== attribute(effectiveAlpha, "val") ||
        !/^(?:\d{1,6}|\d{1,3}(?:\.\d{1,3})?%)$/.test(value)) return;
    }
    return { slideId, elementId, namespace: a, mainPart: context.entry.mainPart, expected,
      source: { ...source, elementIndex: colorSource.elementIndex, path: `${colorPath}/@val` } };
  };
  const borderBinding = async (owner: NonNullable<Awaited<ReturnType<typeof directProperties>>>, field: TableCellBorderWidthField, width: number) => {
    const { properties, rawProperties, path } = owner;
    const name = borderNames[field.side], line = sole(properties, name), original = sole(rawProperties.node, name);
    if (!line || !original) return;
    const target = await raw(line);
    if (target.node !== original || target.parent !== rawProperties.node) return;
    const linePath = `${path}/${original.name}[1]`;
    const source = bindSource(field, target, line, width, linePath);
    if (!source) return;
    const rgb = capture.borderColor && await borderRgb(line, original, linePath);
    return { ...source, field, baseline: width, ...(rgb ? { rgb } : {}) };
  };

  // Observe only actual perimeter lines during the reader's validated row-major walk.
  type Slot = { binding: BorderBinding; key: string | undefined };
  const segments = new Map<TableMerge, Partial<Record<Side, Map<number, Slot>>>>();
  const hints = new Map<TableMerge, Partial<Record<Side, BorderBinding>>>();
  let pending = 0;
  const observeSegment = capture.mergedBorders ? async (merge: TableMerge, cell: XmlElement, row: number, column: number, side: Side, width: number, key?: string) => {
    const physical = await directCell(cell, row, column);
    const owner = physical && await directProperties(cell, row, column, physical);
    if (!owner) return;
    const segmentIndex = side === "left" || side === "right" ? row - merge.row : column - merge.column;
    const binding = await borderBinding(owner, { kind: "border-width", rowIndex: merge.row, cellIndex: merge.cellIndex, side, uniform: false, segmentIndex }, width);
    if (!binding) return;
    if (++pending > maxSegments) throw new PptxImportError("import-limit-exceeded", "Merged perimeter lines exceed maxReportFindings.", source);
    const edges = segments.get(merge) ?? {};
    (edges[side] ??= new Map()).set(segmentIndex, { binding, key });
    segments.set(merge, edges);
  } : undefined;

  // Publish a group only after every physical source, including the facing
  // cells later in row-major order, has passed direct XML identity checks.
  const sharedLines = new Map<SharedEdge, BorderBinding[]>();
  const edgeColors = new Map<ColorEdge, { field: TableCellBorderWidthField; rgb: TableBindingSource }[]>();
  const uniformMerges = new Set<TableMerge>();
  const facingLines: { link: SegmentLink; binding: BorderBinding; color: string | undefined }[] = [];
  let staged = 0;
  const finishSharedBorders = async () => {
    for (const { link: { merge, side, index, key, extra }, binding, color } of facingLines) {
      await checkpoint();
      const slot = segments.get(merge)?.[side]?.get(index);
      const hint = extra ? hints.get(merge)?.[side] : undefined;
      if (slot?.key !== key || slot.binding.baseline !== binding.baseline || (extra && (!hint || hint.baseline !== binding.baseline))) continue;
      // Never expose just one copy of a segment's paint.
      const linkedRgb = color && binding.rgb?.expected.toUpperCase() === color &&
        slot.binding.rgb?.expected.toUpperCase() === color && (!hint || hint.rgb?.expected.toUpperCase() === color);
      const publish = (line: BorderBinding, role: "facing" | "perimeter" | "anchor") => {
        const segmentOf = { rowIndex: merge.row, cellIndex: merge.cellIndex, side, index, role };
        const widthBinding = { ...line, field: { ...binding.field, segmentOf }, baseline: binding.baseline };
        record(widthBinding);
        if (linkedRgb && line.rgb) {
          const field = { kind: "border-color", rowIndex: binding.field.rowIndex, cellIndex: binding.field.cellIndex, side: binding.field.side, segmentOf } as const;
          record({ ...line.rgb, field, baseline: color, widthBinding });
        }
      };
      publish(binding, "facing");
      publish(slot.binding, "perimeter");
      if (hint) publish(hint, "anchor");
    }
    for (const [edge, lines] of sharedLines) {
      await checkpoint();
      if (lines.length !== (edge.sourceCount ?? 2 * edge.span + 1)) continue;
      for (const line of lines) { await checkpoint(); record(line); }
    }
    // A uniform stroke has one Core path. Publishing fewer than four
    // complete groups would leave unedited copies of that same stroke.
    const uniformEdges = new Set<ColorEdge>();
    for (const merge of uniformMerges) {
      await checkpoint();
      const groups = Object.values(merge.colorEdges ?? {});
      const complete = groups.length === 4 && groups.every(group =>
        group.color === groups[0]!.color && edgeColors.get(group)?.length === group.edge.sourceCount);
      for (const group of groups) {
        if (complete) uniformEdges.add(group);
        else edgeColors.delete(group);
      }
    }
    for (const [group, lines] of edgeColors) {
      const { edge, color } = group, uniform = uniformEdges.has(group);
      if (lines.length !== edge.sourceCount) continue;
      const hasAnchor = !edge.adjacent && lines.some(line => line.field.mergedAnchor);
      for (const { field: { rowIndex, cellIndex, side, segmentIndex, mergedAnchor }, rgb } of lines) {
        await checkpoint();
        const owner = rowIndex === edge.rowIndex && cellIndex === edge.cellIndex;
        const representative = (!uniform || side === "left") && (hasAnchor ? segmentIndex === undefined : segmentIndex === 0);
        const copy = edge.adjacent ? mergedAnchor || (segmentIndex ?? 0) !== 0 : owner && !representative;
        const role = copy ? "perimeter" : owner ? "merged" : "facing";
        const field: TableCellEdgeColorField = { kind: "edge-color", rowIndex, cellIndex, side, edge, role,
          ...(uniform ? { uniformPerimeter: true } : {}),
          ...(segmentIndex === undefined ? {} : { segmentIndex }) };
        record({ ...rgb, field, baseline: color });
      }
    }
  };
  const recordCell = async (cell: XmlElement, merge: TableMerge, style: TableCellStyleInput, physicalAnchor?: TableCellStyleInput["borders"]) => {
    const { row: rowIndex, cellIndex, column: columnIndex } = merge;
    const anchor = await directCell(cell, rowIndex, columnIndex);
    if (!anchor) return;
    const owner = await directProperties(cell, rowIndex, columnIndex, anchor);
    const merged = merge.rows > 1 || merge.columns > 1;
    if (capture.borderWidth && (!merged || capture.mergedBorders)) {
      const uniform = !style.borders, lines: BorderBinding[] = [];
      const uniformColor = uniform && merged && capture.uniformColors && merge.colorEdges !== undefined;
      if (uniformColor) uniformMerges.add(merge);
      let complete = 0;
      for (const side of Object.keys(borderNames) as Side[]) {
        const stroke = uniform ? style.stroke : style.borders?.[side], width = stroke?.width;
        if (owner && merge.segmentHints?.has(side)) {
          const first = physicalAnchor?.[side]?.width;
          const hint = first !== undefined && await borderBinding(owner, { kind: "border-width", rowIndex, cellIndex, side, uniform: false }, first);
          if (hint) {
            const lines = hints.get(merge) ?? {};
            lines[side] = hint;
            hints.set(merge, lines);
          }
        }
        const link = merge.segmentLinks?.[side];
        if (link && owner && width !== undefined && !uniform) {
          const binding = await borderBinding(owner, { kind: "border-width", rowIndex, cellIndex, side, uniform }, width);
          if (binding) {
            if (++staged > maxSegments) throw new PptxImportError("import-limit-exceeded", "Linked border lines exceed maxReportFindings.", source);
            facingLines.push({ link, binding, color: stroke?.paint?.type === "solid" && typeof stroke.paint.color === "string" ? stroke.paint.color : undefined });
          }
          continue;
        }
        const sharedEdge = capture.sharedBorders ? merge.sharedEdges?.[side] : undefined;
        if (uniform && sharedEdge?.adjacent) continue;
        if (width === undefined || (sharedEdge ? uniform && !uniformColor && !capture.verifyCollapsedBorders : merge.blockedSides?.has(side))) continue;
        const field = { kind: "border-width", rowIndex, cellIndex, side, uniform, ...(sharedEdge ? { sharedEdge } : {}) } as const;
        if (!physicalAnchor) {
          const binding = owner && await borderBinding(owner, merged ? { ...field, mergedAnchor: true } : field, width);
          if (binding) { lines.push(binding); complete++; }
          continue;
        }
        const edge = segments.get(merge)?.[side];
        if (edge?.size !== (side === "left" || side === "right" ? merge.rows : merge.columns)) continue;
        // Right/bottom anchor lines can be additional logical hints outside the perimeter.
        const extra = (side === "right" && merge.columns > 1) || (side === "bottom" && merge.rows > 1);
        let hint: BorderBinding | undefined;
        if (extra && physicalAnchor[side]) {
          if (!sharedEdge && JSON.stringify(physicalAnchor[side]) !== JSON.stringify(stroke)) continue;
          hint = owner && await borderBinding(owner, { ...field, mergedAnchor: true }, width);
          if (!hint) continue;
        }
        const start = lines.length;
        let hidden = 0;
        for (const { binding } of edge.values()) {
          await checkpoint();
          // Keep original zero-width noFill continuations byte-identical.
          if (sharedEdge?.adjacent && binding.baseline === 0) { hidden++; continue; }
          if (!sharedEdge && binding.baseline !== width) break;
          lines.push({ ...binding, field: { ...binding.field, ...field }, baseline: width });
        }
        if (lines.length - start + hidden !== edge.size) { lines.length = start; continue; }
        if (hint) lines.push(hint);
        complete++;
      }
      if (!uniform || complete === 4) for (const binding of lines) {
        const shared = binding.field.sharedEdge;
        // A confirmed PowerPoint anchor can supersede stale RGB on the
        // perimeter. All visible Core owners must still agree.
        const groupColor = merge.colorEdges?.[binding.field.side];
        if (groupColor && (!uniform || uniformColor) && binding.rgb &&
          (binding.field.segmentIndex !== undefined && shared && !shared.adjacent || binding.rgb.expected.toUpperCase() === groupColor.color)) {
          const colors = edgeColors.get(groupColor) ?? [];
          colors.push({ field: binding.field, rgb: binding.rgb });
          edgeColors.set(groupColor, colors);
        }
        // Color capture must not enable previously unavailable width edits.
        if (uniformColor && merge.sharedEdges && !capture.verifyCollapsedBorders) continue;
        if (!shared) { record(binding); continue; }
        if (++staged > maxSegments) throw new PptxImportError("import-limit-exceeded", "Shared border lines exceed maxReportFindings.", source);
        const group = sharedLines.get(shared) ?? [];
        group.push(binding);
        sharedLines.set(shared, group);
      }
    }
    if (!owner) return;
    const { properties, rawProperties, path } = owner, { cellSource } = anchor;
    const margin = style.margin;
    if (capture.margins && margin && typeof margin === "object") for (const side of Object.keys(marginAttributes) as Side[]) {
      const binding = makeBinding({ kind: "margin", rowIndex, cellIndex, side }, rawProperties, properties, margin[side], path);
      if (binding) record(binding);
    }
    if (capture.fill && style.fill) await recordFill(properties, rawProperties.node, style.fill, rowIndex, cellIndex, path);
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
  return { recordCell, recordGrid, observeSegment, finishSharedBorders };
}
