import { linkAdjacentBorders } from "./table-adjacent-borders.js";
import type { Box, ElementAction, NativeTableStyleFlags, StrokeStyleInput, TableCellEdge, TableCellInput, TableCellStyleInput, TableElementInput, TableRowInput } from "@pptkit/core";
import { attribute, children, invalidStructure } from "../presentation/structure-xml.js";
import { type TableMerge as Merge, type TableScalarCapture, borderNames, tableTextDirection, tableVerticalAlign } from "./table-scalar-bindings.js";
import type { XmlElement } from "../xml/read-xml.js";
import type { ContentReader } from "./content-reader.js";
import type { SourceTableStyle } from "./table-style-inheritance.js";
import { contentText, type ContentTextRun } from "./content-text.js";

export interface ContentTableTextRun extends ContentTextRun {
  readonly cell: XmlElement;
  readonly rowIndex: number;
  readonly cellIndex: number;
  readonly columnIndex: number;
}

type Fields = Pick<TableElementInput, "type" | "columns" | "rows" | "nativeFirstRowStyle" | "nativeTableStyleFlags" | "nativeTableStylePreset">;
type ObserveSegment = (merge: Merge, cell: XmlElement, row: number, column: number, side: TableCellEdge, width: number, key?: string) => Promise<void>;

/** Convert physical DrawingML grid cells into Core's compact, anchor-only rows. */
export async function contentTable(
  node: XmlElement, box: Box, r: ContentReader, checkpoint: () => Promise<void>,
  readAction: (node: XmlElement) => ElementAction | undefined,
  recordRun?: (run: ContentTableTextRun) => void,
  styleFactory?: (properties: XmlElement | undefined) => Promise<SourceTableStyle>,
  fieldTextProfile?: "slide-number-v1" | "date-and-number-v1" | "date-time-and-number-v1",
  recordCell?: (cell: XmlElement, merge: Merge, style: TableCellStyleInput, physicalAnchor?: Borders) => Promise<void>,
  observeSegment?: ObserveSegment,
  captureSharedBorders: TableScalarCapture["sharedBorders"] = false,
): Promise<{ fields: Fields; previewFallback: boolean } | { reason: string }> {
  const graphic = r.one(node, r.a, "graphic"), data = graphic ? r.one(graphic, r.a, "graphicData") : undefined;
  const uri = data ? attribute(data, "uri") : undefined;
  if (!data || !["http://schemas.openxmlformats.org/drawingml/2006/table", "http://purl.oclc.org/ooxml/drawingml/table"].includes(uri ?? "")) return { reason: "This graphic frame is not the supported DrawingML table family." };
  r.known(graphic!); r.attr(data, "uri");
  const table = r.one(data, r.a, "tbl", true)!; r.known(table);
  const grid = r.one(table, r.a, "tblGrid", true)!; r.known(grid);
  const gridColumns = children(grid).filter(n => n.namespaceUri === r.a && n.local === "gridCol");
  const sourceRows = children(table).filter(n => n.namespaceUri === r.a && n.local === "tr");
  if (!gridColumns.length || !sourceRows.length) invalidStructure("A table requires grid columns and rows.", r.part);
  const columns: number[] = [], heights: number[] = [];
  let totalWidth = 0, totalHeight = 0;
  for (const column of gridColumns) {
    await checkpoint();
    const width = r.number(column, "w", -27273042329600, 27273042316900);
    if (width <= 0) return { reason: "Nonpositive table columns have no positive Core column mapping." };
    totalWidth += width; columns.push(width / 12700);
  }
  for (const row of sourceRows) {
    await checkpoint();
    const height = r.number(row, "h", -27273042329600, 27273042316900);
    if (height <= 0) return { reason: "Nonpositive table rows have no positive Core row mapping." };
    totalHeight += height; heights.push(height / 12700);
  }
  if (!Number.isSafeInteger(totalWidth) || !Number.isSafeInteger(totalHeight)) return { reason: "Table grid sums exceed exact integer-EMU projection precision." };
  if (!box.width || !box.height) return { reason: "Zero-area graphic-frame geometry has no current table preview mapping." };
  const previewFallback = Math.abs(box.width * 12700 - totalWidth) > 1 || Math.abs(box.height * 12700 - totalHeight) > 1;
  if (previewFallback) r.note(grid, "Frame extent differs from authored grid sums; both values are retained, but Core preview does not resolve native table sizing.");
  const properties = r.one(table, r.a, "tblPr");
  if (properties) r.known(properties); // Remaining style flags and inherited styling stay in the audit.
  const styleFlag = (name: string): boolean | undefined => {
    const value = properties ? r.attr(properties, name)?.trim() : undefined;
    if (value === undefined || value === "0" || value === "false") return false;
    if (value === "1" || value === "true") return true;
    r.note(properties!, `Unrecognized ${name} flag remains source-only.`);
    return undefined;
  };
  const nativeFirstRowStyle = styleFlag("firstRow");
  const nativeTableStyleFlags: NativeTableStyleFlags = {};
  for (const [field, attributeName] of [
    ["firstColumn", "firstCol"], ["lastColumn", "lastCol"], ["lastRow", "lastRow"],
    ["bandedRows", "bandRow"], ["bandedColumns", "bandCol"],
  ] as const) {
    const value = styleFlag(attributeName);
    if (value !== undefined) nativeTableStyleFlags[field] = value;
  }

  // Validate the complete physical grid before parsing actions or publishing cells.
  // Occupancy costs O(columns); declared spans cannot allocate a rectangular grid.
  const occupied: (Merge | undefined)[] = columns.map(() => undefined);
  const anchors: { node: XmlElement; merge: Merge }[][] = [];
  for (const [rowIndex, row] of sourceRows.entries()) {
    await checkpoint();
    const cells = children(row).filter(n => n.namespaceUri === r.a && n.local === "tc");
    if (cells.length !== columns.length) return { reason: "Table rows must contain one physical cell per grid column; sparse or excess-cell encodings remain source-only." };
    const rowAnchors: { node: XmlElement; merge: Merge }[] = [];
    for (const [columnIndex, cell] of cells.entries()) {
      await checkpoint(); r.known(cell);
      const horizontal = r.bool(cell, "hMerge"), vertical = r.bool(cell, "vMerge");
      const columnSpan = r.number(cell, "gridSpan", 1, 2147483647, 1), rowSpan = r.number(cell, "rowSpan", 1, 2147483647, 1);
      let owner = occupied[columnIndex];
      if (owner && owner.row + owner.rows <= rowIndex) { occupied[columnIndex] = undefined; owner = undefined; }
      if (owner) {
        if (horizontal !== (columnIndex > owner.column) || vertical !== (rowIndex > owner.row)) invalidStructure("Table merge continuation flags disagree with the anchor rectangle.", r.part);
        const expectedColumns = columnIndex === owner.column ? owner.columns : 1;
        const expectedRows = rowIndex === owner.row ? owner.rows : 1;
        if ((columnSpan !== 1 && columnSpan !== expectedColumns) || (rowSpan !== 1 && rowSpan !== expectedRows)) invalidStructure("Table merge continuation spans disagree with the anchor rectangle.", r.part);
        if (await continuationHasContent(cell, r, checkpoint)) return { reason: "A merged continuation contains text, fields, breaks, explicit text formatting/actions or unsupported text markup that Core anchor-only cells cannot retain; the whole table remains source-only." };
        continue;
      }
      if (horizontal || vertical) invalidStructure("Table merge continuation has no preceding anchor.", r.part);
      if (columnIndex + columnSpan > columns.length || rowIndex + rowSpan > sourceRows.length) invalidStructure("Table span exceeds the declared grid.", r.part);
      const merge = { row: rowIndex, column: columnIndex, rows: rowSpan, columns: columnSpan, cellIndex: rowAnchors.length };
      for (let c = columnIndex; c < columnIndex + columnSpan; c++) {
        const previous = occupied[c];
        if (previous && previous.row + previous.rows > rowIndex) invalidStructure("Overlapping table merge rectangles.", r.part);
        occupied[c] = merge;
      }
      rowAnchors.push({ node: cell, merge });
    }
    anchors.push(rowAnchors);
  }
  const sourceStyle = styleFactory ? await styleFactory(properties) : undefined;
  if (sourceStyle?.conditional) r.note(table, "Conditional table style regions use the experimental direct-region projection order; native overlap precedence is not certified. Merged cells additionally use an anchor/boundary approximation.");
  const rows: TableRowInput[] = [];
  const { borderStyles, continuationBorders, anchorBorders, borderFallback } = await mergedBorderStyles(
    sourceRows, anchors, columns.length, r, checkpoint, captureSharedBorders, sourceStyle, observeSegment);
  for (const [index, row] of anchors.entries()) {
    await checkpoint();
    const cells: TableCellInput[] = [];
    for (const { node: cell, merge } of row) {
      await checkpoint();
      const body = r.one(cell, r.a, "txBody");
      const inherited = await sourceStyle?.cell(cell, index, merge.column, merge.rows, merge.columns, sourceRows.length, columns.length);
      const content = body ? (await contentText(body, r, checkpoint, readAction, false, inherited?.text,
        recordRun ? run => recordRun({ ...run, cell, rowIndex: index, cellIndex: cells.length, columnIndex: merge.column }) : undefined, fieldTextProfile)).content : "";
      if (!body) recordRun?.({ text: "", paragraphIndex: 0, runIndex: 0, cell, rowIndex: index, cellIndex: cells.length, columnIndex: merge.column });
      const edges = borderStyles.get(merge)!, style = await cellStyle(cell, body, r, edges, inherited?.style, sourceStyle);
      inherited?.record(style, edges);
      if (recordCell) await recordCell(cell, merge, style, continuationBorders.has(merge) ? anchorBorders.get(merge) : undefined);
      cells.push({ content, rowSpan: merge.rows, colSpan: merge.columns, style });
    }
    rows.push({ height: heights[index]!, cells });
  }
  return { fields: { type: "table", columns, rows, ...(sourceStyle?.nativePreset === undefined ? {} : { nativeTableStylePreset: sourceStyle.nativePreset }), ...(Object.keys(nativeTableStyleFlags).length ? { nativeTableStyleFlags } : {}), ...(nativeFirstRowStyle === undefined ? {} : { nativeFirstRowStyle }) }, previewFallback: previewFallback || borderFallback || Boolean(sourceStyle?.conditional) || sourceStyle?.nativePreset === "medium-2-accent-2" };
}

async function continuationHasContent(cell: XmlElement, r: ContentReader, checkpoint: () => Promise<void>): Promise<boolean> {
  const body = r.one(cell, r.a, "txBody");
  if (body && children(body).filter(child => child.namespaceUri === r.a && child.local === "p").length > 1) return true;
  const stack: { node: XmlElement; parent?: string }[] = body ? [{ node: body }] : [];
  const parentOf: Record<string, string> = { bodyPr: "txBody", lstStyle: "txBody", p: "txBody", r: "p", pPr: "p", endParaRPr: "p", rPr: "r", t: "r" };
  while (stack.length) {
    await checkpoint();
    const { node: current, parent } = stack.pop()!;
    if (current.namespaceUri !== r.a || !["txBody", "bodyPr", "lstStyle", "p", "r", "t", "rPr", "pPr", "endParaRPr"].includes(current.local)) return true;
    if (parent !== undefined && parentOf[current.local] !== parent) return true;
    if (current.local !== "t" && current.children.some(n => (n.kind === "text" || n.kind === "cdata") && n.value.trim().length > 0)) return true;
    if (current.namespaceUri === r.a && ["bodyPr", "lstStyle", "rPr", "pPr", "endParaRPr"].includes(current.local)) {
      // Empty continuation paragraphs emitted by this writer have only the
      // default insertion language. Other declarations or child elements can
      // carry formatting or hyperlinks that an anchor-only cell cannot retain.
      if (children(current).length || current.attributes.some(attr => attr.namespaceUri !== "http://www.w3.org/2000/xmlns/" && !(current.local === "endParaRPr" && attr.namespaceUri === "" && attr.local === "lang" && attr.value === "en-US"))) return true;
    } else if (current.attributes.some(attr => attr.namespaceUri !== "http://www.w3.org/2000/xmlns/" && !(current.local === "t" && attr.namespaceUri === "http://www.w3.org/XML/1998/namespace" && attr.local === "space" && attr.value === "preserve"))) {
      return true;
    }
    if (current.namespaceUri === r.a && current.local === "t" && current.children.some(n => (n.kind === "text" || n.kind === "cdata") && n.value.length > 0)) return true;
    for (const child of children(current)) stack.push({ node: child, parent: current.local });
  }
  return false;
}

type Borders = Partial<Record<TableCellEdge, StrokeStyleInput>>;
type Observation = {
  seen: boolean; key?: string; first?: StrokeStyleInput; equal: boolean; conflict?: XmlElement;
  hiddenTail?: number; missingOrHidden?: boolean; confirmedAnchor?: StrokeStyleInput;
};
// PowerPoint may explicitly suppress trailing copies when it compacts the grid.
// Never infer this from an absent line, transparent color or unsupported style.
function hiddenContinuation(properties: XmlElement, ns: string, side: TableCellEdge) {
  const line = children(properties).find(n => n.namespaceUri === ns && n.local === borderNames[side]);
  if (!line || attribute(line, "w") !== "0" || line.attributes.some(a => a.namespaceUri || a.local !== "w")) return false;
  const parts = children(line), fill = parts[0], dash = parts[1];
  const hasText = (node: XmlElement) => node.children.some(n => (n.kind === "text" || n.kind === "cdata") && n.value.trim());
  if (hasText(line) || parts.some(hasText)) return false;
  return fill?.namespaceUri === ns && fill.local === "noFill" && !fill.attributes.length && !children(fill).length &&
    (parts.length === 1 || parts.length === 2 && dash?.namespaceUri === ns && dash.local === "prstDash" &&
      dash.attributes.length === 1 && attribute(dash, "val") === "solid" && !children(dash).length);
}

/** Stream physical borders with O(columns + anchors) state, never a source rectangle allocation. */
async function mergedBorderStyles(sourceRows: readonly XmlElement[], anchors: readonly { node: XmlElement; merge: Merge }[][], columns: number, r: ContentReader, checkpoint: () => Promise<void>, captureSharedBorders: TableScalarCapture["sharedBorders"], sourceStyle?: SourceTableStyle, observeSegment?: ObserveSegment) {
  const entries = new Map<Merge, Record<TableCellEdge, Observation>>(), active: (Merge | undefined)[] = new Array(columns);
  const anchorBorders = new Map<Merge, Borders>(), continuationBorders = new Set<Merge>();
  for (let row = 0; row < sourceRows.length; row++) {
    for (const { merge } of anchors[row]!) {
      entries.set(merge, { left: { seen: false, equal: true }, right: { seen: false, equal: true }, top: { seen: false, equal: true }, bottom: { seen: false, equal: true } });
      for (let column = merge.column; column < merge.column + merge.columns; column++) { await checkpoint(); active[column] = merge; }
    }
    const cells = children(sourceRows[row]!).filter(n => n.namespaceUri === r.a && n.local === "tc");
    for (let column = 0; column < columns; column++) {
      await checkpoint(); const cell = cells[column]!, merge = active[column]!;
      const properties = r.one(cell, r.a, "tcPr");
      const anchor = row === merge.row && column === merge.column;
      if (anchor) anchorBorders.set(merge, {});
      else if (properties && children(properties).some(n => n.namespaceUri === r.a && Object.values(borderNames).includes(n.local as typeof borderNames[TableCellEdge]))) continuationBorders.add(merge);
      for (const side of ["left", "right", "top", "bottom"] as const) {
        await checkpoint();
        const border = properties ? sourceStyle ? await sourceStyle.stroke(properties, borderNames[side]) : r.stroke(properties, borderNames[side]) : undefined;
        if (anchor && border !== undefined) { const copy = { ...border, paint: border.paint ?? { type: "none" as const } }; sourceStyle?.copyStroke(border, copy); anchorBorders.get(merge)![side] = copy; }
        const outer = side === "left" ? column === merge.column : side === "right" ? column === merge.column + merge.columns - 1 : side === "top" ? row === merge.row : row === merge.row + merge.rows - 1;
        // Unsupported lines project to zero width. A matching raw zero must
        // never turn that fallback into an editable direct width.
        if ((anchor || outer) && border && sourceStyle && !sourceStyle.isMappedStroke(border)) {
          (merge.blockedSides ??= new Set()).add(side);
        }
        if (!outer) {
          if (!anchor && border?.paint?.type === "solid" && (border.paint.opacity ?? 1) > 0 && (border.width ?? 1) > 0) r.note(properties!, "A visible physical line inside a merged cell has no Core logical-edge counterpart.");
          continue;
        }
        const observation = entries.get(merge)![side], key = JSON.stringify(border);
        // An edited anchor can supersede several different old strokes. Keep
        // collecting their exact widths until the facing cells are known.
        const canShare = merge.rows > 1 && merge.columns > 1 && (side === "right" || side === "bottom");
        if (canShare && !visiblePaint(border)) observation.missingOrHidden = true;
        const mayOverride = captureSharedBorders && canShare && !observation.missingOrHidden && visiblePaint(anchorBorders.get(merge)![side]) !== undefined;
        if (observeSegment && (merge.rows > 1 || merge.columns > 1) && border?.width !== undefined &&
          (typeof captureSharedBorders === "string" || mayOverride || observation.equal && (!observation.seen || observation.key === key))) {
          await observeSegment(merge, cell, row, column, side, border.width, typeof captureSharedBorders === "string" ? visibleBorderKey(border) : undefined);
        }
        if (captureSharedBorders === "adjacent" && observation.seen && observation.key !== key &&
          (observation.equal || observation.hiddenTail) && properties && hiddenContinuation(properties, r.a, side)) {
          observation.hiddenTail = (observation.hiddenTail ?? 0) + 1;
        } else if (observation.hiddenTail) {
          delete observation.hiddenTail;
        }
        if (!observation.seen) { observation.seen = true; if (key !== undefined) observation.key = key; if (border !== undefined) observation.first = border; }
        else if (observation.key !== key && observation.equal) {
          observation.equal = false;
          observation.conflict = properties ?? cell;
        }
      }
    }
  }
  if (captureSharedBorders === "adjacent") {
    await linkAdjacentBorders(entries, columns, (merge, side) => {
      const observation = entries.get(merge)![side];
      const merged = merge.rows > 1 || merge.columns > 1;
      if ((!observation.equal && !observation.hiddenTail) || merge.blockedSides?.has(side) || (merged && !continuationBorders.has(merge))) return;
      const key = visibleBorderKey(observation.first);
      if (!key) return;
      const hint = anchorBorders.get(merge)![side];
      const extra = !!hint && (side === "right" && merge.columns > 1 || side === "bottom" && merge.rows > 1);
      if (extra && visibleBorderKey(hint) !== key) return;
      const color = visiblePaint(observation.first)?.color;
      return { key, extra, hidden: observation.hiddenTail ?? 0, ...(typeof color === "string" ? { color } : {}) };
    }, checkpoint);
  }
  const borderFallback = continuationBorders.size > 0 && await projectSharedBorders(anchors, columns, entries, anchorBorders, r, checkpoint, captureSharedBorders, continuationBorders);
  const result = new Map<Merge, Borders>();
  for (const [merge, observations] of entries) {
    await checkpoint();
    // Retain the established anchor-border projection for older packages that
    // declare no continuation lines. Explicit physical continuation styles use
    // the complete outer-side checks below; no missing segment is invented.
    if ((merge.rows > 1 || merge.columns > 1) && !continuationBorders.has(merge)) { result.set(merge, anchorBorders.get(merge)!); continue; }
    const borders: Borders = {};
    for (const side of ["left", "right", "top", "bottom"] as const) {
      const observation = observations[side];
      if (observation.confirmedAnchor) { borders[side] = observation.confirmedAnchor; continue; }
      const confirmedTail = observation.hiddenTail && merge.sharedEdges?.[side]?.adjacent;
      if ((observation.equal || confirmedTail) && observation.first !== undefined) {
        const copy = { ...observation.first, paint: observation.first.paint ?? { type: "none" as const } };
        sourceStyle?.copyStroke(observation.first, copy);
        borders[side] = copy;
        continue;
      }
      if (!observation.equal && observation.conflict) {
        (merge.blockedSides ??= new Set()).add(side);
        const reason = `Unequal or partially missing physical ${side} border segments cannot be represented by one logical cell edge; that edge remains source-only.`;
        if (sourceStyle?.inherited) borders[side] = sourceStyle.blockStroke(observation.conflict, reason);
        else r.note(observation.conflict, reason);
      }
    }
    result.set(merge, borders);
  }
  return { borderStyles: result, continuationBorders, anchorBorders, borderFallback };
}

function visiblePaint(stroke: StrokeStyleInput | undefined) {
  return stroke?.paint?.type === "solid" && (stroke.paint.opacity ?? 1) > 0 && (stroke.width ?? 0) > 0 ? stroke.paint : undefined;
}

function visibleBorderKey(stroke: StrokeStyleInput | undefined) {
  const paint = visiblePaint(stroke);
  if (!stroke || !paint) return undefined;
  return JSON.stringify([stroke.width, paint.color, paint.opacity ?? 1, stroke.dash ?? "solid",
    stroke.beginArrow ?? "none", stroke.endArrow ?? "none"]);
}

// PowerPoint can leave the old perimeter in place after changing a merged
// edge. Only use the anchor when every facing ordinary cell confirms it.
async function projectSharedBorders(
  anchors: readonly { node: XmlElement; merge: Merge }[][], columns: number,
  entries: Map<Merge, Record<TableCellEdge, Observation>>, direct: Map<Merge, Borders>, r: ContentReader, checkpoint: () => Promise<void>,
  captureSharedBorders: TableScalarCapture["sharedBorders"], continuationBorders: ReadonlySet<Merge>,
) {
  const ordinary = new Map<number, { node: XmlElement; merge: Merge }>();
  for (const row of anchors) for (const entry of row) {
    await checkpoint();
    const m = entry.merge;
    if (m.rows === 1 && m.columns === 1) ordinary.set(m.row * columns + m.column, entry);
  }
  function explicitLine(node: XmlElement, side: TableCellEdge) {
    const properties = r.one(node, r.a, "tcPr");
    const line = properties && r.one(properties, r.a, borderNames[side]);
    return line && attribute(line, "w") !== undefined ? line : undefined;
  }
  let fallback = false;
  for (const row of anchors) for (const { node, merge } of row) {
    await checkpoint();
    if (merge.rows < 2 || merge.columns < 2) continue;
    for (const side of ["bottom", "right"] as const) {
      const bottom = side === "bottom", facing = bottom ? "top" : "left";
      if (!bottom && merge.column + merge.columns === columns) continue;
      const perimeter = entries.get(merge)![side];
      if (perimeter.missingOrHidden || merge.blockedSides?.has(side)) continue;
      const hint = direct.get(merge)![side], key = visibleBorderKey(hint);
      const agrees = perimeter.equal && key === visibleBorderKey(perimeter.first);
      if (!hint || !key || (!captureSharedBorders && agrees)) continue;
      const line = explicitLine(node, side);
      if (!line) continue;
      const count = bottom ? merge.columns : merge.rows, neighbors: Merge[] = [];
      for (let i = 0; i < count; i++) {
        await checkpoint();
        const y = merge.row + (bottom ? merge.rows : i), x = merge.column + (bottom ? i : merge.columns);
        const other = ordinary.get(y * columns + x);
        if (!other || other.merge.blockedSides?.has(facing) || !explicitLine(other.node, facing) ||
          visibleBorderKey(direct.get(other.merge)![facing]) !== key) break;
        neighbors.push(other.merge);
      }
      if (neighbors.length !== count) continue;
      if (captureSharedBorders) {
        const shared = { rowIndex: merge.row, cellIndex: merge.cellIndex, side, span: count };
        (merge.sharedEdges ??= {})[side] = shared;
        for (const neighbor of neighbors) (neighbor.sharedEdges ??= {})[facing] = shared;
      }
      if (agrees) continue;
      perimeter.confirmedAnchor = hint;
      // Independent edits on either side could invalidate this projection.
      (merge.blockedSides ??= new Set()).add(side);
      for (const neighbor of neighbors) (neighbor.blockedSides ??= new Set()).add(facing);
      r.note(line, `Merged ${side} border differs from the perimeter. Preview uses the anchor confirmed by all adjacent cells. Independent width edits are unavailable.`);
      fallback = true;
    }
  }
  // A complete edge needs every facing cell. Unequal edges can instead
  // bind individual slots, retaining the original indices across gaps.
  if (typeof captureSharedBorders === "string") for (const merge of continuationBorders) {
    await checkpoint();
    const borders = entries.get(merge)!;
    for (const [side, facing] of [["left", "right"], ["right", "left"], ["top", "bottom"], ["bottom", "top"]] as const) {
      if (merge.sharedEdges?.[side]?.adjacent) continue;
      const perimeter = borders[side];
      const horizontal = side === "top" || side === "bottom";
      const extra = side === "right" && merge.columns > 1 || side === "bottom" && merge.rows > 1;
      const span = horizontal ? merge.columns : merge.rows;
      const whole = perimeter.equal || !!perimeter.confirmedAnchor;
      if (whole && captureSharedBorders !== "colors" && captureSharedBorders !== "adjacent") continue;
      const stroke = perimeter.confirmedAnchor ?? perimeter.first;
      const color = visiblePaint(stroke)?.color, edgeKey = visibleBorderKey(stroke);
      if (whole && (typeof color !== "string" || merge.blockedSides?.has(side) && !perimeter.confirmedAnchor)) continue;
      const neighbors: Merge[] = [];
      const outer = side === "top" ? merge.row === 0 : side === "bottom" ? merge.row + merge.rows === anchors.length :
        side === "left" ? merge.column === 0 : merge.column + merge.columns === columns;
      if (outer && !whole) continue;
      for (let i = 0; !outer && i < span; i++) {
        await checkpoint();
        const x = merge.column + (horizontal ? i : side === "left" ? -1 : merge.columns);
        const y = merge.row + (!horizontal ? i : side === "top" ? -1 : merge.rows);
        if (x < 0 || x >= columns) continue;
        const other = ordinary.get(y * columns + x)?.merge;
        if (whole) {
          if (!other || other.blockedSides?.has(facing) && !perimeter.confirmedAnchor ||
            visibleBorderKey(direct.get(other)![facing]) !== edgeKey) break;
          neighbors.push(other);
          continue;
        }
        if (!other || other.blockedSides?.has(facing)) continue;
        // Do not fall back to a one-sided edit if either owner fails validation.
        (other.blockedSides ??= new Set()).add(facing);
        const key = visibleBorderKey(direct.get(other)![facing]);
        if (!key || merge.blockedSides?.has(side)) continue;
        if (i === 0 && extra) {
          if (key !== visibleBorderKey(direct.get(merge)![side])) continue;
          (merge.segmentHints ??= new Set()).add(side);
        }
        (other.segmentLinks ??= {})[facing] = { merge, side, index: i, key, extra: i === 0 && extra };
      }
      if (whole && typeof color === "string" && (outer || neighbors.length === span)) {
        const sourceCount = span + neighbors.length + Number(extra && !!direct.get(merge)![side]);
        const group = { edge: { rowIndex: merge.row, cellIndex: merge.cellIndex, side, span, sourceCount }, color };
        (merge.colorEdges ??= {})[side] = group;
        for (const neighbor of neighbors) (neighbor.colorEdges ??= {})[facing] = group;
      }
    }
  }
  return fallback;
}

async function cellStyle(cell: XmlElement, body: XmlElement | undefined, r: ContentReader, edges: Borders, inherited?: TableCellStyleInput, sourceStyle?: SourceTableStyle): Promise<TableCellStyleInput> {
  const properties = r.one(cell, r.a, "tcPr"), frame = body ? r.one(body, r.a, "bodyPr") : undefined;
  const style: TableCellStyleInput = { fill: { type: "none" }, stroke: { paint: { type: "none" } }, ...inherited };
  const margin: Partial<{ left: number; right: number; top: number; bottom: number }> = {};
  // Body insets are accepted for existing PPTKit output; standard tcPr values
  // override them. Other frame semantics remain unconsumed and reported.
  for (const [parent, names] of [[frame, ["lIns", "rIns", "tIns", "bIns"]], [properties, ["marL", "marR", "marT", "marB"]]] as const) {
    if (!parent) continue;
    r.known(parent);
    for (const [i, name] of names.entries()) if (attribute(parent, name) !== undefined) {
      const value = r.number(parent, name, -2147483648, 2147483647);
      if (value >= 0) margin[(["left", "right", "top", "bottom"] as const)[i]!] = value / 12700;
      else r.note(parent, "Negative table text insets have no nonnegative Core cell-margin mapping.");
    }
    const alignment = r.enumValue(parent, "anchor", tableVerticalAlign);
    if (alignment) style.verticalAlign = alignment;
  }
  style.margin = margin;
  if (properties) {
    const direction = r.enumValue(properties, "vert", tableTextDirection);
    if (direction !== undefined) style.textDirection = direction;
    const fill = sourceStyle ? await sourceStyle.paint(properties) : r.paint(properties);
    if (fill !== undefined) style.fill = fill;
    const merged = { ...style.borders, ...edges };
    const borders = [merged.left, merged.right, merged.top, merged.bottom];
    if (borders.every(border => border !== undefined) && borders.every(border => JSON.stringify(border) === JSON.stringify(borders[0]))) {
      style.stroke = { ...borders[0], paint: borders[0]!.paint ?? { type: "none" } };
      delete style.borders;
    } else if (borders.some(border => border !== undefined)) style.borders = merged;
  } else if (Object.keys(edges).length) {
    // A merge's anchor may lack tcPr while continuation outer edges are direct.
    style.borders = { ...style.borders, ...edges };
  }
  return style;
}
