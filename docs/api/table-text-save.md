# Experimental table-cell text preservation saves

`importPptx(source, { projection: "content", editSaveProfile: "text-runs-v3" })` adds fixed-topology character changes on existing mapped table anchor runs. V3 also admits the existing [V1 text-box](text-edit-save.md) and [V2 shape/notes](text-owner-save.md) operations. Earlier profiles retain their original owner scope and report shape; structure projection rejects all edit profiles.

The base V3 profile covers characters. Separate opt-in profiles below extend **IMP-09.2.5** to direct cell margins, grid dimensions, cell text layout, existing literal cell fills and border widths. Merge changes, row/column structure, table style definitions, and any edit outside the selected profiles block the transaction.

## Source cells and Core anchors

DrawingML encodes one physical cell per grid column. Core represents only merge anchors; a vertically covered row can have an empty `cells` array. The existing table reader validates the complete grid/merge occupancy before collecting any run bindings. It associates each mapped anchor with its physical source cell, not with a guessed flattened index or matching text.

V3 adds frozen `tableTextRuns: readonly ImportedTableTextRunSource[]`, including an empty array when no table anchors map:

| Field | Meaning |
| --- | --- |
| `slideId`, `elementId` | Owning Core slide and table element; cells receive no fabricated element IDs |
| `rowIndex` | Zero-based source/Core row |
| `cellIndex` | Zero-based compact Core anchor index within that row |
| `columnIndex` | Zero-based physical source grid column at the anchor |
| `paragraphIndex`, `runIndex` | Zero-based normalized cell run location |
| `source` | Source part, effective anchor-cell path, table source object ID and raw text-element index when available |
| `sourceElementIndex` | One-based raw element preorder including inactive MCE markup |
| `status`, `reason` | Bound character atom or explicitly unmapped run |

For a 2×2 merge at the top-left of a three-column table, the first cell of the second Core row can therefore have `cellIndex: 0` and `columnIndex: 2`. Save paths use the Core indices, such as `/slides/0/elements/4/rows/1/cells/0/content/0/runs/0/text`; raw identities locate the source atom.

Table records are separate from drawing `textRuns` and slide `notesTextRuns`. V3 emits all three arrays. V1/V2 do not gain a table array or table-save permission. Private baseline text, namespace, source nodes and owner discriminators are omitted from public records and Core/IR.

## Admission and preservation

Only existing bound run characters may change. Paragraph/run topology, row/cell counts, spans, grid/frame metrics, styles, actions, identity/order and every other normalized field remain equal to the imported baseline. Direct empty `<a:t/>` atoms can receive characters. Missing text bodies, synthetic empty paragraphs and breaks are unmapped; mixed atoms containing comments/children/processing instructions block editing.

Unmapped/sparse/nonpositive tables and tables whose merge continuations contain text/fields/breaks remain source-only. They acquire no bindings even when supported sibling objects are editable. Unknown table/cell extensions, continuation styling, source table-style IDs, shared themes and field markup remain retained.

Per-part raw guards apply to the table's source drawing identity. A whole-table target can remain unchanged; cell/range/sub-object or opaque targets on an edited table block all edits to that table until range remapping is verified. Inactive targets are scanned too. Equal text in different cells, tables or inactive branches is not treated as identity. Shared raw atoms still require all mapped views to agree.

The [existing whole-plan pipeline](text-edit-save.md#candidate-construction-and-validation) performs lexical XML replacement, ZIP patching, exact candidate package differences and actual-output reprojection. Only approved slide/notes XML payloads may change. Complete change reports classify scalar grid metrics as geometry and spans as structure; they do not authorize those operations. Failures return no candidate. Save never rebases the source.

Drawing, notes and table provenance share `maxReportFindings`; no new unbounded report or budget is introduced. Existing analysis/change/output/XML/validation budgets, snapshot freshness, cancellation/disposal, retry and no-op restoration apply.

## Checked example

The example edits the first run of a selected compact anchor in the first mapped table. Consumers can inspect provenance first; `prepareSave` remains authoritative for source guards and the whole candidate.

<!-- doc-test: docs/examples/table-text-save.ts -->
```ts
import { importPptx, type PptxSaveReport } from "@pptkit/pptx-parser";

export async function editImportedTableRun(
  source: Uint8Array,
  rowIndex: number,
  cellIndex: number,
  text: string,
): Promise<{ bytes: Uint8Array; report: PptxSaveReport }> {
  const session = await importPptx(source, {
    projection: "content",
    editSaveProfile: "text-runs-v3",
  });
  try {
    const slide = session.document.slides.find(item =>
      item.elements.some(element => element.type === "table"));
    const element = slide?.elements.find(item => item.type === "table");
    if (!slide || !element || element.type !== "table") {
      throw new Error("No mapped source table.");
    }
    const updated = structuredClone(element);
    const cell = updated.rows[rowIndex]?.cells[cellIndex];
    if (!cell || !Array.isArray(cell.content) || !cell.content[0]?.runs[0]) {
      throw new Error("No existing first run at that compact anchor.");
    }
    cell.content[0].runs[0].text = text;
    const index = slide.elements.indexOf(element);
    slide.removeElement(element.id);
    slide.insertElement(index, updated);
    const prepared = await session.prepareSave({ mode: "edit" });
    if (prepared.status !== "ready") {
      throw new Error(prepared.report.diagnostics.map(item => item.message).join("\n"));
    }
    return await session.save(prepared.plan);
  } finally {
    session.dispose();
  }
}
```

## Verification and open gates

- [Parser tests](../../packages/pptx-parser/test/table-save.test.mjs): both dialects, compact/physical merge identity, 24 independently bisected grids, multiple/nested tables, MCE aliases/inactive duplicates, empty/mixed/synthetic atoms, source actions/extensions, range guards, unsupported mutations, shared-source conflicts, limits/retry, undo/freshness, UTF-16 and three rounds.
- [Mixed-owner integration](../../scripts/table-save-parity.test.mjs): two tables, shape/notes text, charts/workbooks/images, independent payload hashes, graph identity, exact two-part differences and full candidate reprojection over three rounds.
- [Browser ESM/global](../../scripts/browser-bundles.test.mjs): Node-identical bytes/reports/documents; DOM independently locates physical row/column anchors; no network requests. Installed [Node](../../tests/consumers/node.mjs) and [declaration](../../tests/consumers/types.ts) consumers verify the actual public entry points.
- [Native runner](../../scripts/inspect-table-save.mjs) and [evidence](../testing/table-save-evidence.json): Python ZIP/XML verifies exact approved atoms, unchanged non-text XML, physical grids/merges and all unselected payload bytes. LibreOfficeDev headless resave retains both DrawingML tables and edited/control text; a two-page PDF contains both edits. The producer changes grid quantization/redundant merge attributes and drops unknown extension/orphan data retained by PPTKit.
- [PowerPoint interactive control](../testing/native-v3-interactive.md): one named mixed sample has actual edits of a merged anchor and a separate physical-column anchor, three native reopen rounds, a post-native PPTKit edit and three further native rounds. PowerPoint drops an orphan and unknown cell attribute and rewrites continuation attributes; the specific merge occupancy remains. First interactive/final pixels agree, while glyph positions differ slightly.
- [Interleaved LibreOffice control](../testing/table-interleaved-native.md): three PPTKit edits interleaved with named headless application resaves retain the named merge/anchor semantics. Each application resave reduces an unrelated image's two dimensions by 360 EMU; the starting native input had already lost its workbook, orphan and opaque extension.

Reproduce the optional native experiment after building with `node scripts/inspect-table-save.mjs [soffice-executable]`. Headless table/text retention and the named PowerPoint control do not prove general interactive editability, repair-dialog absence or complete appearance/implicit-reference fidelity.

## Existing direct cell margins

Add `tableCellMarginSaveProfile: "direct-v1"` alongside content projection and `editSaveProfile: "text-runs-v3"`. Update an existing side of the anchor cell's `style.margin` object, commit the table with `slide.replaceElement`, and prepare an `edit` save. Each value is in points and must reconstruct exactly from a nonnegative integer EMU in `[0, 2147483647]`. The profile accepts the four direct `a:tcPr` attributes `marL`, `marR`, `marT`, and `marB`, including edits in the same plan as supported run text edits.

Each approved change identifies the Core side and before/after values under `tableCellMargin`, with the raw attribute path and owning drawing in `source`. Parser checks the slide's source ownership, binds direct physical cell anchors, patches the existing attribute values and rebinds the independently reopened output. Inherited or omitted sides, attributes on merge continuations, sub-object timing references, shared slide parts with multiple raw presentation owners, and mixed unsupported changes block preparation. The full normalized candidate must match the requested document.

Node file publication and Chromium yield the same scoped preservation result as the byte API. Three reopen rounds in both dialects check exact lexical changes, including a merge anchor at a different physical column than its compact index. Native application checks for margin edits and other direct styles remain open under IMP-09.2.5.

## Existing table grid dimensions

Add `tableGridSizeSaveProfile: "exact-v1"` alongside content projection and `editSaveProfile: "text-runs-v3"`. Set the existing columns or row heights on the table and keep the corresponding frame width or height equal to their total. When redistributing existing tracks at a fixed total, leave the frame unchanged. Commit the table with `slide.replaceElement` and prepare an `edit` save. This can share a plan with supported text and direct margin edits.

Each value is in points and must round-trip exactly through a positive integer EMU within the DrawingML coordinate range. Each axis is bound independently and must already have a complete direct grid whose EMU total equals its source frame extent. Parser checks each requested total with integer arithmetic before writing the existing `gridCol@w`, `tr@h`, or frame `ext@cx` and `ext@cy` attributes. A `tableGridSize` change reports before and after values, the axis, and a zero-based track index for track edits. The source record locates the raw attribute.

The candidate must rebind each changed attribute and match the requested document after reopening. Grid topology, offsets, transforms, cell spans and source relationships stay under the existing preservation guard. Mismatched source axes, inexact dimensions, inconsistent totals and unsupported mixed edits block the transaction. Evidence covers three reopen rounds in both dialects with a grouped, merged table, Node file output and Chromium byte parity.

The [CLI table edit workflow](cli-save.md#table-margins-and-dimensions) discovers bound values in EMU and prepares a versioned, source-hash-bound manifest. Parser exposes the raw attribute locations through `ImportReport.tableScalarSources` when either of the opt-in table scalar profiles is selected.

### LibreOfficeDev resave observation

LibreOfficeDev 26.8.0.0.alpha0 on macOS 26.5 arm64 resaved a two-slide deck from `rebuildTableFixture()` three times through headless Impress. The Parser edit set columns to 91 and 140 points, rows to 32 and 56 points, and the frame to 231 by 88 points. Each native resave used a fresh profile. Independent ZIP and XML inspection gave these EMU values.

| File | Column widths | Row heights | Frame width × height |
| --- | --- | --- | --- |
| Parser edit | 1155700, 1778000 | 406400, 711200 | 2933700 × 1117600 |
| Native round 1 | 1155600, 1777680 | 406080, 711000 | 2933280 × 1117080 |
| Native rounds 2 and 3 | 1155600, 1777680 | 406080, 711000 | 2932920 × 1117080 |

Impress preserved the merge flags and changed the slide-number cache from `017` to `1`. It reopened the first and third outputs to PDF. Round 3 had a 360 EMU width mismatch and explicit text formatting on the covered cell. Parser reports that table as source-only because of the covered cell's markup and retains the package byte for byte through no-op save. The interactive edit, exact native dimensions, PowerPoint verification and structural writes remain open.

## Existing direct cell text layout

Add `tableCellTextLayoutSaveProfile: "direct-v1"` alongside content projection and `editSaveProfile: "text-runs-v3"`. The profile replaces existing `a:tcPr@anchor` and `a:tcPr@vert` attributes on physical cells represented in Core. The source attributes remain on the merge anchor when the cell spans more than one row or column.

| Core property | Values | Source tokens in the same order |
| --- | --- | --- |
| `style.verticalAlign` | `top`, `middle`, `bottom` | `t`, `ctr`, `b` |
| `style.textDirection` | `horizontal`, `rotate90`, `rotate270`, `eastAsianVertical`, `mongolianVertical`, `stackedVertical`, `stackedVerticalRtl` | `horz`, `vert`, `vert270`, `eaVert`, `mongolianVert`, `wordArtVert`, `wordArtVertRtl` |

Inspect the frozen `session.report.tableCellTextLayoutSources` to find the baseline Core value in `expected`, the raw attribute location in `source`, and the slide, table and compact cell indices. When the opt-in profile is selected, an empty array means no eligible direct layout attributes were bound. For example, to update an already bound vertical alignment on a top-level table:

```ts
const session = await importPptx(bytes, {
  projection: "content",
  editSaveProfile: "text-runs-v3",
  tableCellTextLayoutSaveProfile: "direct-v1",
});
try {
  const target = session.report.tableCellTextLayoutSources?.find(
    item => item.field.property === "verticalAlign" && item.expected !== "bottom",
  );
  if (target) {
    const slide = session.document.slides.find(item => item.id === target.slideId);
    const original = slide?.elements.find(item => item.id === target.elementId);
    if (slide && original?.type === "table") {
      const table = structuredClone(original);
      const cell = table.rows[target.field.rowIndex]!.cells[target.field.cellIndex]!;
      cell.style = { ...cell.style, verticalAlign: "bottom" };
      slide.replaceElement(table.id, table);
      const prepared = await session.prepareSave({ mode: "edit" });
      if (prepared.status === "ready") {
        const { bytes: editedBytes } = await session.save(prepared.plan);
        // Use editedBytes, or publish the plan through the Node file adapter.
      }
    }
  }
} finally {
  session.dispose();
}
```

The change report exposes the property and semantic before/after values under `tableCellTextLayout`. The existing ownership and subtarget guards apply. Missing, inherited and unsupported values, competing text-body properties, and merge continuation cells have no write binding. Replacement can share one transaction with existing text, margin and size edits. Parser verifies each raw replacement and the full normalized candidate on reimport.

### LibreOfficeDev text layout resave

LibreOfficeDev 26.8.0.0.alpha0 (2c87e51eeaa2b413ff4ae097b2705eea1995d8e5) on macOS 26.5 (25F71) resaved one generated three-cell table three times through headless Impress, with a fresh profile each time. Independent ZIP/XML checks observed these attribute pairs.

| Cell | Generated source | Parser edit | Each of three native resaves |
| --- | --- | --- | --- |
| First | `t`, `vert270` | `b`, `horz` | `b`, implicit horizontal |
| Second | `t`, `vert270` | `ctr`, `vert` | `ctr`, `vert` |
| Control | `t`, `vert` | `t`, `vert` | `t`, `vert` |

PyMuPDF verified that the one-page PDFs exported from the Parser edit and the third resave had the same three cell strings, text directions, and span bounding boxes to 0.001 pt. Because Impress removed the first cell's explicit `vert` attribute, its resaved copy has no direct direction value for this profile to edit. This control covers one headless producer and three cells.

### PowerPoint interactive text layout edit

Microsoft PowerPoint for Mac 16.104 (16.104.25121423) on macOS 26.5 opened the same [Parser-edited sample](../../tests/fixtures/table-cell-text-layout-parser-edit.pptx) without a visible repair prompt. In the first cell, the Table Layout ribbon changed vertical alignment from bottom to middle and rotated the text from horizontal to 270°. The presentation was saved, closed and reopened. The ribbon still showed vertical centering and the cell displayed the new rotation. Independent XML inspection confirmed `anchor="ctr"` and `vert="vert270"`. PowerPoint also omitted the control cell's explicit top anchor, leaving its effective alignment at the default.

The [retained PowerPoint package](../../tests/fixtures/table-cell-text-layout-powerpoint-edit.pptx) has the local account name removed from core metadata. All other package payloads, including the slide XML, match the native save. The [regression test](../../scripts/table-save-parity.test.mjs) reimports it, verifies the re-bound values, and changes the first cell back while preserving all other payloads. This single interactive round covers the three cells in the generated Transitional table. Other native producers, scripts and directions still need individual verification.

## Existing direct RGB cell fills

Add `tableCellFillSaveProfile: "solid-rgb-v1"` alongside content projection and `editSaveProfile: "text-runs-v3"`. The profile can replace the color of an existing direct `a:tcPr/a:solidFill/a:srgbClr` and the opacity of its optional direct `a:alpha`. The write target is the physical cell represented by the Core anchor, including cells that span the grid.

| Core property | Source attribute | Accepted replacement |
| --- | --- | --- |
| `style.fill.color` | `srgbClr@val` | Six uppercase hexadecimal digits |
| `style.fill.opacity` | `alpha@val` | A number from 0 to 1 that can round-trip through the source representation at a precision of 1/100000 |

Integer source alpha values retain DrawingML's 0 to 100000 scale. A source percentage retains percentage notation, with at most three fractional digits. The alpha attribute must already exist to change the cell opacity. With percentage notation, divide the percentage by 100 to obtain the Core number, such as `43.219 / 100`.

The frozen `report.tableCellFillSources` exposes the Core baseline under `expected`, source path under `source`, and owning slide/table plus compact cell indices. Change the existing solid fill on a detached table, commit it with `slide.replaceElement`, and prepare an `edit` save. Each change reports the property and semantic before/after values under `tableCellFill`. The report contains an empty array when the profile was selected and no cell can bind.

Only a literal RGB node with zero modifiers or one absolute alpha can bind. Inherited fills, scheme colors, gradient or pattern fills, other color transforms, adding/removing the fill, and changing merge continuations stay outside the profile. The existing ownership and subtarget guards apply. The profile can share a transaction with text, margins, text layout and grid size, and Parser checks the full normalized candidate on reimport. Tests cover exact unrelated bytes, three rounds in both dialects, Chromium byte parity, and stale-plan and cancellation behavior.

### Native cell fill observations

The [Parser-edited sample](../../tests/fixtures/table-cell-fill-parser-edit.pptx) has one RGB and opacity edit to `D94618` at 60%, one opacity-only edit to 35% on `673EA5`, and one unchanged opaque green cell. LibreOfficeDev 26.8.0.0.alpha0 (2c87e51eeaa2b413ff4ae097b2705eea1995d8e5) on macOS 26.5 (25F71) retained all three literal colors and both stored alpha values across three headless resaves. The input and third-resave PDFs had the same RGB values at one interior sample per cell at 72 DPI. The sampled pixels at `(100, 115)`, `(250, 115)`, and `(400, 115)` were `(232, 144, 116)`, `(202, 188, 224)`, and `(115, 195, 150)`.

PowerPoint for Mac 16.104 (16.104.25121423) on the same macOS opened the sample without a visible repair prompt. The first cell's solid fill was edited in the color dialog to `246CBD` at 45% opacity. The blue cell was visible after save, close and reopen. Independent slide XML inspection confirmed `246CBD` and the persisted alpha value `45098` (45.098% opacity). The other two cells retained their RGB and alpha declarations.

The [retained PowerPoint package](../../tests/fixtures/table-cell-fill-powerpoint-edit.pptx) omits the local account name from core metadata. All other payloads, including the native slide XML, remain intact. The [regression test](../../scripts/table-save-parity.test.mjs) verifies the package and binds the quantized value for another source-preserving save. This evidence covers the three cells in one Transitional table. Other native producers and fill types remain open.

## Existing direct cell border widths

Set `tableCellBorderWidthSaveProfile: "direct-v1"` with content projection and `editSaveProfile: "text-runs-v3"`. The default import and the CLI v1/v2 table manifests keep their existing scope.

Read `report.tableCellBorderWidthSources` for the slide and table identities, zero-based row and compact cell indices, physical side, source path and `expectedEmu`. Each entry binds an existing unqualified `w` attribute on a direct DrawingML `lnL`, `lnR`, `lnT` or `lnB` under the cell's `tcPr`. Widths in Core are points. Multiply by 12,700 for EMUs. Values must round-trip exactly through an integer from 0 to 20,116,800.

- With `field.uniform === false`, edit `style.borders[side].width` on the cloned cell. Turning four individual lines into identical lines would change the Core representation on reopen. Direct-v1 blocks this change. Linked segment edits have a separate [uniform conversion check](#equalizing-segment-widths).
- With `field.uniform === true`, edit `style.stroke.width` once. All four lines must have direct, matching widths. The report lists four sources, and one logical `tableCellBorderWidth` change records the sides and before/after point values.
- In `direct-v1`, merged cells, implicit widths and inherited lines have no targets. All profiles exclude unsupported lines even when their fallback width happens to equal an explicit zero. This profile preserves paint, dash, neighboring lines and shared styles. Changing the width of a line with no paint leaves it invisible.

### Native border width observations

A two-cell table with solid blue one-point lines was edited through Parser to give the first cell a three-point stroke. LibreOfficeDev Impress 26.8.0.0.alpha0 (2c87e51) converted the resulting PPTX to PPTX three times in headless mode. On the first resave each edited edge changed from 38,100 to 38,160 EMUs and each control edge from 12,700 to 12,240 EMUs. Both sets stayed stable on the next two resaves. Parser then saved the first cell at two points from each of the three files. Independent ZIP inspection compared all 15 payloads per file and found only the four expected replacements to 25,400 EMUs.

The [PowerPoint fill fixture](../../tests/fixtures/table-cell-fill-powerpoint-edit.pptx) has twelve explicit line widths. The [parity test](../../scripts/table-save-parity.test.mjs) rebinds them and changes the first four alongside RGB and alpha. The [interactive border sample](#powerpoint-interactive-border-edits) covers an ordinary left edge and a merged bottom edge.

## Merged cell border widths

Use `tableCellBorderWidthSaveProfile: "merged-v2"` with content projection and `text-runs-v3`. It includes the unmerged targets of `direct-v1`. The existing profile continues to exclude merged cells.

Each `tableCellBorderWidthSources` entry identifies a physical attribute. The row and compact cell indices always select the logical anchor. Change its width once in Core, even when several sources share that path.

- If continuation cells declare no borders, the reader uses the anchor's own lines. Those sources have `field.mergedAnchor === true`.
- For a segmented perimeter, `field.segmentIndex` starts at zero, increasing down vertical edges or across horizontal edges. Each logical side requires a complete run of equal projected strokes with explicit widths. An additional right or bottom declaration on the anchor must agree and is written alongside the perimeter with `field.mergedAnchor === true`.
- A uniform stroke needs four complete sides. For separate borders, an incomplete or conflicting side stays unavailable while independent complete sides can still change. Interior continuation lines and neighboring cells keep their original bytes. The visible shared edge may still be determined by the neighbor.
- Each collected segment counts against `maxReportFindings`. A change reports each logical side once. Candidate verification rechecks every physical source, role and value. A refused mixed edit leaves the original package untouched.

### Shared merged border widths

Use `tableCellBorderWidthSaveProfile: "shared-v3"` with content projection and `editSaveProfile: "text-runs-v3"`. The [typed example](../examples/table-shared-width.ts) edits a shared edge of a top-level table. The [CLI v4 manifest](cli-save.md#shared-table-border-widths) exposes each group as one target. Earlier profiles and manifests cannot edit individual owners of a confirmed conflict.

This profile groups bottom and right edges of merges spanning at least two rows and two columns. The anchor and every facing ordinary cell must agree on a visible direct stroke. Every perimeter segment must have a supported visible stroke. Their widths and colors can differ from the anchor and from one another. Every width needs its own direct source. A missing binding or a uniform four-sided Core stroke on any participant withholds the entire group. Other edges follow the merged-v2 rules.

1. Select entries in `report.tableCellBorderWidthSources` by slide, element and `field.sharedEdge`. The group identifies its merged anchor by compact row and cell indices, side and span. Each entry's own `field` identifies the Core cell and side it represents. Its `expectedEmu` describes the actual XML attribute, which can differ from the preview.
2. For a span of N, expect one merged anchor, N perimeter segments and N facing lines. Skip entries with a defined `segmentIndex` when editing Core. The anchor already represents those segments.
3. Change all N + 1 Core widths to the same positive value in points, exactly representable in 1–20,116,800 EMUs. Save once. A partial, zero or inconsistent update blocks the whole transaction, including unrelated text changes. A no-op preserves the original discrepancies.
4. Reimport the result for the next edit. The group persists when all widths agree. Paint, dash and theme references remain untouched, so different perimeter colors can still trigger the preview fallback.

The [Node and Chromium test](../../scripts/table-borders-parity.test.mjs) changes all five widths of the second slide's lower edge to 38,100 EMUs, compares every package payload and verifies both black 3 pt SVG segments on reimport. PowerPoint for Mac 16.104 opened this candidate without a visible repair prompt. After changing the control cell to `Bottom C!`, saving, closing and reopening, the lower edge remained continuous and black. All five XML widths remained 38,100 EMUs. The two continuation colors remained `AAAA00` and the other three lines retained `tx1`. Parser then changed the same group to 2 pt. The [execution record](../planning/execution-record.md#coordinated-shared-table-widths) records the file checks. This observation covers one bottom edge.

### Unequal continuations after an anchor edit

In the [PowerPoint sample](../../tests/fixtures/table-border-powerpoint-segmented.pptx), slide 2 has a 2 × 2 merge. The anchor and both ordinary cells on its right store 38,100 EMUs and theme text color. The two physical right segments still store 50,800 EMUs in green and 63,500 EMUs in blue. After a 3 pt right border was applied in Table Design, PowerPoint displayed a continuous black line on reopen.

Parser uses the confirmed anchor for the merged side and records the conflicting perimeter as a preview fallback. Each source retains its own expected width. A shared change to 4.5 pt updates all five widths to 57,150 EMUs and leaves every paint declaration intact. PowerPoint 16.104 retained those widths and colors through a text edit, save and reopen.

An absent or invisible anchor, missing or hidden segment, unsupported stroke or disagreeing neighbor prevents this override. Shared-v3 does not edit distinct segments individually. No-op and unrelated text saves preserve the original declarations.

### Individual merged border segments

Use `tableCellBorderWidthSaveProfile: "segments-v4"` with content projection and `editSaveProfile: "text-runs-v3"`. This includes shared-v3. A confirmed PowerPoint whole-edge edit takes precedence over old continuation strokes.

On a nonuniform side, an ordinary cell facing the merge can supply one visible segment. Its direct line and the physical perimeter stroke must match in width, paint, dash and endpoints. The first right or bottom segment also needs a matching anchor line when the anchor lies outside that perimeter. Hidden, disputed, implicit or unsupported lines and facing cells represented by a uniform stroke do not expose an independent segment target. A gap keeps its position in the numbering.

1. In `report.tableCellBorderWidthSources`, select `field.segmentOf.role === "facing"`. The nested row and compact cell indices identify the merge. Its `side` and zero-based `index` locate the segment from left to right or top to bottom.
2. Use the outer field's row, compact cell and side to change the facing cell's `style.borders[side].width` once, in points. The [typed example](../examples/table-segment-width.ts) shows both coordinate systems. Parser updates the facing and perimeter widths together, including the extra anchor when present. Each source counts against the binding limit.
3. Use a positive width exactly representable in 1–20,116,800 EMUs. Reimport before the next change. When the widths become equal, follow the [uniform border rules](#equalizing-segment-widths). The width profile alone keeps paint and dash read-only.

The [CLI v5 manifest](cli-save.md#individual-table-border-segments) addresses the merge directly. [Node and Chromium tests](../../scripts/table-borders-parity.test.mjs) compare complete output bytes and verify all ten changed XML attributes for four segment edits.

### Segment colors

Add `tableCellBorderColorSaveProfile: "segments-rgb-v1"` to the `segments-v4` options above. In the [typed example](../examples/table-segment-width.ts), select from `report.tableCellBorderColorSources` with the same facing-role predicate. Replace the width assignment with:

```ts
if (line.paint?.type !== "solid") throw new Error("Missing solid border.");
line.paint.color = "FF9900";
```

Each participating line must have a matching direct `solidFill/srgbClr/@val`. An optional single alpha survives unchanged. Theme colors, transforms, hidden lines and conflicting copies have no color target. This profile does not create lines, recolor uniform sides or change dash or opacity. Each physical source counts against the binding limit. Its `expected` is uppercase even for lowercase XML. A single `tableCellBorderColor` change reports the facing side and both RGB values.

You can change width and color together. If the last difference disappears, the [uniform border checks](#equalizing-segment-widths) also apply to color edits. Reimport to discover the remaining targets. The [CLI v6 manifest](cli-save.md#segment-colors) uses the merge coordinates directly.

### Complete merged edge colors

Use `tableCellBorderColorSaveProfile: "edges-rgb-v2"` with `tableCellBorderWidthSaveProfile: "segments-v4"`, content projection and `editSaveProfile: "text-runs-v3"`. This retains the [segment targets](#segment-colors) and adds `report.tableCellEdgeColorSources`. After making all segments on one side match, reimport the result to discover its complete edge.

1. Select a slide and table, then group by `field.edge.rowIndex`, `cellIndex` and `side` on the merged cell. The edge gives the physical span and source count. Each source has its own `field.rowIndex`, `cellIndex` and `side` for the Core edit.
2. On a cloned table change `style.borders[side].paint.color` for the `merged` and all `facing` entries to the same six uppercase RGB digits. Skip `perimeter` copies. An outside edge has no facing cells. The [typed example](../examples/table-edge-color.ts) and [CLI v7](cli-save.md#complete-merged-edge-colors) show both approaches.
3. Save once. Parser checks every physical source, including additional right or bottom anchor lines. A partial or inconsistent batch blocks publication. The report counts each changed Core side once. `expected` is the projected RGB and `sourceRgb` is the direct XML color in uppercase. They can differ when PowerPoint left earlier perimeter colors under a confirmed anchor. Recoloring updates those copies too. No-op saves retain their original bytes.

All participating lines need a direct width and simple visible RGB paint. Interior edges require matching ordinary neighbors across the full span. Missing copies, hidden lines, themes, unsupported modifiers, adjacent merges and a cell represented by one four-sided `style.stroke` have no individual whole-edge target. Existing dash and opacity survive unchanged. A change that would collapse four independent sides into a single stroke is blocked.

### Uniform merged perimeter colors

A merged cell with four identical sides can import as one `style.stroke`. Use `tableCellBorderColorSaveProfile: "perimeter-rgb-v3"` with `segments-v4` and the same content and text options as above. This includes the earlier color targets. Inspect again after [equalizing segment widths](#equalizing-segment-widths).

In `report.tableCellEdgeColorSources`, select entries marked `field.uniformPerimeter` for one slide, table and merged cell. Match `field.edge.rowIndex` and `field.edge.cellIndex` across **all four sides**. The physical side on each entry identifies its source. The [typed example](../examples/table-edge-color.ts) accepts `"all"` to edit the full group.

- Change the single `merged` entry through `style.stroke.paint.color`. The change report records one `tableCellPerimeterColor` with the previous and new RGB values.
- Set each `facing` cell's `style.borders[field.side].paint.color` to the same value. Each facing change reports `tableCellBorderColor`. Skip `perimeter` copies.
- Save once. Parser verifies every original XML source. The [CLI v8 target](cli-save.md#uniform-merged-perimeter-colors) performs this coordination automatically.

The entire group requires four [complete sides](#complete-merged-edge-colors), including direct visible RGB and matching ordinary neighbors wherever the edge is inside the table. A neighbor whose four sides share one stroke prevents the edit because its other three sides would change too. Missing sources withhold the entire group. Width eligibility stays unchanged. The profile does not split a uniform stroke into independently editable sides.

### Adjacent merged borders

With content projection and `text-runs-v3`, select `tableCellBorderWidthSaveProfile: "adjacent-v5"`. Add `tableCellBorderColorSaveProfile: "perimeter-rgb-v3"` for direct RGB edits. The earlier profiles keep their original discovery rules.

When both sides contain merges, a shared edge ends where **both** sides have a cell boundary. Two cells spanning 2 + 2 slots opposite cells spanning 1 + 3 form one group. A 2 + 2 split on both sides gives two independent groups. The first cell above or to the left supplies the compact row and cell indices and the `bottom` or `right` address. Group within the same slide and table.

- For widths, find `sharedEdge.adjacent` in `tableCellBorderWidthSources`. Follow the [typed example](../examples/table-shared-width.ts) to set each owner's border width in points. Skip extra anchor hints and nonzero local segment indices.
- For RGB, find `edge.adjacent` in `tableCellEdgeColorSources`. Set `style.borders[field.side].paint.color` for every `merged` and `facing` entry. Here `facing` includes every additional owner, even another merge on the same side. Skip `perimeter` copies.
- Apply the same value for each changed property across the group in one save. The source count includes visible declarations on both perimeters and any matching extra anchor declarations. Partial or conflicting edits block the save.

Discovery requires matching visible strokes, direct perimeter sources and independently addressable sides. A missing continuation, conflicting hint or uniform four-sided owner can withhold the group. Reinspect after native edits because PowerPoint can [simplify the grid](../planning/execution-record.md#editing-adjacent-merged-borders).

PowerPoint can leave [explicitly hidden trailing copies](../planning/execution-record.md#reediting-compacted-table-borders) after a visible prefix. The adjacent profile accepts zero-width `noFill` lines with an optional solid dash on one side if the opposite side still paints the full boundary. It preserves those XML lines unchanged and excludes them from editable source counts. A hidden first slot, internal gap, suppression on both sides or absent line still prevents group discovery.

### Equalizing segment widths

With `segments-v4`, setting the last differing width can turn a segmented side into a single border. For example, changing the lower segment of a 1 pt and 2 pt blue edge to 1 pt produces a 1 pt blue border. The file keeps its original cell structure and only the requested width attributes change.

Parser checks every segment, including unchanged ones. Each visible physical stroke needs its own matching ordinary neighbor and any separate first-segment anchor line. All final strokes must agree in paint, width, dash and endpoints for the side to become uniform. Differently colored segments stay distinct at equal widths. Hidden gaps remain gaps. An incomplete or disputed set cannot justify a new uniform edge and fails validation with `save-candidate-invalid`.

The prepared document keeps the requested edits. Reimport the saved bytes to see the new anchor border and discover the next targets. Identical strokes on all four sides can become a single cell stroke. A shared width that would also change unrelated sides of such a cell stays unavailable. Where the requirements for [shared widths](#shared-merged-border-widths) hold, use the new group for a subsequent edit. The old segment indices no longer identify independent targets on that side.

### Impress merged border observations

LibreOfficeDev Impress 26.8.0.0.alpha0 (2c87e51) resaved the [border deck](../../tests/fixtures/table-borders.mjs) three times after Parser edited the second slide's merged bottom edge to 5 pt and the third slide's right and bottom edges to 6 and 5 pt. The [cross-package test](../../scripts/table-borders-parity.test.mjs) verifies the original Parser output against explicit physical slots.

On slide 2, Impress kept the 2 × 2 span in its 3 × 3 grid. It changed the bottom anchor width from 63,500 to 63,360 EMUs, removed the explicit bottom widths on both continuations and added continuation text formatting. Parser kept the table source-only on all three reimports.

On slide 3, Impress collapsed the wholly merged 3 × 3 grid to a single ordinary cell. The right and bottom widths became 76,320 and 63,360 EMUs. Both slides retained their first-resave structure and widths through round three. A subsequent Parser edit to the ordinary cell's right edge changed only that attribute in each resaved package. These observations leave native merge preservation open.

### PowerPoint interactive border edits

PowerPoint for Mac 16.104 (16.104.25121423) on macOS 26.5 (25F71) opened a three-slide [border deck](../../tests/fixtures/table-borders.mjs) generated with `theme: false`. Before native editing, CLI table manifest v3 set the first cell's left border on slide 1 to 6 pt, the 2 × 2 anchor's bottom border on slide 2 to 5 pt, and the wholly merged 3 × 3 table's right and bottom borders on slide 3 to 6 and 5 pt. On slide 2 the lower edge initially displayed two different thicknesses. The neighboring cells still had their own 2 pt top borders.

In Table Design, the pen weight and border commands applied a 4.5 pt bottom border to the merged cell on slide 2 and a 2.25 pt left border to the first cell on slide 1. The presentation was saved, closed and reopened without a visible repair prompt. The [retained file](../../tests/fixtures/table-border-powerpoint-edit.pptx) replaces the local creator and last editor in core metadata with PPTKit. All other payloads match the PowerPoint save.

| Location | PowerPoint save | Parser and CLI result |
| --- | --- | --- |
| Ordinary left edge | 28,575 EMUs, theme text color, flat cap and empty round join | Projects as a 2.25 pt black line. The original width can be edited again. |
| 2 × 2 bottom edge | Anchor and both neighbors below store 57,150 EMUs. The two continuations still store 63,500. | PowerPoint and SVG show a continuous 4.5 pt black edge. The merged bottom and both facing top widths stay unavailable in merged-v2. [Shared-v3](#shared-merged-border-widths) accepts a coordinated update. |
| 3 × 3 right edge | The anchor and all three perimeter lines retain 76,200 EMUs. | One CLI target updates four locations together. |

[Chromium checks](../../scripts/table-borders-parity.test.mjs) compare raw XML slots, Node and browser discovery, and the SVG left edge and both merged bottom segments. See the [shared edge fallback](table-borders.md#merged-anchor-conflicts) for the exact preview and save conditions. [CLI tests](../../packages/cli/test/table-edits.test.mjs) reject the conflicting edge in a mixed save and verify three successful edit rounds on slides 1 and 3. The final round restores all original package payloads. This covers one interactive PowerPoint save and reopen. It does not establish a general rule for resolving shared border conflicts.
