# Canonical Presentation IR v2

An additive optional [script-font extension](../api/script-fonts.md) carries `eastAsianFontFamily` and `complexScriptFontFamily` on normalized runs. Missing slots use `fontFamily`; absent/cleared slots are omitted, preserving legacy IR shape. Authoring null resets do not appear in IR. Resolved preview/measurement fragments do not replace author run identities or text.

Canonical Presentation IR is the stable, format-independent contract between Core and downstream layout, preview, parser, and exporter work. The implemented version is identified by `irVersion: 2`.

## Top-level shape

```ts
interface NormalizedPresentation {
  irVersion: 2;
  id: string;
  metadata: NormalizedPresentationMetadata;
  size: PresentationSize;
  theme: NormalizedPresentationTheme;
  slides: NormalizedSlide[];
  assets: NormalizedAsset[];
  layouts: NormalizedSlideLayout[];
}
```

The IR contains data only. It has no authoring methods, filesystem handles, network clients, OOXML fragments, relationship IDs, or package paths.

An authored numbered paragraph may declare `startAt: "continue"` under the constraints in [text and styles](../api/core/text-and-styles.md). Core resolves that dependency to a numeric start in the IR. The authoring declaration remains in the document; the IR and fresh PPTX do not encode the dependency, so it cannot be reconstructed by fresh import.

Paragraph `tabStops`, when authored or inherited, are carried as an optional ordered array in IR; absence remains distinct from an explicit empty array. Fresh export emits these as DrawingML tab stops. Content import maps explicitly positioned and aligned ordered lists under the bounded profile documented in [text and styles](../api/core/text-and-styles.md). Browser measurement applies a restricted explicit-stop profile; current SVG preview does not apply them.

## Metadata, theme, and assets

```ts
interface NormalizedPresentationMetadata {
  title: string;
  author: string;
  company?: string;
  manager?: string;
  templateName?: string;
  subject?: string;
  category?: string;
  contentStatus?: string;
  identifier?: string;
  lastModifiedBy?: string;
  version?: string;
  createdAt?: string;
  modifiedAt?: string;
  lastPrintedAt?: string;
  customProperties?: readonly CustomDocumentProperty[];
  description?: string;
  language: string;
  keywords: string[];
  keywordContent?: KeywordContent;
  revision: number;
}

interface NormalizedPresentationTheme {
  name: string;
  colors: Record<ThemeColorRole, string>;
  fonts: { heading: string; body: string };
}

interface NormalizedAsset {
  id: string;
  kind: "image";
  source: { type: "path" | "url"; value: string }
    | { type: "bytes"; encoding: "base64"; value: string };
  mimeType?: string;
  width?: number;
  height?: number;
  accessibility: { description?: string; decorative: boolean };
  dedupeKey?: string;
}
```

Theme colors remain semantic inputs for elements but every theme role maps to a concrete RGB value in the normalized presentation.

## Slide and layout schema

```ts
interface NormalizedSlideLayout {
  id: string;
  name: string;
  background: NormalizedPaint;
  elements: NormalizedElement[];
  placeholders: NormalizedPlaceholderDefinition[];
}

interface NormalizedSlide {
  id: string;
  layoutId: string;
  background: NormalizedPaint;
  backgroundSource: "slide" | "layout" | "theme";
  elements: NormalizedElement[];
  notes: NormalizedTextParagraph[];
  eventTimeline?: NormalizedSlideEventTimeline;
  hidden: boolean;
  section?: string;
  tags: string[];
  customData: Record<string, JsonValue>;
}

interface NormalizedPlaceholderDefinition {
  key: string;
  index?: number; // Explicit layout-local unsigned identity; omitted when unauthored.
  kind: "title" | "subtitle" | "body" | "image" |
    "table" | "footer" | "slideNumber";
  box: Box;
  textStyle: {
    frame: NormalizedTextFrameStyle;
    paragraph: NormalizedTextParagraphStyle;
    run: NormalizedTextRunStyle;
  };
}
```

## Common element schema

```ts
interface NormalizedElementBase {
  id: string;
  name: string;
  box: Box;
  transform: { rotation: number; flipH: boolean; flipV: boolean };
  opacity: number;
  hidden: boolean;
  accessibility: { description?: string; decorative: boolean };
  action?:
    | { type: "url"; url: string; tooltip?: string }
    | { type: "slide"; slideId: string; tooltip?: string };
  placeholderKey?: string;
}
```

## Type-specific element schema

```ts
interface NormalizedTextElement extends NormalizedElementBase {
  type: "text";
  content: NormalizedTextParagraph[];
  plainText: string;
  frame: NormalizedTextFrameStyle;
}

interface NormalizedImageElement extends NormalizedElementBase {
  type: "image";
  assetId: string;
  fit: "stretch" | "contain" | "cover" | "crop";
  crop: { left: number; top: number; right: number; bottom: number };
}

interface NormalizedShapeElement extends NormalizedElementBase {
  type: "shape";
  shape: "rect" | "roundRect" | "ellipse" | "triangle" |
    "diamond" | "arrow" | "chevron";
  style: NormalizedShapeStyle;
  text?: {
    content: NormalizedTextParagraph[];
    plainText: string;
    frame: NormalizedTextFrameStyle;
  };
}

interface NormalizedConnectorElement extends NormalizedElementBase {
  type: "connector";
  start: Point | { elementId: string; anchor?: ConnectorAnchor };
  end: Point | { elementId: string; anchor?: ConnectorAnchor };
  route: Point[];
  style: NormalizedStrokeStyle;
}

interface NormalizedGroupElement extends NormalizedElementBase {
  type: "group";
  coordinateSize: Size;
  children: NormalizedElement[];
}

interface NormalizedTableElement extends NormalizedElementBase {
  type: "table";
  columns: number[];
  rows: Array<{
    height: number;
    cells: Array<{
      content: NormalizedTextParagraph[];
      rowSpan: number;
      colSpan: number;
      style: NormalizedTableCellStyle;
    }>;
  }>;
}

type NormalizedChartElement =
  | NormalizedBarChartElement
  | NormalizedLineChartElement
  | NormalizedPieChartElement;

interface NormalizedChartBase extends NormalizedElementBase {
  type: "chart";
  categories: string[];
  title?: string;
  titleStyle: NormalizedChartTextStyle;
  legend: {
    visible: boolean;
    position: "right" | "bottom";
    textStyle: NormalizedChartTextStyle;
  };
  style: { chartArea: NormalizedPaint; plotArea: NormalizedPaint };
}

interface NormalizedCartesianChartBase extends NormalizedChartBase {
  axes: {
    category: NormalizedCategoryAxis;
    value: NormalizedValueAxis;
  };
}

interface NormalizedBarChartElement extends NormalizedCartesianChartBase {
  chartType: "bar";
  orientation: "vertical" | "horizontal";
  grouping: "clustered" | "stacked" | "percentStacked";
  categoryGap: number;
  seriesGap: number;
  series: NormalizedChartSeriesBase[];
}

interface NormalizedLineChartElement extends NormalizedCartesianChartBase {
  chartType: "line";
  series: Array<NormalizedChartSeriesBase & {
    line: false | NormalizedStrokeStyle;
    marker: false | NormalizedChartMarkerStyle;
  }>;
}

interface NormalizedPieChartElement extends NormalizedChartBase {
  chartType: "pie";
  series: Array<NormalizedChartSeriesBase & { pointColors: string[] }>;
}
```

All chart colors, font properties, axes, gridlines, ticks, marker styles, and
type-specific options are explicit in IR v2. Value-axis `scale` is either
`"auto"` or `{ min, max, majorUnit }`; automatic tick calculation belongs to
Layout. Bar direction remains a semantic `orientation`, while exporters map it
to their own vocabulary (for example OOXML `barDir`).

`NormalizedElement` is the union of these seven interfaces. A shape may optionally
carry an editable text body; this remains one element with one identity rather
than becoming a shape plus an independent text element.

## Normalized style schema

```ts
type NormalizedPaint =
  | { type: "none" }
  | { type: "solid"; color: ColorValue; opacity: number };

interface NormalizedStrokeStyle {
  paint: NormalizedPaint;
  width: number;
  dash: "solid" | "dash" | "dot" | "dashDot";
  beginArrow: ArrowType;
  endArrow: ArrowType;
}

interface NormalizedTextFrameStyle {
  margin: { top: number; right: number; bottom: number; left: number };
  verticalAlign: "top" | "middle" | "bottom";
  wrap: boolean;
  autoFit:
    | { mode: "none" }
    | { mode: "shrink"; fontScale: number }
    | { mode: "resize" };
}

interface NormalizedTextParagraph {
  runs: NormalizedTextRun[];
  style: {
    align: "left" | "center" | "right" | "justify";
    indent: number;
    hanging: number;
    lineSpacing: number;
    spaceBefore: number;
    spaceAfter: number;
    bullet: NormalizedTextBullet;
  };
}

interface NormalizedTextRun {
  text: string;
  style: {
    fontFamily: string | { theme: "heading" | "body" };
    fontSize: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    color: ColorValue;
    // Optional additive IR v2 field; absent means fully opaque.
    colorOpacity?: number;
    language: string;
  };
  action?: ElementAction;
}
```

Shape styles contain explicit `fill` and `stroke`. Table cell styles contain explicit fill, stroke, four margins, and vertical alignment.

## Invariants

- Every slide, element, nested group child, asset, and layout has a stable ID.
- Element IDs are globally unique within the document.
- All geometry uses points; crop values use normalized `0..1` fractions.
- Array order is semantic presentation/drawing order; no `zIndex` exists.
- Every element has an explicit name, box, transform, opacity, hidden state, and accessibility object.
- Every paint, stroke, text style, crop, fit, table span/style, background, metadata field, theme role, and placeholder text style is materialized.
- Text is always paragraphs containing runs; text elements additionally contain `plainText`.
- Slides reference layouts by stable ID and record the source of their effective background.
- References have passed Core validation before ordinary normalization returns.
- Output shares no mutable references with authoring state.

## Slide and layout semantics

Normalized slides contain layout identity, effective background and source, slide-local elements, structured notes, hidden state, optional section, tags, and JSON-compatible custom data.

Normalized layouts contain a stable ID/name, effective background, static elements, and typed placeholders. Placeholder definitions include explicit boxes and fully normalized frame, paragraph, and run defaults. The optional [explicit index](decisions/0059-explicit-placeholder-indices.md) is retained only when authored; generated export ordinals never become normalized identities. Unindexed IR remains unchanged.

Layout elements are not copied into slide-local element arrays. Downstream consumers combine the referenced layout and slide while preserving their distinct semantics.

## Elements

IR v2 supports text, image, shape, connector, group, table, and chart elements.

- Text contains structured paragraphs/runs and a normalized frame.
- Images contain stable asset references, explicit fit mode, and four crop edges.
- Shapes contain a preset semantic shape and explicit fill/stroke.
- Connectors retain point or element-anchor intent until Layout resolves it.
- Groups retain a local coordinate size and recursively normalized children.
- Tables contain explicit column widths, row heights, cell spans, rich text, and cell styles.
- Charts contain a chart type, categories, data series with colors, axis/legend visibility, an optional title, a derived legend position, and per-category pie slice colors. Bar category ticks default to `none`; line category ticks default to `outside`, allowing Layout to preserve each native chart family's category placement without misleading boundary ticks.

## Default ownership

Core normalization is the sole owner of business defaults and semantic inheritance. Layout may resolve geometry, and exporters may map values to format-specific constructs, but neither stage chooses missing fonts, colors, borders, or text behavior.

## Versioning

Incompatible changes require a new `irVersion`. The repository is pre-release and does not maintain a parallel compatibility layer for superseded unpublished IR shapes. Documentation, tests, Layout, and exporters move together when the version changes.

See [Core Authoring Model](core-authoring-model.md) for the design rationale and [Core validation and IR API](../api/core/validation-and-ir.md) for callable behavior.

## Optional page transition

Slides may carry an optional `transition` record for the experimental [Fade profile](../api/slide-transitions.md). Absent transitions add no default field to existing IR. It contains semantic milliseconds/advance values, not OOXML, clocks or mutable playback state.

## Optional foreground event plan

`NormalizedSlide.eventTimeline?: NormalizedSlideEventTimeline` is an additive optional experimental IR v2 field with its own schema version. Core derives it from owned authored stages and actual IDs; absent input stays absent. Its `pptkit-slide-event-timeline-v1` wrapper retains the complete authored source tree and compiled plan, including group topology/IDs in source. It contains semantic page/object/trigger identities and finite schedules, no source timing/drawing IDs, XML or mutable clocks. Layout validates both representations by recompiling source and comparing the entire plan. JSON/Layout retain detached copies and validate actual owner/target presence. See [transport/output gates](../api/slide-event-timeline.md) and [ADR0037](decisions/0037-slide-event-target-transport.md). Native adapters remain unimplemented; new writers reject by default and only explicit omission permits static loss. Consumers of this extension must preserve or explicitly reject it instead of silently stripping unknown timing.

Normalized tables may carry `styleSource: "materialized-regions"` to identify effective cells derived from [regional authoring](../api/table-style.md). All cell values are resolved; the authoring `style` definition is absent. Optional native table switches survive as `nativeFirstRowStyle` and `nativeTableStyleFlags`, independently of resolved cells and accessibility roles. Exporters report the loss of reusable native region rules independently of effective direct formatting.

The additive [script font map extension](decisions/0048-script-font-maps-and-language-selection.md) stores optional normalized per-script family dictionaries. Null/reset and empty maps are authoring-only; absent maps preserve legacy IR shape. Map semantics and concrete native-output materialization have separate fidelity contracts.


## Optional master artwork and inherited-shape visibility

`masters[].elements?: NormalizedElement[]` stores a shared ordinary-artwork collection, absent for legacy master inputs. `layouts[].showMasterShapes?: boolean` and `slides[].showInheritedShapes?: boolean` preserve explicit false/true while omission selects the existing visible default. Background and local placeholder content are independent. The optional extension does not flatten shared elements into slides or introduce source-format identities; Layout resolves its own `LayoutSlideMaster` collection before consumers render. See [ownership and compatibility](../api/master-artwork.md).
