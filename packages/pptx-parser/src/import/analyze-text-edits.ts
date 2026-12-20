import type { SectionNameBinding } from "./section-name-bindings.js";
import type { CustomDocumentProperty, NormalizedElement, NormalizedPresentation, NormalizedTextParagraph } from "@pptkit/core";
import type { XmlTextEdit } from "../preservation/xml-text-source.js";
import { PptxImportError, type ImportDiagnostic, type PptxSaveChange, type PptxSessionLimits } from "../types/import.js";
import type { ChartValueBinding, ChartValueProposal } from "./chart-value-bindings.js";
import type { ChartLabelBinding, ChartLabelEditProposal } from "./chart-label-bindings.js";
import type { ChartSeriesOrderProposal } from "./chart-series-order.js";
import type { TextRunBinding } from "./text-run-bindings.js";
import type { DrawingDescriptionBinding } from "./drawing-description-binding.js";
import { sourceIntegerAccepts, sourceRealAccepts } from "./project-custom-properties.js";
import { formatExactCurrency } from "../metadata/currency-text.js";
import { encodeTableValue, isTableTextLayoutValue, tableScalarTarget, type TableScalarBinding } from "./table-scalar-bindings.js";

export interface TextEditGuard {
  readonly part?: string;
  readonly sourceObjectId?: string;
  readonly diagnostic: ImportDiagnostic;
}
export interface BoundXmlTextEdit extends XmlTextEdit {
  readonly rawRunElementIndex?: number;
  readonly rawParagraphElementIndex?: number;
  readonly rawMetadataRootElementIndex?: number;
  readonly rawKeywordsElementIndex?: number;
  readonly rawExtendedRootNamespace?: string;
  readonly rawCustomPropertyElementIndex?: number;
  readonly rawCustomRootNamespace?: string;
}
export interface TextEditAnalysis {
  readonly changes: readonly PptxSaveChange[];
  readonly diagnostics: readonly ImportDiagnostic[];
  readonly parts: ReadonlyMap<string, readonly BoundXmlTextEdit[]>;
  readonly chartValues: readonly ChartValueProposal[];
  readonly chartLabels?: readonly ChartLabelEditProposal[];
  /** Internal candidate only; no public profile authorizes order changes yet. */
  readonly chartOrders?: readonly ChartSeriesOrderProposal[];
  readonly sectionBoundaries?: readonly { readonly binding: SectionNameBinding; readonly after: readonly string[] }[];
  readonly sectionNames?: readonly { readonly binding: SectionNameBinding; readonly value?: string }[];
  readonly firstSlideNumber?: { readonly part: string; readonly elementIndex: number; readonly namespace: string; readonly expected?: string; readonly value?: number };
  readonly descriptions?: readonly { readonly binding: DrawingDescriptionBinding; readonly value?: string }[];
  readonly customNames?: readonly { readonly binding: CustomPropertyBinding; readonly value: string }[];
  readonly customRemovals?: readonly CustomPropertyBinding[];
  readonly customInsertions?: readonly { readonly source: CustomPropertyInsertionSource; readonly id: number; readonly property: CustomDocumentProperty; readonly index: number }[];
  readonly metadataInsertions?: readonly { readonly binding: CoreMetadataBinding; readonly value: string }[];
  readonly metadataRemovals?: readonly CoreMetadataBinding[];
  readonly slideVisibility?: readonly { readonly binding: SlideVisibilityBinding; readonly hidden: boolean }[];
  readonly tableSegmentSources?: readonly TableScalarBinding[];
  readonly tableScalars?: readonly { readonly binding: TableScalarBinding; readonly replacement: string; readonly value: TableScalarBinding["baseline"] }[];
}
export interface CoreMetadataBinding {
  readonly keywordValue?: { readonly segmentIndex: number; readonly parentIndex: number };
  readonly field: import("../types/import.js").ImportedCoreMetadataSource["field"]; readonly part: string; readonly elementIndex: number; readonly rootElementIndex: number; readonly namespace: string; readonly local: string; readonly baseline: string | undefined; readonly lexical?: string; readonly insert?: true; readonly create?: { readonly dialect: "strict" | "transitional"; readonly relationshipId: string }; readonly extendedRootNamespace?: string; readonly removable?: true }
export interface CustomPropertyInsertionSource { readonly part: string; readonly rootNamespace: string; readonly valueNamespace: string; readonly usedIds: ReadonlySet<number>; readonly reservedNames: ReadonlySet<string>; readonly create?: { readonly dialect: "strict" | "transitional"; readonly relationshipId: string } }
export interface CustomPropertyBinding { readonly index: number; readonly part: string; readonly propertyElementIndex: number; readonly valueElementIndex: number; readonly rootNamespace: string; readonly valueNamespace: string; readonly local: string; readonly baseline: string | number | boolean; readonly lexical: string; readonly baselineName?: string; readonly lexicalName?: string; readonly reservedNames?: ReadonlySet<string>; readonly sourceObjectId: string }
export interface SlideVisibilityBinding { readonly slideId: string; readonly part: string; readonly elementIndex: number; readonly namespace: string; readonly expected?: string; readonly baseline: boolean }
export interface FirstSlideNumberBinding { readonly part: string; readonly elementIndex: number; readonly namespace: string; readonly expected?: string; readonly baseline?: number; readonly allowPresenceChange: boolean }
const runIdentity = (slideId: string, elementId: string | undefined, p: number, r: number, cell?: { rowIndex: number; cellIndex: number }): string => JSON.stringify([slideId, elementId, p, r, ...(cell ? [cell.rowIndex, cell.cellIndex] : [])]);
const identity = (binding: TextRunBinding): string => runIdentity(binding.slideId, binding.elementId, binding.paragraphIndex, binding.runIndex, binding.owner === "table-cell" ? binding : undefined);
const sourceKey = (binding: TextRunBinding): string => JSON.stringify([binding.source.part, binding.sourceElementIndex]);
const token = (value: string): string => value.replaceAll("~", "~0").replaceAll("/", "~1");

/** Pure snapshot analysis; no package access, mutation, hashing or writer calls. */
export async function analyzeTextEdits(
  baseline: NormalizedPresentation, candidate: NormalizedPresentation,
  bindings: readonly TextRunBinding[], guards: readonly TextEditGuard[],
  limits: Readonly<PptxSessionLimits>, checkpoint: () => Promise<void>, chartBindings: readonly ChartValueBinding[] = [], firstNumberBinding?: FirstSlideNumberBinding, slideVisibilityBindings: readonly SlideVisibilityBinding[] = [], metadataBindings: readonly CoreMetadataBinding[] = [], customPropertyBindings: readonly CustomPropertyBinding[] = [], chartLabelBindings: readonly ChartLabelBinding[] = [], sectionBindings: readonly SectionNameBinding[] = [],
  tableScalarBindings: readonly TableScalarBinding[] = [],
): Promise<TextEditAnalysis> {
  const maxWork = limits.maxSaveAnalysisWork!, maxChanges = limits.maxSaveChanges!;
  let work = 0;
  const charge = async (units: number) => {
    work += units;
    if (work > maxWork) throw new PptxImportError("save-limit-exceeded", "Save analysis exceeds maxSaveAnalysisWork.");
    await checkpoint();
  };
  const chartOwners = new Map<string, ChartValueBinding[]>(), chartPaths = new Map<string, ChartValueBinding>();
  for (const binding of chartBindings) { await charge(1); const key = JSON.stringify([binding.slideId, binding.elementId]), list = chartOwners.get(key) ?? []; list.push(binding); chartOwners.set(key, list); }
  const chartValues: ChartValueProposal[] = [];
  const labelOwners = new Map<string, ChartLabelBinding[]>(), labelPaths = new Map<string, ChartLabelBinding>(), chartLabels: ChartLabelEditProposal[] = [];
  for (const binding of chartLabelBindings) { await charge(1); const key = JSON.stringify([binding.slideId, binding.elementId]), list = labelOwners.get(key) ?? []; list.push(binding); labelOwners.set(key, list); }
  const byIdentity = new Map(bindings.map(binding => [identity(binding), binding]));
  const tableOwners = new Set(bindings.filter(binding => binding.owner === "table-cell").map(binding => JSON.stringify([binding.slideId, binding.elementId])));
  const runPaths = new Map<string, TextRunBinding>(), owners = new Map<string, { slideId: string; elementId?: string }>(), textOwners = new Set<string>();
  const tableScalarOwners = new Map<string, TableScalarBinding[]>(), tableScalarPaths = new Map<string, TableScalarBinding[]>();
  const tableSegmentSources: TableScalarBinding[] = [];
  for (const binding of tableScalarBindings) {
    await charge(1);
    if (binding.field.kind === "border-width" && binding.field.segmentOf) tableSegmentSources.push(binding);
    const key = JSON.stringify([binding.slideId, binding.elementId]), group = tableScalarOwners.get(key) ?? [];
    group.push(binding); tableScalarOwners.set(key, group);
  }
  const tableScalars: NonNullable<TextEditAnalysis["tableScalars"]>[number][] = [];
  const recordRuns = async (content: readonly NormalizedTextParagraph[], path: string, slideId: string, elementId?: string, cell?: { rowIndex: number; cellIndex: number }) => {
    for (let p = 0; p < content.length; p++) for (let r = 0; r < content[p]!.runs.length; r++) {
      const runPath = `${path}/${p}/runs/${r}/text`; await charge(runPath.length + 1);
      const binding = byIdentity.get(runIdentity(slideId, elementId, p, r, cell));
      if (binding) runPaths.set(runPath, binding);
    }
  };
  const elements: { element: NormalizedElement; path: string; slideId: string }[] = [];
  for (let i = 0; i < baseline.slides.length; i++) {
    const slide = baseline.slides[i]!;
    owners.set(`/slides/${i}/notes`, { slideId: slide.id });
    await recordRuns(slide.notes, `/slides/${i}/notes`, slide.id);
    for (let j = 0; j < slide.elements.length; j++) elements.push({ element: slide.elements[j]!, path: `/slides/${i}/elements/${j}`, slideId: slide.id });
  }
  while (elements.length) {
    const { element, path, slideId } = elements.pop()!; await charge(path.length + 1);
    owners.set(path, { slideId, elementId: element.id });
    if (element.type === "chart") for (const binding of chartOwners.get(JSON.stringify([slideId, element.id])) ?? []) {
      const field = binding.coordinate === "x" ? "xValues" : binding.coordinate === "y" ? "yValues" : binding.coordinate === "size" ? "sizes" : "values";
      const valuePath = `${path}/series/${binding.seriesIndex}/${field}/${binding.pointIndex}`; await charge(valuePath.length + 1); chartPaths.set(valuePath, binding);
    }
    if (element.type === "chart") for (const binding of labelOwners.get(JSON.stringify([slideId, element.id])) ?? []) {
      const labelPath = binding.seriesIndex === undefined ? `${path}/categories/${binding.categoryIndex}` : `${path}/series/${binding.seriesIndex}/name`; await charge(labelPath.length + 1);
      if (labelPaths.has(labelPath)) throw new PptxImportError("save-candidate-invalid", "Duplicate chart label bindings have the same Core identity.");
      labelPaths.set(labelPath, binding);
    }
    if (element.type === "group") for (let i = 0; i < element.children.length; i++) elements.push({ element: element.children[i]!, path: `${path}/children/${i}`, slideId });
    if (element.type === "table") for (const binding of tableScalarOwners.get(JSON.stringify([slideId, element.id])) ?? []) {
      const target = `${path}/${tableScalarTarget(binding.field).path}`;
      await charge(target.length + 1);
      const group = tableScalarPaths.get(target) ?? [];
      const field = binding.field;
      const previous = group.at(-1);
      if (previous && (field.kind === "border-width" || field.kind === "border-color") && field.segmentOf && previous.field.kind === field.kind && previous.field.segmentOf) {
        const a = previous.field.segmentOf, b = field.segmentOf;
        if (a.rowIndex !== b.rowIndex || a.cellIndex !== b.cellIndex || a.side !== b.side || a.index !== b.index ||
          previous.baseline !== binding.baseline || !(a.role === "facing" && b.role === "perimeter" || a.role === "perimeter" && b.role === "anchor" && b.index === 0)) {
          throw new PptxImportError("save-candidate-invalid", "Inconsistent table segment binding.", binding.source);
        }
      } else if (previous && field.kind === "edge-color" && previous.field.kind === "edge-color") {
        const prior = previous.field;
        const valid = field.edge === prior.edge
          ? prior.segmentIndex !== undefined && (field.edge.adjacent && field.segmentIndex === undefined || (field.segmentIndex ?? field.edge.span) === prior.segmentIndex + 1)
          : field.uniformPerimeter && prior.uniformPerimeter && field.segmentIndex === 0 &&
            !group.some(item => item.field.kind === "edge-color" && item.field.side === field.side);
        if (!valid || binding.baseline !== previous.baseline) {
          throw new PptxImportError("save-candidate-invalid", "Inconsistent whole border color binding.", binding.source);
        }
      } else if (previous && (field.kind !== "border-width" || previous.field.kind !== "border-width" ||
        field.uniform !== previous.field.uniform || binding.baseline !== previous.baseline ||
        (field.side === previous.field.side
          ? previous.field.segmentIndex === undefined || (!field.mergedAnchor && field.segmentIndex !== previous.field.segmentIndex + 1)
          : !field.uniform || group.some(item => item.field.kind === "border-width" && item.field.side === field.side)))) {
        throw new PptxImportError("save-candidate-invalid", "Duplicate table scalar binding.", binding.source);
      }
      group.push(binding);
      tableScalarPaths.set(target, group);
    }
    if (element.type === "table" && tableOwners.has(JSON.stringify([slideId, element.id]))) {
      for (let rowIndex = 0; rowIndex < element.rows.length; rowIndex++) {
        const row = element.rows[rowIndex]!;
        for (let cellIndex = 0; cellIndex < row.cells.length; cellIndex++) {
          await recordRuns(row.cells[cellIndex]!.content, `${path}/rows/${rowIndex}/cells/${cellIndex}/content`, slideId, element.id, { rowIndex, cellIndex });
        }
      }
    }
    const text = element.type === "text" ? element : element.type === "shape" ? element.text : undefined;
    if (!text) continue;
    const textPath = element.type === "text" ? path : `${path}/text`;
    textOwners.add(textPath);
    await recordRuns(text.content, `${textPath}/content`, slideId, element.id);
  }
  const metadataPaths = new Map<string, CoreMetadataBinding>();
  let hasKeywordValues = false;
  for (const binding of metadataBindings) {
    await charge(binding.part.length + binding.field.length + 1);
    if (binding.keywordValue) {
      hasKeywordValues = true;
      metadataPaths.set(`/metadata/keywordContent/segments/${binding.keywordValue.segmentIndex}/value`, binding);
    } else metadataPaths.set(`/metadata/${binding.field}${binding.field === "keywords" ? "/0" : ""}`, binding);
  }
  const metadataEdits: { binding: CoreMetadataBinding; value: string }[] = [];
  const metadataRemovals: CoreMetadataBinding[] = [];
  const customPaths = new Map<string, CustomPropertyBinding>();
  for (const binding of customPropertyBindings) { await charge(binding.part.length + binding.lexical.length + 1); customPaths.set(`/metadata/customProperties/${binding.index}/value`, binding); }
  const customEdits: { binding: CustomPropertyBinding; value: string }[] = [];
  const customNamePaths = new Map<string, CustomPropertyBinding>();
  for (const binding of customPropertyBindings) if (binding.baselineName !== undefined) { await charge(binding.baselineName.length + 1); customNamePaths.set(`/metadata/customProperties/${binding.index}/name`, binding); }
  const customNames: { binding: CustomPropertyBinding; value: string }[] = [];
  const visibilityPaths = new Map<string, SlideVisibilityBinding>();
  const visibilityById = new Map<string, SlideVisibilityBinding>();
  for (const binding of slideVisibilityBindings) { await charge(binding.slideId.length + binding.part.length + 1); visibilityById.set(binding.slideId, binding); }
  for (const [index, slide] of baseline.slides.entries()) { const binding = visibilityById.get(slide.id); if (binding) visibilityPaths.set(`/slides/${index}/hidden`, binding); }
  const slideVisibility: { binding: SlideVisibilityBinding; hidden: boolean }[] = [];
  const changes: PptxSaveChange[] = [], diagnostics: ImportDiagnostic[] = [], proposals = new Map<string, string>();
  const sectionPaths = new Map<string, SectionNameBinding>(), sectionOwners = new Map<string, SectionNameBinding>();
  for (const binding of sectionBindings) {
    await charge(binding.source.part.length + (binding.baseline?.length ?? 0) + 1);
    const path = `/sections/${binding.index}`;
    sectionOwners.set(path, binding);
    sectionPaths.set(`${path}/name`, binding);
  }
  const sectionNames: NonNullable<TextEditAnalysis["sectionNames"]>[number][] = [];
  const sectionBoundaries: NonNullable<TextEditAnalysis["sectionBoundaries"]>[number][] = [];
  if (sectionBindings[0]?.members && candidate.sections?.length === sectionBindings.length) {
    let position = 0, contiguous = true;
    for (const binding of sectionBindings) {
      const before = binding.members!.ids, section = candidate.sections[binding.index]!, after = section.slideIds;
      if (section.id !== baseline.sections?.[binding.index]?.id) contiguous = false;
      await charge(before.length + after.length + 1);
      for (const id of after) if (baseline.slides[position++]?.id !== id) contiguous = false;
      if (before.length !== after.length || before.some((id, i) => id !== after[i])) {
        if (changes.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Section changes exceed maxSaveChanges.");
        const source = { ...binding.source, elementIndex: binding.members!.listIndex, path: binding.source.path!.replace(/@name$/, "sldIdLst") };
        changes.push({ kind: "structure", documentPath: `/sections/${binding.index}/slideIds`, source, sectionMembership: { before, after } });
        sectionBoundaries.push({ binding, after });
      }
    }
    if (sectionBoundaries.length && (!contiguous || position !== baseline.slides.length))
      diagnostics.push({ code: "save-edit-unsupported", severity: "error", documentPath: "/sections",
        message: "A section boundary edit requires every original slide exactly once in presentation order and unchanged section identities." });
  }
  let firstSlideNumber: TextEditAnalysis["firstSlideNumber"];
  const values: { left: unknown; right: unknown; path: string; owner?: { slideId: string; elementId?: string } }[] = [{ left: baseline, right: candidate, path: "" }];
  const addDiagnostic = (diagnostic: ImportDiagnostic) => {
    if (diagnostics.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Save diagnostics exceed maxSaveChanges.");
    diagnostics.push(diagnostic);
  };
  const emit = (left: unknown, right: unknown, path: string, owner: { slideId: string; elementId?: string } | undefined, arrayStructure = false) => {
    if (changes.length >= maxChanges) throw new PptxImportError("save-limit-exceeded", "Save changes exceed maxSaveChanges.");
    const chartBinding = chartPaths.get(path);
    const labelBinding = labelPaths.get(path);
    const visibilityBinding = visibilityPaths.get(path), sectionBinding = sectionPaths.get(path);
    const metadataBinding = metadataPaths.get(path);
    const customBinding = customPaths.get(path), customNameBinding = customNamePaths.get(path);
    const binding = runPaths.get(path), strings = typeof left === "string" && typeof right === "string";
    const tableGroup = tableScalarPaths.get(path), tableBinding = tableGroup?.[0], tableField = tableBinding?.field;
    const tableEdit = tableBinding ? encodeTableValue(tableBinding.field, right, tableBinding.expected) : undefined;
    const source = binding?.source ?? tableBinding?.source;
    const kind: PptxSaveChange["kind"] = /^\/assets(?:\/|$)/.test(path) ? "asset" : arrayStructure ? "structure" : /\/customData(?:\/|$)/.test(path) ? "other" : binding || /\/(?:content|notes)(?:\/.*)?\/text$/.test(path) ? "text"
      : /^\/assets(?:\/|$)/.test(path) || /\/assetId$/.test(path) ? "asset"
      : /\/(?:box|transform|coordinateSize|size)(?:\/|$)/.test(path) || /\/(?:columns\/\d+|rows\/\d+\/height)$/.test(path) ? "geometry"
      : /^\/metadata(?:\/|$)/.test(path) ? "metadata"
      : /\/(?:style|frame|textStylePresets|theme)(?:\/|$)/.test(path) ? "style"
      : /\/(?:id|layoutId|type|hidden|section|tags|elements|children|slides|layouts|rowSpan|colSpan)$/.test(path) ? "structure" : "other";
    const change: PptxSaveChange = {
      kind, documentPath: path, ...owner, ...(binding ? { source: binding.source } : {}),
      ...(path === "/firstSlideNumber" && firstNumberBinding ? { source: { part: firstNumberBinding.part, elementIndex: firstNumberBinding.elementIndex, path: "presentation/@firstSlideNum" } } : {}),
      ...(path === "/firstSlideNumber" && firstNumberBinding && (left === undefined || typeof left === "number") && (right === undefined || typeof right === "number") ? { firstSlideNumber: { ...(left !== undefined ? { before: left } : {}), ...(right !== undefined ? { after: right } : {}) } } : {}),
      ...(sectionBinding ? { source: sectionBinding.source, sectionName: { ...(typeof left === "string" ? { before: left } : {}), ...(typeof right === "string" ? { after: right } : {}) } } : {}),
      ...(customNameBinding ? { source: { part: customNameBinding.part, elementIndex: customNameBinding.propertyElementIndex, path: "Properties/property/@name", sourceObjectId: customNameBinding.sourceObjectId } } : {}),
      ...(customBinding ? { source: { part: customBinding.part, elementIndex: customBinding.valueElementIndex, path: "Properties/property/value", sourceObjectId: customBinding.sourceObjectId } } : {}),
      ...(metadataBinding ? { source: { part: metadataBinding.part, ...(!metadataBinding.insert ? { elementIndex: metadataBinding.elementIndex } : {}), path: metadataBinding.keywordValue ? "coreProperties/keywords/value" : `${metadataBinding.extendedRootNamespace ? "Properties" : "coreProperties"}/${metadataBinding.local}` }, ...(typeof left === "string" && typeof right === "string" ? { metadata: { before: left, after: right } } : {}) } : {}),
      ...(visibilityBinding ? { slideId: visibilityBinding.slideId, source: { part: visibilityBinding.part, elementIndex: visibilityBinding.elementIndex, path: "sld/@show" } } : {}),
      ...(chartBinding ? { source: chartBinding.source, ...(typeof left === "number" && typeof right === "number" ? { chartValue: { before: left, after: right, seriesIndex: chartBinding.seriesIndex, pointIndex: chartBinding.pointIndex, ...(chartBinding.coordinate ? { coordinate: chartBinding.coordinate } : {}) } } : {}) } : {}),
      ...(labelBinding && typeof left === "string" && typeof right === "string" ? labelBinding.seriesIndex === undefined ? { chartLabel: { before: left, after: right, categoryIndex: labelBinding.categoryIndex } } : { chartSeriesName: { before: left, after: right, seriesIndex: labelBinding.seriesIndex } } : {}),
      ...(kind === "text" && strings ? { text: { before: left, after: right } } : {}),
      ...(tableBinding ? { source: tableBinding.source } : {}),
      ...(typeof left === "number" && typeof right === "number" && tableField?.kind === "margin"
        ? { tableCellMargin: { before: left, after: right, side: tableField.side } } : {}),
      ...(typeof left === "number" && typeof right === "number" && tableField?.kind === "size"
        ? { tableGridSize: { before: left, after: right, axis: tableField.axis, ...(tableField.index === undefined ? {} : { index: tableField.index }) } } : {}),
      ...((tableField?.kind === "border-color" || tableField?.kind === "edge-color") && strings
        ? tableField.kind === "edge-color" && tableField.uniformPerimeter && tableField.role !== "facing"
          ? { tableCellPerimeterColor: { before: left, after: right } }
          : { tableCellBorderColor: { side: tableField.side, before: left, after: right } } : {}),
      ...(tableField?.kind === "border-width" && tableGroup && typeof left === "number" && typeof right === "number"
        ? { tableCellBorderWidth: { sides: [...new Set(tableGroup.flatMap(({ field }) => field.kind === "border-width" ? [field.side] : []))], before: left, after: right } } : {}),
      ...(tableField?.kind === "fill" && tableBinding && tableEdit
        ? { tableCellFill: { property: tableField.property, before: tableBinding.baseline, after: tableEdit.value } } : {}),
      ...(tableField?.kind === "text-layout" && isTableTextLayoutValue(tableBinding?.baseline) && isTableTextLayoutValue(tableEdit?.value)
        ? { tableCellTextLayout: { property: tableField.property, before: tableBinding.baseline, after: tableEdit.value } } : {}),
    };
    changes.push(change);
    if (path === "/firstSlideNumber" && firstNumberBinding && Object.is(left, firstNumberBinding.baseline) && ((right === undefined && firstNumberBinding.allowPresenceChange) || (typeof right === "number" && Number.isSafeInteger(right) && right >= 0 && right <= 9999))) firstSlideNumber = { ...firstNumberBinding, ...(right !== undefined ? { value: right } : {}) };
    else if (sectionBinding && left === sectionBinding.baseline && (right === undefined || typeof right === "string")) sectionNames.push({ binding: sectionBinding, ...(right !== undefined ? { value: right } : {}) });
    else if (metadataBinding && typeof right === "string" && left === metadataBinding.baseline && (typeof left === "string" || metadataBinding.insert && left === undefined)) metadataEdits.push({ binding: metadataBinding, value: right });
    else if (metadataBinding?.removable && typeof left === "string" && left === metadataBinding.baseline && right === undefined) metadataRemovals.push(metadataBinding);
    else if (metadataBinding?.field === "revision" && typeof left === "number" && String(left) === metadataBinding.baseline && typeof right === "number" && Number.isSafeInteger(right) && right >= 0 && !Object.is(right, -0)) metadataEdits.push({ binding: metadataBinding, value: String(right) });
    else if (customNameBinding && left === customNameBinding.baselineName && typeof right === "string" && right.length > 0) {
      if (customNameBinding.reservedNames?.has(right)) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Custom property name conflicts with an unprojected source property." });
      else if (/_x[0-9a-fA-F]{4}_x[0-9a-fA-F]{4}_/.test(right)) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Overlapping custom-property escape-like sequences are unsupported." });
      else customNames.push({ binding: customNameBinding, value: right.replace(/_x[0-9a-fA-F]{4}_/g, match => `_x005F_${match.slice(1)}`) });
    }
    else if (customBinding && Object.is(left, customBinding.baseline) && typeof right === typeof left && (typeof right === "string" || typeof right === "boolean" || typeof right === "number" && Number.isFinite(right))) {
      const currencyText = customBinding.local === "cy" && typeof right === "number" ? formatExactCurrency(right) : undefined;
      const text = currencyText ?? (typeof right === "string" ? right.replace(/_x[0-9a-fA-F]{4}_/g, match => `_x005F_${match.slice(1)}`) : typeof right === "number" && Object.is(right, -0) ? "-0" : String(right));
      if (customBinding.local === "cy" && currencyText === undefined) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Currency must be a nonnegative binary64 value exactly representable with four decimal places." });
      else if (typeof right === "number" && sourceIntegerAccepts(customBinding.local, right) === false) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Custom integer exceeds its original source variant's supported range." });
      else if (typeof right === "number" && sourceRealAccepts(customBinding.local, right) === false) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Custom real value cannot be represented exactly in its original source variant." });
      else if (typeof right === "string" && /_x[0-9a-fA-F]{4}_x[0-9a-fA-F]{4}_/.test(right)) addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, message: "Overlapping custom-property escape-like sequences are unsupported." });
      else customEdits.push({ binding: customBinding, value: text });
    }
    else if (visibilityBinding && typeof left === "boolean" && typeof right === "boolean" && left === visibilityBinding.baseline) slideVisibility.push({ binding: visibilityBinding, hidden: right });
    else if (chartBinding && typeof left === "number" && typeof right === "number" && Number.isFinite(right) && (chartBinding.coordinate !== "size" || right > 0) && chartBinding.status === "bound" && Object.is(left, chartBinding.baselineValue)) chartValues.push({ binding: chartBinding, value: right });
    else if (labelBinding && typeof left === "string" && typeof right === "string" && right.length > 0 && left === labelBinding.baselineValue && labelBinding.closure.status === "bound") {
      chartLabels.push({ binding: labelBinding, value: right });
    }
    else if (binding && strings && binding.status === "bound" && binding.sourceElementIndex && left === binding.baselineText) proposals.set(path, right);
    else if (tableGroup && tableBinding && left === tableBinding.baseline && tableEdit) {
      for (const item of tableGroup) tableScalars.push({ binding: item, ...tableEdit });
    }
    else addDiagnostic({
      code: "save-edit-unsupported", severity: "error", documentPath: path, ...owner, ...(source ? { source } : {}),
      message: (tableField?.kind === "border-color" || tableField?.kind === "edge-color" ? "A border color requires six uppercase RGB digits." : tableField?.kind === "border-width" ? "Table border width requires an existing direct line and an exact integer from 0 to 20116800 EMUs." : tableField?.kind === "margin" ? "Table cell margin requires an existing bound inset and an exact nonnegative integer EMU value." : tableField?.kind === "size"
        ? "Table grid size requires an existing bound dimension and an exact positive integer EMU value." : tableField?.kind === "fill"
          ? "Cell fill requires an existing simple RGB or alpha attribute and an exactly representable value." : tableField
            ? "Cell text layout requires an existing direct attribute and a supported value." : undefined) ?? labelBinding?.closure.reason ?? chartBinding?.reason ?? binding?.reason ?? (kind === "metadata" ? "The selected preservation profiles cannot represent this metadata change or its source is unavailable." : "The selected preservation profiles admit only bound changes with unchanged document topology and assets."),
    });
  };
  while (values.length) {
    const { left, right, path, owner: inherited } = values.pop()!; await charge(path.length + 1);
    if (Object.is(left, right)) continue;
    const owner = owners.get(path) ?? inherited;
    if (!left || !right || typeof left !== "object" || typeof right !== "object" || Array.isArray(left) !== Array.isArray(right)) { emit(left, right, path, owner); continue; }
    const l = left as Record<string, unknown>, r = right as Record<string, unknown>;
    let keys = Object.keys(l).sort(), rightKeys = Object.keys(r).sort();
    if (path === "" && firstNumberBinding?.allowPresenceChange) {
      values.push({ left: l.firstSlideNumber, right: r.firstSlideNumber, path: "/firstSlideNumber" });
      keys = keys.filter(key => key !== "firstSlideNumber"); rightKeys = rightKeys.filter(key => key !== "firstSlideNumber");
    }
    // Reimport folds four identical physical lines into stroke, losing the individual edge paths.
    if (path.endsWith("/style/borders") && ["left", "right", "top", "bottom"].some(side => tableScalarPaths.has(`${path}/${side}/width`))) {
      const sides = ["left", "right", "top", "bottom"];
      if (sides.every(side => r[side] && JSON.stringify(r[side]) === JSON.stringify(r.left)) &&
        sides.some(side => {
          if (JSON.stringify(l[side]) === JSON.stringify(r[side])) return false;
          // Only a linked segment can prove every source after a uniform
          // conversion. Candidate verification checks the entire merged side.
          const field = tableScalarPaths.get(`${path}/${side}/width`)?.[0]?.field;
          return field?.kind !== "border-width" || field.segmentOf?.role !== "facing";
        })) {
        addDiagnostic({ code: "save-edit-unsupported", severity: "error", documentPath: path, ...owner,
          message: "Making all four borders identical would collapse the individual source bindings into a uniform stroke." });
      }
    }
    if (sectionOwners.has(path)) {
      if (sectionBoundaries.length) {
        keys = keys.filter(key => key !== "slideIds"); rightKeys = rightKeys.filter(key => key !== "slideIds");
      }
      values.push({ left: l.name, right: r.name, path: `${path}/name` });
      keys = keys.filter(key => key !== "name"); rightKeys = rightKeys.filter(key => key !== "name");
    }
    if (path === "/metadata") {
      for (const binding of metadataBindings) if (binding.insert || binding.removable && (r[binding.field] === undefined || binding.field === "keywords" && Array.isArray(r.keywords) && r.keywords.length === 0)) {
        if (binding.field === "keywords") {
          if (binding.insert && Array.isArray(l.keywords) && l.keywords.length === 0 && Array.isArray(r.keywords) && r.keywords.length === 1) values.push({ left: undefined, right: r.keywords[0], path: "/metadata/keywords/0" });
          else if (binding.removable && Array.isArray(l.keywords) && l.keywords.length === 1 && (r.keywords === undefined || Array.isArray(r.keywords) && r.keywords.length === 0)) values.push({ left: l.keywords[0], right: undefined, path: "/metadata/keywords/0" });
          else continue;
        } else values.push({ left: l[binding.field], right: r[binding.field], path: `/metadata/${binding.field}` });
        keys = keys.filter(key => key !== binding.field); rightKeys = rightKeys.filter(key => key !== binding.field);
      }
    }
    if ((Array.isArray(left) && left.length !== (right as unknown[]).length) || keys.length !== rightKeys.length || keys.some((key, i) => key !== rightKeys[i])) { emit(left, right, path, owner, Array.isArray(left)); continue; }
    for (let i = keys.length - 1; i >= 0; i--) {
      const key = keys[i]!;
      // Only the actual normalized text owner has this derived field exemption.
      if (key === "plainText" && textOwners.has(path)) continue;
      // Core derives the aggregate from the validated segments on both sides.
      if (path === "/metadata" && key === "keywords" && hasKeywordValues && l.keywordContent && r.keywordContent) continue;
      values.push({ left: l[key], right: r[key], path: `${path}/${token(key)}`, ...(owner ? { owner } : {}) });
    }
  }
  const targets = new Map<string, { text: string; binding: TextRunBinding; changed: boolean }>();
  for (const [path, binding] of runPaths) {
    await charge(path.length + 1);
    if (!binding.sourceElementIndex) continue;
    const key = sourceKey(binding), text = proposals.get(path) ?? binding.baselineText, changed = proposals.has(path), existing = targets.get(key);
    if (existing && existing.text !== text) {
      addDiagnostic({ code: "save-source-shared-conflict", severity: "error", source: binding.source, slideId: binding.slideId, ...(binding.elementId ? { elementId: binding.elementId } : {}), message: "Multiple Core views of one raw source text element propose different text; all views must agree." });
    } else targets.set(key, { text, binding, changed: changed || Boolean(existing?.changed) });
  }
  const guardKey = (part?: string, object?: string) => JSON.stringify([part ?? null, object ?? null]);
  const guardIndex = new Map<string, TextEditGuard[]>(), visibilityGuardIndex = new Map<string | undefined, TextEditGuard[]>();
  for (const guard of guards) {
    const key = guardKey(guard.part, guard.sourceObjectId); await charge(key.length + 1);
    let list = guardIndex.get(key); if (!list) { list = []; guardIndex.set(key, list); } list.push(guard);
    let visibilityGuards = visibilityGuardIndex.get(guard.part); if (!visibilityGuards) { visibilityGuards = []; visibilityGuardIndex.set(guard.part, visibilityGuards); } visibilityGuards.push(guard);
  }
  const parts = new Map<string, BoundXmlTextEdit[]>(), reportedGuards = new Set<TextEditGuard>();
  const sharedChanges = new Map<string, {
    binding: TableScalarBinding; replacement: string; count: number; expected: number; consistent: boolean;
  }>();
  const sizeDeltas = new Map<string, { total: bigint; binding: TableScalarBinding }>();
  for (const { binding, replacement } of tableScalars) {
    await charge(1);
    const edge = binding.field.kind === "edge-color" ? binding.field.edge : binding.field.kind === "border-width" && binding.field.sharedEdge;
    if (edge) {
      const key = JSON.stringify([binding.slideId, binding.elementId, binding.field.kind, edge.rowIndex, edge.cellIndex, edge.side]);
      const expected = edge.sourceCount ?? 2 * edge.span + 1;
      const group = sharedChanges.get(key) ?? { binding, replacement, count: 0, expected, consistent: true };
      group.count++;
      group.consistent &&= group.replacement === replacement && replacement !== "0";
      sharedChanges.set(key, group);
    }
    if (binding.field.kind === "size") {
      const key = JSON.stringify([binding.slideId, binding.elementId, binding.field.axis]);
      const delta = BigInt(replacement) - BigInt(binding.expected), total = sizeDeltas.get(key)?.total ?? 0n;
      sizeDeltas.set(key, { total: total + (binding.field.index === undefined ? -delta : delta), binding });
    }
    for (const key of new Set([guardKey(), guardKey(binding.source.part), guardKey(binding.source.part, binding.source.sourceObjectId), guardKey(undefined, binding.source.sourceObjectId)])) {
      for (const guard of guardIndex.get(key) ?? []) {
        await charge(1);
        if (!reportedGuards.has(guard)) { reportedGuards.add(guard); addDiagnostic(guard.diagnostic); }
      }
    }
  }
  for (const { binding, count, expected, consistent } of sharedChanges.values()) {
    await charge(1);
    if (!consistent || count !== expected) addDiagnostic({
      code: "save-edit-unsupported", severity: "error", source: binding.source, slideId: binding.slideId, elementId: binding.elementId,
      message: binding.field.kind === "edge-color" ? "A shared table edge requires the merged cell and all facing cells to change to the same RGB color." : "A shared table edge requires the merged cell and all facing cells to change to the same positive width.",
    });
  }
  for (const { total, binding } of sizeDeltas.values()) if (total !== 0n) {
    addDiagnostic({ code: "save-edit-unsupported", severity: "error", source: binding.source, slideId: binding.slideId, elementId: binding.elementId,
      message: "The total table track size must equal the frame extent after the edit." });
  }
  for (const { binding } of [...slideVisibility, ...metadataEdits, ...metadataRemovals.map(binding => ({ binding })), ...customEdits, ...customNames]) {
    for (const guard of [...(visibilityGuardIndex.get(undefined) ?? []), ...(visibilityGuardIndex.get(binding.part) ?? [])]) {
      await charge(1);
      if (!reportedGuards.has(guard)) { reportedGuards.add(guard); addDiagnostic(guard.diagnostic); }
    }
  }
  const sectionPart = sectionNames[0]?.binding.source.part ?? sectionBoundaries[0]?.binding.source.part;
  if (sectionPart) for (const guard of [...(visibilityGuardIndex.get(undefined) ?? []), ...(visibilityGuardIndex.get(sectionPart) ?? [])]) {
    await charge(1);
    if (!reportedGuards.has(guard)) { reportedGuards.add(guard); addDiagnostic(guard.diagnostic); }
  }
  for (const { value } of sectionNames) await charge((value?.length ?? 0) + 1);
  for (const { text, binding, changed } of targets.values()) {
    if (!changed) continue;
    const keys = new Set([guardKey(), guardKey(binding.source.part), guardKey(binding.source.part, binding.source.sourceObjectId), guardKey(undefined, binding.source.sourceObjectId)]);
    for (const key of keys) for (const guard of guardIndex.get(key) ?? []) {
      await charge(1);
      if (!reportedGuards.has(guard)) {
        reportedGuards.add(guard); addDiagnostic(guard.diagnostic);
      }
    }
    let edits = parts.get(binding.source.part);
    if (!edits) { edits = []; parts.set(binding.source.part, edits); }
    edits.push({ elementIndex: binding.sourceElementIndex!, namespaceUri: binding.namespaceUri, local: "t", expectedText: binding.baselineText, text,
      ...(binding.rawRunElementIndex !== undefined ? { rawRunElementIndex: binding.rawRunElementIndex } : {}),
      ...(binding.rawParagraphElementIndex !== undefined ? { rawParagraphElementIndex: binding.rawParagraphElementIndex } : {}) });
  }
  for (const { binding, value } of metadataEdits) {
    await charge(binding.part.length + (binding.baseline?.length ?? 0) + value.length + 1);
    if (binding.insert) continue;
    let edits = parts.get(binding.part); if (!edits) { edits = []; parts.set(binding.part, edits); }
    edits.push({ elementIndex: binding.elementIndex, namespaceUri: binding.namespace, local: binding.local, expectedText: binding.lexical ?? binding.baseline!, text: value, rawMetadataRootElementIndex: binding.rootElementIndex, ...(binding.keywordValue ? { rawKeywordsElementIndex: binding.keywordValue.parentIndex } : {}), ...(binding.extendedRootNamespace ? { rawExtendedRootNamespace: binding.extendedRootNamespace } : {}) });
  }
  for (const { binding, value } of customEdits) {
    await charge(binding.part.length + binding.lexical.length + value.length + 1);
    let edits = parts.get(binding.part); if (!edits) { edits = []; parts.set(binding.part, edits); }
    edits.push({ elementIndex: binding.valueElementIndex, namespaceUri: binding.valueNamespace, local: binding.local, expectedText: binding.lexical, text: value, rawCustomPropertyElementIndex: binding.propertyElementIndex, rawCustomRootNamespace: binding.rootNamespace });
  }
  changes.sort((a, b) => a.documentPath < b.documentPath ? -1 : a.documentPath > b.documentPath ? 1 : 0);
  const visibilityByPart = new Map<string, boolean>();
  for (const [index, old] of baseline.slides.entries()) {
    const binding = visibilityById.get(old.id), current = candidate.slides[index];
    if (!binding || !current || current.id !== old.id) continue;
    await charge(binding.part.length + 1);
    if (visibilityByPart.has(binding.part) && visibilityByPart.get(binding.part) !== current.hidden) addDiagnostic({ code: "save-source-shared-conflict", severity: "error", source: { part: binding.part, elementIndex: binding.elementIndex }, message: "Views of one source slide propose different visibility." });
    else visibilityByPart.set(binding.part, current.hidden);
  }
  const metadataInsertions = metadataEdits.filter(item => item.binding.insert);
  const segments = tableScalars.some(({ binding }) => binding.field.kind === "border-color" || binding.field.kind === "border-width" && binding.field.segmentOf);
  return { changes, diagnostics, parts, chartValues, ...(segments ? { tableSegmentSources } : {}), ...(tableScalars.length ? { tableScalars } : {}), ...(sectionBoundaries.length ? { sectionBoundaries } : {}), ...(sectionNames.length ? { sectionNames } : {}), ...(chartLabels.length ? { chartLabels } : {}), ...(metadataInsertions.length ? { metadataInsertions } : {}), ...(metadataRemovals.length ? { metadataRemovals } : {}), ...(customNames.length ? { customNames } : {}), ...(slideVisibility.length ? { slideVisibility } : {}), ...(firstSlideNumber ? { firstSlideNumber } : {}) };
}
