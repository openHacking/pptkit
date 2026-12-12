import { createPresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { readFile } from "node:fs/promises";
import { importPptx } from "../dist/index.js";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { pack } from "./opc-fixture.mjs";
import { png, validGif } from "./image-fixture.mjs";

export async function rebuildFixture() {
  const document = createPresentation();
  document.addSlide({ elements: [{ type: "shape", shape: "rect", box: { x: 0, y: 0, width: 120, height: 80 } }] });
  const candidate = (await generatePptx(document)).bytes;
  const parts = readGeneratedZip(candidate);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  parts.set("orphan/vendor.xml", Buffer.from('<vendor xmlns="urn:vendor"><state/></vendor>'));
  const source = pack(Object.fromEntries(parts), types);
  return { source, candidate, parts, types };
}

export const rebuildSectionOptions = { projection: "content", sectionProjection: "collection-v2" };

export async function rebuildSectionFixture() {
  const document = createPresentation();
  for (const id of ["one", "two", "three"]) {
    document.addSlide({ id, elements: [{ type: "shape", shape: "rect", box: { x: 0, y: 0, width: 120, height: 80 } }] });
  }
  document.setSections([
    { id: "opening", name: "Repeated", slideIds: ["one"] },
    { id: "empty", name: "Empty", slideIds: [] },
    { id: "closing", name: "Repeated", slideIds: ["two", "three"] },
  ]);
  const guids = [
    "{11111111-2222-4333-8444-555555555551}",
    "{11111111-2222-4333-8444-555555555552}",
    "{11111111-2222-4333-8444-555555555553}",
  ];
  const overrides = document.sections.map((section, index) => ({ sectionId: section.id, guid: guids[index] }));
  const candidate = (await generatePptx(document, { sectionGuidOverrides: overrides })).bytes;
  return { source: candidate, guids, document, overrides };
}

export async function rebuildAuthoredTimelineFixture() {
  const { candidate } = await rebuildFixture();
  const target = { pageId: "source-slide-256", elementId: "source-slide-256-object-2" };
  const timeline = { stages: [
    { id: "entrance", target, trigger: { type: "enter" }, timing: { id: "enter-time", kind: "span", durationMs: 20 } },
    { id: "follow-up", target, trigger: { type: "after-previous" }, timing: { id: "follow-time", kind: "span", durationMs: 30 } },
  ] };
  return { source: candidate, candidate, timeline };
}

export const rebuildMediaOptions = { projection: "content", audioProjection: "wave-pcm-v1", videoProjection: "iso-bmff-v1" };

export const rebuildDecimalProperty = { name: "Ledger", type: "decimal", value: "9007199254740993.0001" };

export async function rebuildMediaFixture(customProperties) {
  const specimen = await readFile(new URL("../../../tests/fixtures/pptkit-mixed-av.pptx", import.meta.url));
  const imported = await importPptx(specimen, rebuildMediaOptions);
  let candidate;
  try {
    if (customProperties) imported.document.setMetadata({ ...imported.document.metadata, customProperties });
    ({ bytes: candidate } = await generatePptx(imported.document, { audioMode: "wave-pcm-v1", videoMode: "iso-bmff-v1" }));
  }
  finally { imported.dispose(); }
  const parts = readGeneratedZip(candidate);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const slide = "ppt/slides/slide1.xml";
  const xml = parts.get(slide).toString().replace(/<a:(audio|video)File ([^>]*?)\/>/g, (_, kind, link) =>
    `<a:${kind}File ${link} contentType="${kind === "audio" ? "audio/x-wav" : "video/mp4"}"/>`);
  const packWithMedia = (next = xml, extras = []) => pack(Object.fromEntries(new Map([...parts, [slide, next], ...extras])), types);
  return { source: packWithMedia(), candidate, slide, xml, packWithMedia };
}

export async function rebuildDecimalFixture() {
  const document = createPresentation({ metadata: {
    customProperties: [rebuildDecimalProperty, { name: "Rate", type: "real", value: 0.125 }],
  } });
  document.addSlide();
  const { bytes: source } = await generatePptx(document);
  const parts = readGeneratedZip(source);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const customPart = "docProps/custom.xml";
  const withCustomXml = transform => pack(Object.fromEntries(new Map(parts).set(customPart,
    transform(parts.get(customPart).toString()))), types);
  return { source, withCustomXml };
}

export const rebuildFieldOptions = { projection: "content", fieldTextProfile: "date-time-and-number-v1" };

export async function rebuildTableFixture(preset = "medium-2-accent-2") {
  const document = createPresentation({ firstSlideNumber: 17 });
  const cache = "017", field = { id: "11000000-2222-3333-4444-555555555555", kind: "slide-number" };
  const style = { fontFamily: "Aptos", color: "#203050" };
  const cell = (text, extra) => ({ content: [{ runs: [{ text, style }] }], ...extra });
  document.addSlide({ elements: [{
    type: "table", box: { x: 10, y: 10, width: 220, height: 80 }, columns: [100, 120],
    nativeTableStylePreset: preset, nativeFirstRowStyle: false, nativeTableStyleFlags: { lastRow: true, bandedRows: false },
    rows: [
      { height: 40, cells: [{ content: [{ runs: [{ text: cache, field, style }] }] }, cell("unit")] },
      { height: 40, cells: [cell("joined", { colSpan: 2 })] },
    ],
  }] });
  document.addSlide();
  const { bytes: source } = await generatePptx(document);
  return { source, cache, field };
}

export async function rebuildFieldFixture(customProperties) {
  const fields = [
    { id: "11000000-2222-3333-4444-555555555555", kind: "slide-number" },
    { id: "22000000-2222-3333-4444-555555555555", kind: "dynamic-date", updateFormat: "automatic-month-day-year" },
    { id: "33000000-2222-3333-4444-555555555555", kind: "dynamic-date", updateFormat: "time-24-seconds" },
    { id: "44000000-2222-3333-4444-555555555555", kind: "dynamic-date", updateFormat: "month-day-year-time-12-seconds" },
  ];
  const caches = ["017", "Jul 2", "05:14:33", "12/13/26 5:15:02 AM"];
  const style = { fontFamily: "Aptos", color: "#203050" };
  const content = fields.map((field, index) => [{ runs: [
    { text: "Label ", style }, { field, text: caches[index], style: { ...style, bold: true } },
  ] }]);
  const document = createPresentation({ firstSlideNumber: 17, ...(customProperties ? { metadata: { customProperties } } : {}) });
  document.addSlide({ elements: [
    { type: "text", box: { x: 10, y: 10, width: 220, height: 40 }, content: content[0] },
    { type: "shape", shape: "rect", box: { x: 10, y: 60, width: 220, height: 40 }, text: { content: content[1] } },
    { type: "group", box: { x: 10, y: 110, width: 220, height: 40 }, coordinateSize: { width: 220, height: 40 }, children: [
      { type: "text", box: { x: 0, y: 0, width: 220, height: 40 }, content: content[2] },
    ] },
  ], notes: content[3] });
  document.addSlide();
  const { bytes: source } = await generatePptx(document);
  return { source, fields, caches };
}

export async function rebuildShapeEffectFixture() {
  const { candidate, parts, types } = await rebuildFixture();
  const slide = "ppt/slides/slide1.xml";
  const base = parts.get(slide).toString();
  const packWithEffects = (effects, retainedXml = base) => pack(Object.fromEntries(new Map(parts).set(slide,
    retainedXml.replace("</p:spPr>", `<a:effectLst>${effects}</a:effectLst></p:spPr>`))), types);
  const effects = '<a:glow rad="12700"><a:srgbClr val="DC3E61"/></a:glow><a:softEdge rad="25400"/>';
  return { source: packWithEffects(effects), candidate, base, effects, packWithEffects };
}

export async function rebuildTextRunFixture() {
  const document = createPresentation();
  const style = { fontFamily: "Aptos", color: "#203050" };
  document.addSlide({ elements: [{
    type: "text", box: { x: 0, y: 0, width: 260, height: 110 },
    content: [{ runs: [
      { text: "x", style },
      { text: "2", style: { ...style, bold: true } },
      { text: "  linked text", style: { ...style, italic: true }, action: { type: "url", url: "https://example.test/source", tooltip: "Open source" } },
    ] }, { runs: [{ text: "ω", style }] }],
  }] });
  const candidate = (await generatePptx(document)).bytes;
  const parts = readGeneratedZip(candidate);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const slide = "ppt/slides/slide1.xml";
  const outline = '<a:ln w="25400"><a:solidFill><a:srgbClr val="14A36C"/></a:solidFill></a:ln>';
  let run = 0;
  const xml = parts.get(slide).toString().replace(/<a:rPr [^>]*>.*?<\/a:rPr>/g, match => {
    const attr = ['kern="1200"', 'spc="100" baseline="30000"', 'cap="small"', 'baseline="-25000"'][run++];
    const decorated = match.replace("<a:rPr ", `<a:rPr ${attr} `);
    if (run !== 3) return decorated;
    return decorated.replace("</a:solidFill>", '</a:solidFill><a:highlight><a:srgbClr val="FFE000"/></a:highlight>')
      .replace("<a:solidFill>", outline + "<a:solidFill>");
  }).replace("</p:spPr>", '<a:effectLst><a:softEdge rad="12700"/></a:effectLst></p:spPr>');
  const packWithText = (next = xml) => pack(Object.fromEntries(new Map(parts).set(slide, next)), types);
  return { source: packWithText(), candidate, xml, outline, packWithText };
}

export async function rebuildAssetFixture() {
  const document = createPresentation();
  const shared = document.registerAsset({ id: "source-image-1", kind: "image", mimeType: "image/png", source: { type: "bytes", value: png } });
  const other = document.registerAsset({ id: "source-image-2", kind: "image", mimeType: "image/gif", source: { type: "bytes", value: validGif } });
  const first = document.addSlide();
  const second = document.addSlide();
  first.addElement({ type: "image", assetId: shared.id, name: "Cover", fit: "stretch", box: { x: 10, y: 20, width: 80, height: 40 } });
  second.addElement({ type: "image", assetId: other.id, name: "Icon", fit: "stretch", box: { x: 10, y: 20, width: 50, height: 50 } });
  second.addElement({ type: "image", assetId: shared.id, name: "Shared", fit: "stretch", box: { x: 80, y: 20, width: 80, height: 40 } });
  return (await generatePptx(document)).bytes;
}

export async function rebuildTrendlineFixture(chartType = "line") {
  const document = createPresentation();
  const xy = chartType === "scatter" || chartType === "bubble";
  const series = [{ name: "Revenue", values: [1, 2, 5] }, { name: "Profit", values: [1, 1, 3] }];
  document.addSlide({ elements: [
    { type: "chart", chartType, box: { x: 0, y: 0, width: 400, height: 300 },
      ...(xy ? { series: series.map(({ name, values }) => ({ name, xValues: [1, 2, 3], yValues: values,
        ...(chartType === "bubble" ? { sizes: [1, 2, 3] } : {}) })) } : { categories: ["A", "B", "C"], series }) },
    { type: "shape", shape: "rect", box: { x: 410, y: 0, width: 100, height: 80 } },
  ] });
  const candidate = (await generatePptx(document)).bytes;
  const parts = readGeneratedZip(candidate);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const chart = "ppt/charts/chart1.xml", slide = "ppt/slides/slide1.xml";
  const workbook = [...parts.keys()].find(name => name.endsWith(".xlsx"));
  const trendlines = [
    '<c:trendline><c:name>Growth</c:name><c:trendlineType val="linear"/><c:forward val="1.5"/><c:dispRSqr val="1"/><c:dispEq val="true"/></c:trendline>' +
      '<c:trendline><c:trendlineType val="poly"/><c:order val="2"/></c:trendline>',
    '<c:trendline><c:trendlineType val="movingAvg"/><c:period val="2"/></c:trendline>',
  ];
  let seriesIndex = 0;
  const xml = parts.get(chart).toString().replace(/<c:ser>.*?<\/c:ser>/g,
    value => value.replace(/<c:(?:cat|xVal)>/, data => trendlines[seriesIndex++] + data));
  parts.set(slide, parts.get(slide).toString().replace("</p:spPr>", '<a:effectLst><a:softEdge rad="12700"/></a:effectLst></p:spPr>'));
  const packWithChart = (chartXml = xml, extras = []) =>
    pack(Object.fromEntries(new Map([...parts, [chart, chartXml], ...extras])), types);
  return { source: packWithChart(), candidate, chart, workbook, xml, packWithChart };
}
