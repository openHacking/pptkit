import { readFile } from "node:fs/promises";
import assert from "node:assert/strict";
import test from "node:test";
import { chromium } from "@playwright/test";
import { createPresentation, normalizePresentation, validatePresentation } from "../packages/core/dist/index.js";
import { resolveNormalizedLayout } from "../packages/layout/dist/index.js";
import { inspectZipArchive, inspectXmlPart, inspectOpcPackage, inspectPptx, importPptx } from "../packages/pptx-parser/dist/index.js";
import { generatePptx } from "../packages/pptx-exporter/dist/index.js";
import { renderLayoutToSvg } from "../packages/svg-renderer/dist/index.js";
import { createFixture, fixtureCatalog } from "../tests/fixtures/presentations.mjs";
import { crossApplicationAudit } from "./research/corpus-cross-application.mjs";
import { powerpointAudit } from "./research/corpus-powerpoint-audit.mjs";
import { chartRows, compareEdit, comparePages } from "./research/corpus-raster-delta.mjs";
import { stableAudit } from "./research/corpus-stable-audit.mjs";
import { readGeneratedZip } from "../tests/support/read-generated-zip.mjs";
import { inspectXmlPackage } from "../tests/support/inspect-xml-package.mjs";

test("named corpus validates, exports deterministically, and has complete XML relationships", async (t) => {
  const browser = await chromium.launch({ headless: true });
  t.after(() => browser.close());
  const page = await browser.newPage();
  for (const fixture of fixtureCatalog) await t.test(fixture.id, async () => {
    const document = createFixture(fixture.id, createPresentation);
    assert.deepEqual(validatePresentation(document), []);
    const normalized = normalizePresentation(document);
    assert.equal(normalized.irVersion, 2);
    assert.deepEqual(normalizePresentation(createFixture(fixture.id, createPresentation)), normalized);
    const before = structuredClone(normalized);
    const layout = resolveNormalizedLayout(normalized);
    assert.deepEqual(normalized, before);
    const generated = await generatePptx(document);
    assert.ok(Buffer.from(generated.bytes).equals(Buffer.from((await generatePptx(document)).bytes)), `${fixture.id}: repeated export is byte-identical`);
    assert.deepEqual(generated.warnings.map(({ code }) => code).sort(), [...fixture.warnings.export].sort());
    const svg = await renderLayoutToSvg(layout);
    assert.deepEqual(svg.warnings.map(({ code }) => code).sort(), [...fixture.warnings.preview].sort());
    assert.equal(svg.slides.length, document.slides.length);
    const entries = readGeneratedZip(generated.bytes);
    const inspected = await inspectZipArchive(generated.bytes);
    const presentation = await inspectPptx(generated.bytes);
    const imported = await importPptx(generated.bytes, { projection: "structure" });
    const prepared = await imported.prepareSave({ mode: "no-op" });
    assert.equal(prepared.status, "ready");
    assert.equal(Buffer.compare(Buffer.from((await imported.save(prepared.plan)).bytes), Buffer.from(generated.bytes)), 0);
    assert.deepEqual(imported.document.slides.map((s) => s.hidden), layout.slides.map((s) => s.hidden));
    imported.dispose();
    assert.equal(presentation.slides.length, document.slides.length);
    assert.deepEqual(presentation.slideSize, { widthEmu: Math.round(layout.size.width * 12700), heightEmu: Math.round(layout.size.height * 12700) });
    assert.deepEqual(presentation.slides.map((slide) => slide.hidden), layout.slides.map((slide) => slide.hidden));
    assert.deepEqual(presentation.findings, []);
    const coreProperties = new Map(presentation.metadata.core.properties.map((p) => [p.name, p.value]));
    assert.equal(coreProperties.get("title"), layout.metadata.title);
    assert.equal(coreProperties.get("creator"), layout.metadata.author);
    assert.equal(coreProperties.get("keywords"), layout.metadata.keywords.join(", "));
    assert.equal(coreProperties.get("revision"), String(layout.metadata.revision));
    const appProperties = new Map(presentation.metadata.extended.properties.map((p) => [p.name, p.value.value]));
    assert.equal(appProperties.get("Application"), "PPTKit");
    assert.equal(appProperties.get("Slides"), String(layout.slides.length));
    // Existing authoring section labels are PPTKit slide metadata, not native sections.
    assert.equal(presentation.sectionList, undefined);
    assert.deepEqual(presentation.presentationExtensions, []);
    assert.equal(presentation.dialect, "transitional");
    assert.equal(presentation.suggestedExtension, "pptx");
    assert.equal(presentation.mainPart, "/ppt/presentation.xml");
    const opc = presentation.package;
    assert.equal(opc.parts.length, entries.size - 1);
    assert.ok(opc.relationships.some((relationship) => relationship.source === "/" && relationship.targetPart === "/ppt/presentation.xml"));
    assert.equal(opc.xmlTotals.parts, [...entries.keys()].filter((name) => /\.(xml|rels)$/.test(name)).length);
    assert.deepEqual(inspected.entries.map((entry) => entry.name).sort(), [...entries.keys()].sort());
    assert.equal(inspected.expandedBytes, [...entries.values()].reduce((sum, value) => sum + value.length, 0));
    const xmlParts = [...entries].filter(([name]) => /\.(xml|rels)$/.test(name));
    const xmlInventories = [];
    for (const [partName, bytes] of xmlParts) {
      const result = await inspectXmlPart(bytes, { partName });
      xmlInventories.push({ root: result.root.name, uri: result.root.namespaceUri, elements: result.elements, attributes: result.attributes });
    }
    const browserInventories = await page.evaluate((parts) => parts.map(([, xml]) => {
      const doc = new DOMParser().parseFromString(xml, "application/xml");
      const elements = [...doc.getElementsByTagName("*")];
      return { root: doc.documentElement.nodeName, uri: doc.documentElement.namespaceURI ?? "", elements: elements.length, attributes: elements.reduce((sum, element) => sum + element.attributes.length, 0) };
    }), xmlParts.map(([name, value]) => [name, value.toString()]));
    assert.deepEqual(xmlInventories, browserInventories, `${fixture.id}: XML namespace/count inventory agrees with Chromium`);
    assert.deepEqual(await page.evaluate(inspectXmlPackage, [...entries].map(([name, bytes]) => [name, bytes.toString()])), []);
    for (const [name, bytes] of entries) if (name.endsWith(".xlsx")) {
      const workbook = readGeneratedZip(bytes);
      const workbookOpc = await inspectOpcPackage(bytes);
      assert.equal(workbookOpc.parts.length, workbook.size - 1);
      for (const [partName, data] of workbook) if (/\.(xml|rels)$/.test(partName)) await inspectXmlPart(data, { partName: `${name}!/${partName}` });
      assert.deepEqual(await page.evaluate(inspectXmlPackage, [...workbook].map(([part, value]) => [part, value.toString()])), [], name);
    }
    const slide = entries.get("ppt/slides/slide1.xml").toString();
    if (fixture.id === "text") {
      assert.match(slide, /Rich &amp; &lt;editable&gt;/);
      assert.match(slide, /<a:buAutoNum[^>]*startAt="3"/);
      assert.match(entries.get("ppt/notesSlides/notesSlide2.xml").toString(), /Speaker &amp; reviewer notes/);
    } else if (fixture.id === "theme-layout") {
      assert.doesNotMatch(slide, /<p:bg>/);
      assert.match(slide, /<p:ph type="title"/);
      assert.match(entries.get("ppt/slides/slide2.xml").toString(), /show="0"/);
      assert.equal(normalized.slides[0].backgroundSource, "layout");
    } else if (fixture.id === "geometry") {
      assert.equal((slide.match(/<p:grpSp>/g) ?? []).length, 2);
      assert.deepEqual(layout.slides[0].elements.find(({ id }) => id === "anchored").start, { x: 220, y: 85 });
    } else if (fixture.id === "images") {
      assert.equal([...entries.keys()].filter((name) => name.startsWith("ppt/media/")).length, 1);
      assert.match(slide, /<a:srcRect/);
      const image = entries.get("ppt/media/pixel.png");
      assert.deepEqual([...image.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
      await page.setContent(`<img src="${document.assets[0].source.value}">`);
      assert.deepEqual(await page.locator("img").evaluate(async (image) => { await image.decode(); return [image.naturalWidth, image.naturalHeight]; }), [8, 4]);
    } else if (fixture.id === "table") {
      assert.match(slide, /gridSpan="3"/);
      assert.match(slide, /rowSpan="2"/);
      assert.match(slide, /vMerge="1"/);
    } else if (fixture.id === "charts") {
      assert.equal([...entries.keys()].filter((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name)).length, 3);
      for (const [index, type] of ["bar", "line", "pie"].entries()) assert.match(entries.get(`ppt/charts/chart${index + 1}.xml`).toString(), new RegExp(`<c:${type}Chart>`));
    }
  });
});

test("concurrent exports with async assets are independent and byte-identical", async () => {
  const document = createFixture("charts", createPresentation);
  const expected = await generatePptx(document);
  const results = await Promise.all(Array.from({ length: 8 }, () => generatePptx(document)));
  for (const result of results) assert.ok(Buffer.from(result.bytes).equals(Buffer.from(expected.bytes)), "concurrent output equals isolated output");
});

test("XML package verification catches malformed parts, dangling references, and content type drift", async (t) => {
  const browser = await chromium.launch({ headless: true });
  t.after(() => browser.close());
  const page = await browser.newPage();
  const entries = readGeneratedZip((await generatePptx(createFixture("charts", createPresentation))).bytes);
  for (const [part, replacement, expected] of [
    ["ppt/slides/slide1.xml", "<broken>", /invalid XML/],
    ["ppt/charts/chart1.xml", undefined, /missing target.*chart1|absent part.*chart1/],
    ["ppt/slides/_rels/slide1.xml.rels", undefined, /unresolved r:/],
    ["[Content_Types].xml", undefined, /Missing content types/],
  ]) {
    const corrupted = new Map(entries);
    if (replacement === undefined) corrupted.delete(part);
    else corrupted.set(part, Buffer.from(replacement));
    const issues = await page.evaluate(inspectXmlPackage, [...corrupted].map(([name, bytes]) => [name, bytes.toString()]));
    assert.match(issues.join("\n"), expected);
  }
});

test("stable LibreOffice visible pages reproduce all checked raster deltas", async () => {
  const expected = JSON.parse(await readFile(new URL("../docs/testing/corpus-stable-deltas.json", import.meta.url)));
  assert.deepEqual(await stableAudit(), expected);
});

test("144 dpi controls distinguish displacement, color changes and deletion in either direction", () => {
  // 3 × 2 pt patch at integer pixel boundaries, surrounded by white.
  function patch(offset = 0, red = 0) {
    const width = 16, height = 10;
    const data = new Uint8Array(width * height * 3).fill(255);
    for (let y = 3; y < 7; y++) for (let x = 4; x < 10; x++) {
      data.set([red, 0, 0], (width * y + x + offset) * 3);
    }
    return { data, width, height };
  }
  const source = patch(), blank = patch();
  blank.data.fill(255);
  // At two pixels of displacement the symmetric check also detects the
  // four interior background pixels that cannot find nearby white.
  for (const [other, changed, residual, peak] of [
    [patch(), 0, 0, 0], [patch(1), 8, 0, 0], [patch(2), 16, 12, 255],
    [patch(0, 8), 24, 0, 8], [patch(0, 9), 24, 24, 9], [blank, 24, 24, 255],
  ]) {
    const delta = comparePages(source, other);
    assert.deepEqual([delta.changed, delta.residual, delta.peak], [changed, residual, peak]);
    assert.deepEqual(comparePages(other, source), delta);
  }
  assert.deepEqual(comparePages(source, blank).residualBoundsInclusive, [4, 3, 9, 6]);
  assert.throws(() => comparePages(source, { ...blank, width: 10, height: 16 }), /equally sized/);
  assert.throws(() => comparePages(source, { ...blank, data: blank.data.slice(3) }), /equally sized/);
});

test("a single missing pixel cannot wrap across rows or match a mixture of different neighbors", () => {
  const row = pixels => ({ width: 3, height: 2, data: Uint8Array.from(pixels.flat()) });
  const black = [0, 0, 0], red = [255, 0, 0], blue = [0, 0, 255];
  const before = row([red, blue, black, black, red, blue]);
  const after = row([red, blue, black, red, red, blue]);
  const delta = comparePages(before, after);
  assert.equal(delta.residual, 1);
  assert.deepEqual(delta.worst, [0, 1]);
});

test("PowerPoint edit and reopen captures localize changes and match native movement", async () => {
  const expected = JSON.parse(await readFile(new URL("../docs/testing/corpus-powerpoint-deltas.json", import.meta.url)));
  const audit = await powerpointAudit();
  assert.deepEqual(audit, expected);
  for (const { id, areas, full, motion, projected } of audit.results) {
    assert.equal(areas.target.changed > 0, id !== "missing-asset", id);
    assert.equal(areas.outside.changed, 0, id);
    for (const key of ["changed", "residual"]) {
      assert.equal(full[key], areas.target[key] + areas.cursor[key] + areas.outside[key]);
    }
    if (id === "geometry" || id === "images") {
      assert.deepEqual(motion.map(m => m.threshold), [60, 100, 140]);
      assert.equal(projected.length, id === "geometry" ? 2 : 1);
      // Allow two pixels for JPEG bleed on the green transition.
      for (const { delta } of motion) projected.forEach((v, i) =>
        assert.ok(Math.abs(delta[i] - v) <= (id === "geometry" ? 0.5 : 2), id));
    }
  }
});

test("PowerPoint regions partition edge pixels, reject overlap and expose out-of-target edits", () => {
  const source = { width: 8, height: 4, data: new Uint8Array(96) };
  const saved = structuredClone(source);
  const settings = { cursor: [0, 0, 2, 2], target: [2, 0, 4, 2] };
  for (const x of [1, 2, 4]) saved.data[x * 3] = 255;
  const { areas } = compareEdit(source, saved, settings);
  assert.deepEqual(Object.values(areas), Array(3).fill({ changed: 1, residual: 1 }));
  assert.throws(() => compareEdit(source, saved, { ...settings, target: [1, 1, 4, 3] }), /Overlapping/);
  for (const target of [[1, 2, 9, 3], [3, 1, 3, 2], [1, 2, 3]]) {
    assert.throws(() => compareEdit(source, saved, { ...settings, target }), /Invalid/);
  }
  assert.throws(() => compareEdit(source, saved, { ...settings, fixture: "geometry" }), /Missing blue/);
  assert.throws(() => compareEdit(source, saved, { ...settings, fixture: "images" }), /Missing green/);
});

test("same-input PowerPoint and Impress comparisons recover chart, crop and group geometry", async () => {
  const expected = JSON.parse(await readFile(new URL("../docs/testing/corpus-cross-application-deltas.json", import.meta.url)));
  const audit = await crossApplicationAudit();
  assert.deepEqual(audit, expected);
  assert.equal(audit.results.length, 14);
  for (const { id, residual, changed, displacement, chart } of audit.results) {
    assert.ok(changed >= residual);
    assert.equal(residual === 0, id === "missing-asset");
    if (id === "geometry" || id === "images") {
      assert.deepEqual(displacement.map(m => m.threshold), [60, 100, 140]);
      for (const { delta } of displacement) {
        assert.equal(delta.length, id === "geometry" ? 2 : 1);
        assert.ok(delta.every(v => Math.abs(v) <= (id === "geometry" ? 0.5 : 2)));
      }
    }
    if (id === "charts") {
      const { powerpoint, impress } = chart;
      assert.equal(impress.title[0] - powerpoint.title[0], 7);
      assert.equal(impress.legend[0] - powerpoint.legend[0], -16);
      assert.equal(impress.columns.length, 3);
      for (const [i, rows] of impress.columns.entries()) {
        assert.ok(rows.every((v, j) => Math.abs(v - powerpoint.columns[i][j]) <= 1));
      }
    }
  }
});

test("chart comparison rejects missing columns and separates text from saturated marks", () => {
  const width = 1227, height = 690;
  const data = new Uint8Array(width * height * 3).fill(255);
  const mark = (x, y, blue) => data.set([0, 0, blue], (y * width + x) * 3);
  mark(220, 118, 0);
  mark(350, 308, 255);
  mark(120, 402, 255);
  mark(190, 360, 255);
  mark(250, 330, 0);
  assert.throws(() => chartRows({ width, height, data }), /Missing chart feature/);
  mark(250, 332, 255);
  mark(250, 420, 255);
  assert.deepEqual(chartRows({ width, height, data }), {
    title: [118, 118], legend: [308, 308], columns: [[402, 402], [360, 360], [332, 420]],
  });
  assert.throws(() => chartRows({ width: 1226, height, data }), /viewport/);
});
