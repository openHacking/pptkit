import assert from "node:assert/strict";
import test from "node:test";
import { readFile } from "node:fs/promises";
import { chromium } from "@playwright/test";
import { createPresentation, normalizePresentation, editTable } from "../packages/core/dist/index.js";
import { resolveLayout, resolveNormalizedLayout, resolveTableBorders } from "../packages/layout/dist/index.js";
import { generatePptx } from "../packages/pptx-exporter/dist/index.js";
import { renderPresentationToSvg, renderLayoutToSvg } from "../packages/svg-renderer/dist/index.js";
import { importPptx } from "../packages/pptx-parser/dist/index.js";
import { adjacentBorderDeck, segmentedBorderDeck, tableBorderDeck } from "../tests/fixtures/table-borders.mjs";
import { readGeneratedZip } from "../tests/support/read-generated-zip.mjs";
import { table as sourceTable, tableRow, cell, tableBody, tableBytes, compactAdjacent } from "../packages/pptx-parser/test/table-fixture.mjs";
const profile = { projection: "content", editSaveProfile: "text-runs-v3" };
const moduleUrl = source => `data:text/javascript;base64,${Buffer.from(source).toString("base64")}`;

test("formatted and unknown empty merge continuations stay source-only in Node and browser", async t => {
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  for (const body of ['<a:p><a:r><a:rPr b="1"/><a:t/></a:r></a:p>', '<a:p><x:future xmlns:x="urn:unknown"/></a:p>', '<a:p><a:endParaRPr lang="en-US"/></a:p>']) {
    const markup = sourceTable({ rows: [tableRow([cell({ attributes: 'gridSpan="2"', text: "Anchor" }), cell({ attributes: 'hMerge="1"', body: tableBody(body) })], 50)] });
    const bytes = tableBytes(markup), session = await importPptx(bytes, { projection: "content" });
    try {
      const browserResult = await page.evaluate(async input => {
        const imported = await PPTKit.importPptx(Uint8Array.from(input), { projection: "content" });
        const plan = await imported.prepareSave({ mode: "no-op" }), saved = await imported.save(plan.plan);
        const result = { report: imported.report, count: imported.document.slides[0].elements.length, saved: [...saved.bytes] };
        imported.dispose(); return result;
      }, [...bytes]);
      assert.equal(browserResult.count, body.includes("en-US") ? 1 : 0);
      assert.equal(session.document.slides[0].elements.length, browserResult.count);
      assert.deepEqual(browserResult.report, session.report);
      assert.deepEqual(browserResult.saved, [...bytes]);
    } finally { session.dispose(); }
  }
});

test("table fill and stroke alpha survive current and legacy layout rendering paths", async t => {
  const document = createPresentation({ size: { width: 300, height: 200 }, theme: { colors: { accent2: "445566" } } });
  document.addSlide({ elements: [{ type: "table", box: { x: 0, y: 0, width: 150, height: 50 }, columns: [50, 50, 50], rows: [{ height: 50, cells: [
    { content: "Translucent", style: { borders: {}, fill: { type: "solid", color: "112233", opacity: 0.25 }, stroke: { width: 2, paint: { type: "solid", color: "AABBCC", opacity: 0.5 } } } },
    { content: "Clear", style: { fill: { type: "solid", color: { theme: "accent2" }, opacity: 0 }, stroke: { width: 2, paint: { type: "solid", color: { theme: "accent2" }, opacity: 0 } } } },
    { content: "Opaque", style: { fill: { type: "solid", color: "778899", opacity: 1 }, stroke: { width: 2, paint: { type: "solid", color: "123456", opacity: 1 } } } },
  ] }] }] });
  const current = resolveLayout(document), browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  for (const mode of ["current", "without-border-grid", "legacy-html-table"]) {
    const layout = structuredClone(current), table = layout.slides[0].elements[0];
    if (mode !== "current") delete table.borderGrid;
    if (mode === "legacy-html-table") delete table.cellLayout;
    await page.setContent((await renderLayoutToSvg(layout)).slides[0].svg);
    const cells = page.locator(mode === "legacy-html-table" ? "td" : "[data-pptkit-cell]");
    assert.deepEqual(await cells.evaluateAll(nodes => nodes.map(node => getComputedStyle(node).backgroundColor)), ["rgba(17, 34, 51, 0.25)", "rgba(68, 85, 102, 0)", "rgb(119, 136, 153)"], mode);
    if (mode !== "current") {
      const borders = mode === "legacy-html-table" ? cells : page.locator('[data-pptkit-cell] > [aria-hidden="true"]');
      assert.deepEqual(await borders.evaluateAll(nodes => nodes.map(node => getComputedStyle(node).borderTopColor)), ["rgba(170, 187, 204, 0.5)", "rgba(68, 85, 102, 0)", "rgb(18, 52, 86)"], mode);
    }
  }
});

test("uniform dashed table strokes reach resolved SVG lines and native cell borders", async t => {
  const document = createPresentation({ size: { width: 300, height: 200 } });
  for (const dash of ["dash", "dot", "dashDot"]) {
    document.addSlide({ id: dash }).addElement({ id: `table-${dash}`, type: "table", box: { x: 10, y: 10, width: 100, height: 40 }, columns: [100], rows: [{ height: 40, cells: [{ content: dash, style: { stroke: { width: 2, dash, paint: { type: "solid", color: "123456", opacity: 0.5 } } } }] }] });
  }
  const [preview, native] = await Promise.all([renderPresentationToSvg(document), generatePptx(document)]);
  const entries = readGeneratedZip(native.bytes), browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  for (const [index, [svgDash, nativeDash]] of [["8 6", "dash"], ["2 4", "sysDot"], ["8 4 2 4", "dashDot"]].entries()) {
    await page.setContent(preview.slides[index].svg);
    const lines = page.locator("[data-pptkit-table-border]");
    assert.equal(await lines.count(), 4);
    assert.deepEqual(await lines.evaluateAll(nodes => nodes.map(node => [node.getAttribute("stroke-dasharray"), node.getAttribute("stroke-opacity")])), Array(4).fill([svgDash, "0.5"]));
    const xml = entries.get(`ppt/slides/slide${index + 1}.xml`).toString();
    assert.equal([...xml.matchAll(new RegExp(`<a:prstDash val="${nativeDash}"`, "g"))].length, 4);
  }
});

test("uniform dashed borders survive three fresh export and import rounds", async () => {
  let document = createPresentation({ size: { width: 300, height: 200 } });
  document.addSlide().addElement({ id: "table", type: "table", box: { x: 10, y: 10, width: 100, height: 40 }, columns: [50, 50], rows: [{ height: 40, cells: [
    { content: "A", style: { stroke: { width: 2, dash: "dashDot", paint: { type: "solid", color: "123456", opacity: 0.5 } } } },
    { content: "B", style: { stroke: { width: 1, dash: "dot", paint: { type: "solid", color: "ABCDEF", opacity: 1 } } } },
  ] }] });
  const original = resolveLayout(document).slides[0].elements[0].borderGrid;
  for (let round = 0; round < 3; round++) {
    const result = await generatePptx(document), session = await importPptx(result.bytes, profile);
    try {
      const table = resolveLayout(session.document).slides[0].elements[0];
      assert.deepEqual(table.borderGrid, original, `round ${round + 1}`);
      assert.match((await renderLayoutToSvg(resolveLayout(session.document))).slides[0].svg, /stroke-dasharray="8 4 2 4"/);
      document = session.document;
    } finally { session.dispose(); }
  }
});

test("three fresh RGB table-border rounds retain the resolved physical graph, including segmented merge boundaries", async () => {
  let document = tableBorderDeck(createPresentation, { theme: false });
  const expected = resolveLayout(document).slides.map(s => s.elements[0].borderGrid);
  for (let round = 0; round < 3; round++) {
    const result = await generatePptx(document), session = await importPptx(result.bytes, profile);
    try {
      const merged = document.slides[1];
      assert.deepEqual(result.warnings.filter(w => w.code === "table-border-segmented-native").map(w => [w.slideId, w.elementId]), [[merged.id, merged.elements[0].id]]);
      const presets = result.warnings.filter(w => w.code === "native-table-preset-direct-formatting");
      assert.deepEqual(presets.map(w => [w.slideId, w.elementId]), round === 0 ? [] : document.slides.map(slide => [slide.id, slide.elements[0].id]));
      assert.equal(result.warnings.length, 1 + presets.length);
      assert.deepEqual(resolveLayout(session.document).slides.map(s => s.elements[0].borderGrid), expected);
      assert.ok(session.report.findings.some(f => /physical right border segments/.test(f.reason)));
      const noop = await session.prepareSave({ mode: "no-op" }); assert.equal(noop.status, "ready"); assert.deepEqual((await session.save(noop.plan)).bytes, result.bytes);
      document = session.document;
    } finally { session.dispose(); }
  }
});

test("Node/ESM/global share exact grid/work quotas and independent DOM verifies every native edge, SVG line and Office merge continuation", async t => {
  const document = tableBorderDeck(createPresentation), normalized = normalizePresentation(document), expected = resolveLayout(document), pptx = await generatePptx(document), entries = readGeneratedZip(pptx.bytes), svg = await renderPresentationToSvg(document);
  const browser = await chromium.launch(); t.after(() => browser.close());
  const coreModule = moduleUrl(await readFile("packages/core/dist/browser/index.js", "utf8"));
  const esm = moduleUrl((await readFile("packages/layout/dist/browser/index.js", "utf8")).replaceAll('"@pptkit/core"', JSON.stringify(coreModule)));
  const global = await readFile("packages/layout/dist/browser/global.js", "utf8"), coreGlobal = await readFile("packages/core/dist/browser/global.js", "utf8");
  let lo = 1, hi = 2000000;
  while (lo < hi) { const mid = Math.floor((lo + hi) / 2); try { resolveTableBorders(normalized.slides[0].elements[0], { maxWorkUnits: mid }); hi = mid; } catch (e) { assert.equal(e.code, "table-border-limit-exceeded"); lo = mid + 1; } }
  for (const format of ["esm", "global"]) {
    const page = await browser.newPage(), requests = []; await page.route("**/*", route => { requests.push(route.request().url()); return route.abort(); });
    if (format === "global") { await page.addScriptTag({ content: coreGlobal }); await page.addScriptTag({ content: global }); }
    const computed = await page.evaluate(async ({ normalized, esm, work }) => {
      const api = esm ? await import(esm) : PPTKit, layout = api.resolveNormalizedLayout(normalized);
      const direct = api.resolveTableBorders(normalized.slides[0].elements[0], { maxWorkUnits: work }); let quota;
      try { api.resolveTableBorders(normalized.slides[0].elements[0], { maxWorkUnits: work - 1 }); } catch (e) { quota = e.code; }
      return { layout, direct, quota };
    }, { normalized, esm: format === "esm" ? esm : null, work: lo });
    assert.deepEqual(computed.layout, expected); assert.deepEqual(computed.direct, resolveTableBorders(normalized.slides[0].elements[0])); assert.equal(computed.quota, "table-border-limit-exceeded");
    for (let index = 0; index < normalized.slides.length; index++) {
      const xml = entries.get(`ppt/slides/slide${index + 1}.xml`).toString(), table = expected.slides[index].elements[0];
      const result = await page.evaluate(({ xml, svg, table, theme }) => {
        const parse = (text, type) => new DOMParser().parseFromString(text, type), doc = parse(xml, "application/xml"), a = "http://schemas.openxmlformats.org/drawingml/2006/main", native = doc.getElementsByTagNameNS(a, "tbl")[0], rows = [...native.getElementsByTagNameNS(a, "tr")], grid = table.borderGrid;
        const role = { background1: "bg1", background2: "bg2", text1: "tx1", text2: "tx2", accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6", hyperlink: "hlink", followedHyperlink: "folHlink" };
        const sameLine = (line, style) => {
          if (!line || Number(line.getAttribute("w")) !== Math.round(style.width * 12700)) return false;
          const fill = [...line.children].find(n => ["noFill", "solidFill"].includes(n.localName));
          if (style.paint.type === "none") return fill?.localName === "noFill";
          const color = fill?.firstElementChild, expected = style.paint.color;
          if (typeof expected === "string" ? color?.localName !== "srgbClr" || color.getAttribute("val") !== expected.replace(/^#/, "").toUpperCase() : color?.localName !== "schemeClr" || color.getAttribute("val") !== role[expected.theme]) return false;
          const alpha = color.getElementsByTagNameNS(a, "alpha")[0];
          return (alpha ? Number(alpha.getAttribute("val")) : 100000) === Math.round(style.paint.opacity * table.opacity * 100000)
            && line.getElementsByTagNameNS(a, "prstDash")[0].getAttribute("val") === (style.dash === "dot" ? "sysDot" : style.dash);
        };
        const owners = Array.from({ length: grid.rowCount }, () => Array(grid.columnCount).fill(null));
        for (const at of table.cellLayout) {
          const cell = table.rows[at.rowIndex].cells[at.cellIndex], owner = { row: at.rowIndex, col: at.columnIndex, rs: cell.rowSpan, cs: cell.colSpan };
          for (let r = owner.row; r < owner.row + owner.rs; r++) for (let c = owner.col; c < owner.col + owner.cs; c++) owners[r][c] = owner;
        }
        let nativeEdges = 0;
        for (let r = 0; r < grid.rowCount; r++) {
          const cells = [...rows[r].children].filter(n => n.localName === "tc"); if (cells.length !== grid.columnCount) return { error: "physical-width" };
          for (let c = 0; c < grid.columnCount; c++) {
            const cell = cells[c], owner = owners[r][c], props = cell.getElementsByTagNameNS(a, "tcPr")[0];
            let edges = [["lnL", grid.vertical[r * (grid.columnCount + 1) + c]], ["lnR", grid.vertical[r * (grid.columnCount + 1) + c + 1]], ["lnT", grid.horizontal[r * grid.columnCount + c]], ["lnB", grid.horizontal[(r + 1) * grid.columnCount + c]]];
            if (owner && r === owner.row && c === owner.col && (owner.rs > 1 || owner.cs > 1)) {
              // Left and top already start on the anchor's physical slot.
              edges[1][1] = grid.vertical[r * (grid.columnCount + 1) + c + owner.cs];
              edges[3][1] = grid.horizontal[(r + owner.rs) * grid.columnCount + c];
            }
            for (const [tag, style] of edges) { if (!sameLine(props.getElementsByTagNameNS(a, tag)[0], style)) return { error: `edge:${r}:${c}:${tag}` }; nativeEdges++; }
            if (owner) {
              if ((cell.getAttribute("vMerge") === "1") !== (r > owner.row) || (cell.getAttribute("hMerge") === "1") !== (c > owner.col)) return { error: "merge-flags" };
              const expectedRows = r === owner.row ? owner.rs : 1, expectedColumns = c === owner.col ? owner.cs : 1;
              if (Number(cell.getAttribute("rowSpan") ?? 1) !== expectedRows || Number(cell.getAttribute("gridSpan") ?? 1) !== expectedColumns) return { error: "Office-merge-spans" };
            }
          }
        }
        const preview = parse(svg, "image/svg+xml"), lines = [...preview.querySelectorAll("[data-pptkit-table-border]")];
        const visible = [...grid.horizontal, ...grid.vertical].filter(s => s.paint.type === "solid" && s.width > 0 && s.paint.opacity > 0).length;
        if (lines.length !== visible) return { error: "preview-count" };
        for (const line of lines) {
          const [axis, r, c] = line.getAttribute("data-pptkit-table-border").split(":");
          const style = axis === "h" ? grid.horizontal[Number(r) * grid.columnCount + Number(c)] : grid.vertical[Number(r) * (grid.columnCount + 1) + Number(c)];
          const color = typeof style.paint.color === "string" ? style.paint.color : theme.colors[style.paint.color.theme];
          if (line.getAttribute("stroke").replace(/^#/, "").toUpperCase() !== color.replace(/^#/, "").toUpperCase() || Number(line.getAttribute("stroke-width")) !== style.width || Number(line.getAttribute("stroke-opacity")) !== style.paint.opacity) return { error: "preview-style" };
          if (Number(line.parentElement.parentElement.getAttribute("opacity")) !== table.opacity) return { error: "double-opacity" };
        }
        const htmlCells = [...preview.querySelectorAll("[data-pptkit-cell]")];
        if (htmlCells.length !== table.cellLayout.length || htmlCells.some(n => n.querySelector('[style*="border:"]'))) return { error: "double-border" };
        return { nativeEdges, previewLines: lines.length };
      }, { xml, svg: svg.slides[index].svg, table, theme: expected.theme });
      assert.equal(result.error, undefined, `${format}/${index}/${result.error}`); assert.ok(result.nativeEdges > 0);
    }
    await page.setContent(svg.slides[3].svg);
    const rgba = await page.locator('[data-pptkit-cell="0:0"]').evaluate(n => getComputedStyle(n).backgroundColor); assert.equal(rgba, "rgba(17, 34, 51, 0.25)");
    assert.deepEqual(requests, []); await page.close();
  }
});

test("edits, sizing and pagination recompute border geometry, and unsupported source border writes remain blocked", async () => {
  const document = tableBorderDeck(createPresentation, { theme: false }), slide = document.slides[2], original = slide.elements[0];
  const result = editTable(original, [{ type: "split", rowIndex: 1, columnIndex: 1 }, { type: "insert-row", index: 1, height: 20, cell: { content: "", style: { margin: 0 } } }], { frame: "fit-grid" }); slide.replaceElement(original.id, result.table);
  const before = normalizePresentation(document), options = { tableSizing: [{ elementId: original.id, autoRows: result.table.rows.map((_, row) => ({ row })) }], textMeasurement: { measure: () => ({ bounds: { x: 0, y: 0, width: 10, height: 40 } }) }, tablePagination: [{ elementId: original.id, area: { x: 10, y: 10, width: 180, height: 85 } }] };
  const layout = resolveLayout(document, options), fragments = layout.slides.filter(s => s.elements[0]?.id === original.id || s.elements[0]?.id.startsWith("pptkit:table:"));
  assert.equal(fragments.length, 2); assert.ok(fragments.every(s => s.elements[0].borderGrid.rowCount === 2)); assert.deepEqual(normalizePresentation(document), before);
  const source = (await generatePptx(document)).bytes, session = await importPptx(source, profile);
  try {
    const owner = session.document.slides[0], previous = owner.elements[0], edited = structuredClone(previous); edited.rows[0].cells[0].style.borders.left.width = 30; owner.replaceElement(previous.id, edited);
    const blocked = await session.prepareSave({ mode: "edit" }); assert.equal(blocked.status, "blocked"); assert.ok(blocked.report.diagnostics.some(d => d.code === "save-edit-unsupported"));
  } finally { session.dispose(); }
});

test("JSON Layout preserves border rendering while unknown versions, truncated edges and missing geometry reject", async () => {
  const document = tableBorderDeck(createPresentation), layout = resolveLayout(document);
  assert.deepEqual(await renderLayoutToSvg(JSON.parse(JSON.stringify(layout))), await renderPresentationToSvg(document));
  for (const mutate of [t => t.borderGrid.schemaVersion = "future", t => t.borderGrid.rowCount++, t => t.borderGrid.horizontal.pop(), t => delete t.cellLayout]) {
    const bad = structuredClone(layout); mutate(bad.slides[0].elements[0]); await assert.rejects(renderLayoutToSvg(bad), /table border Layout metadata/);
  }
});

test("merged-v2 updates Exporter anchor hints with all perimeter segments in Node and Chromium", async t => {
  const input = (await generatePptx(tableBorderDeck(createPresentation, { theme: false }))).bytes;
  const options = { ...profile, tableCellBorderWidthSaveProfile: "merged-v2" };
  const session = await importPptx(input, options);
  t.after(() => session.dispose());
  const [neighbor, wide] = session.document.slides.slice(1);
  const targets = session.report.tableCellBorderWidthSources;
  assert.equal(targets.some(({ slideId, field }) => slideId === neighbor.id && field.rowIndex === 0 && field.cellIndex === 0 && field.side === "right"), false);
  const updates = [neighbor, wide].map(slide => {
    const table = structuredClone(slide.elements[0]), borders = table.rows[0].cells[0].style.borders;
    borders.bottom.width = 5;
    if (slide === wide) borders.right.width = 6;
    slide.replaceElement(table.id, table);
    return table;
  });
  const right = targets.filter(({ slideId, field }) => slideId === wide.id && field.side === "right");
  assert.deepEqual(right.map(({ field }) => field.mergedAnchor ? "anchor" : field.segmentIndex), [0, 1, 2, "anchor"]);
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  const saved = await session.save(plan.plan);
  const before = readGeneratedZip(input), after = readGeneratedZip(saved.bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [part, body] of before) {
    if (!["ppt/slides/slide2.xml", "ppt/slides/slide3.xml"].includes(part)) {
      assert.deepEqual(after.get(part), body, part);
      continue;
    }
    const wide = part.endsWith("3.xml");
    let slot = -1;
    const expected = body.toString().replace(/<a:tcPr\b[^>]*>[\s\S]*?<\/a:tcPr>/g, cell => {
      slot++;
      if ((wide ? [0, 6, 7, 8] : [0, 3, 4]).includes(slot)) cell = cell.replace('<a:lnB w="25400"', '<a:lnB w="63500"');
      if (wide && [0, 2, 5, 8].includes(slot)) cell = cell.replace('<a:lnR w="50800"', '<a:lnR w="76200"');
      return cell;
    });
    assert.equal(slot, 8);
    assert.equal(after.get(part).toString(), expected);
  }
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const result = await page.evaluate(async ({ input, options, updates }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      updates.forEach((table, i) => session.document.slides[i + 1].replaceElement(table.id, table));
      const plan = await session.prepareSave({ mode: "edit" });
      if (plan.status !== "ready") throw Error(JSON.stringify(plan.report));
      const saved = await session.save(plan.plan);
      return { bytes: Array.from(saved.bytes), targets: session.report.tableCellBorderWidthSources, changes: saved.report.changes };
    } finally { session.dispose(); }
  }, { input: Array.from(input), options, updates });
  assert.deepEqual(result, { bytes: Array.from(saved.bytes), targets, changes: saved.report.changes });
});

test("PowerPoint round joins retain the visible ordinary edge and expose no conflicting merged bottom edit", async t => {
  const bytes = await readFile(new URL("../tests/fixtures/table-border-powerpoint-edit.pptx", import.meta.url));
  const parts = readGeneratedZip(bytes);
  const options = { ...profile, tableCellBorderWidthSaveProfile: "merged-v2" };
  const session = await importPptx(bytes, options);
  t.after(() => session.dispose());
  const [ordinary, merged] = session.document.slides;
  const left = ordinary.elements[0].rows[0].cells[0].style.borders.left;
  assert.equal(left.width, 2.25);
  assert.deepEqual(left.paint, { type: "solid", color: "000000", opacity: 1 });
  const targets = session.report.tableCellBorderWidthSources;
  assert.equal(targets.some(item => item.slideId === merged.id && item.field.rowIndex === 0 && item.field.cellIndex === 0 && item.field.side === "bottom"), false);
  const bottomStyle = merged.elements[0].rows[0].cells[0].style.borders.bottom;
  assert.equal(bottomStyle.width, 4.5);
  assert.deepEqual(bottomStyle.paint, left.paint);
  const origin = session.report.tableStyleInheritance.properties.find(item => item.source.part === "/ppt/slides/slide2.xml" &&
    item.rowIndex === 0 && item.columnIndex === 0 && item.property === "cell.border.bottom");
  assert.equal(origin.source.path, origin.target.path + "/a:tcPr[1]/a:lnB[1]");
  assert.deepEqual(origin.value, bottomStyle);
  assert.equal(targets.some(item => item.slideId === merged.id && item.field.rowIndex === 2 && item.field.cellIndex < 2 && item.field.side === "top"), false);
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  const preview = await renderPresentationToSvg(session.document);
  await page.setContent(preview.slides[1].svg);
  for (const column of [0, 1]) {
    const segment = page.locator(`[data-pptkit-table-border="h:2:${column}"]`);
    assert.equal(await segment.getAttribute("stroke-width"), "4.5");
    assert.equal(await segment.getAttribute("stroke"), "#000000");
  }
  await page.setContent(preview.slides[0].svg);
  const edge = page.locator('[data-pptkit-table-border="v:0:0"]');
  assert.equal(await edge.getAttribute("stroke-width"), "2.25");
  assert.equal(await edge.getAttribute("stroke"), "#000000");
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const actual = await page.evaluate(async ({ bytes, slides, options }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(bytes), options);
    try {
      const cells = slides.map(xml => Array.from(new DOMParser().parseFromString(xml, "application/xml").getElementsByTagNameNS("*", "tc")));
      const width = (cell, side) => cell.getElementsByTagNameNS("*", "ln" + side)[0].getAttribute("w");
      return {
        bottomStyle: session.document.slides[1].elements[0].rows[0].cells[0].style.borders.bottom,
        left: session.document.slides[0].elements[0].rows[0].cells[0].style.borders.left,
        targets: session.report.tableCellBorderWidthSources,
        ordinary: width(cells[0][0], "L"),
        span: ["rowSpan", "gridSpan"].map(key => cells[1][0].getAttribute(key)),
        bottom: [0, 3, 4].map(i => width(cells[1][i], "B")),
        neighbors: [6, 7].map(i => width(cells[1][i], "T")),
        wide: [0, 2, 5, 8].map(i => width(cells[2][i], "R")),
      };
    } finally { session.dispose(); }
  }, { bytes: Array.from(bytes), slides: [1, 2, 3].map(i => parts.get(`ppt/slides/slide${i}.xml`).toString()), options });
  assert.deepEqual(actual, { left, bottomStyle, targets, ordinary: "28575", span: ["2", "2"], bottom: ["57150", "63500", "63500"],
    neighbors: ["57150", "57150"], wide: Array(4).fill("76200") });
});

test("shared-v3 changes exactly five widths on the retained PowerPoint merge in Node and Chromium", async t => {
  const input = await readFile(new URL("../tests/fixtures/table-border-powerpoint-edit.pptx", import.meta.url));
  const options = { ...profile, tableCellBorderWidthSaveProfile: "shared-v3" };
  const session = await importPptx(input, options);
  t.after(() => session.dispose());
  const slide = session.document.slides[1], table = structuredClone(slide.elements[0]);
  const targets = session.report.tableCellBorderWidthSources.filter(item => item.field.sharedEdge);
  assert.deepEqual(targets.map(t => t.expectedEmu), [63500, 63500, 57150, 57150, 57150]);
  table.rows[0].cells[0].style.borders.bottom.width = 3;
  for (const c of table.rows[2].cells.slice(0, 2)) c.style.borders.top.width = 3;
  slide.replaceElement(table.id, table);
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready", JSON.stringify(plan.report));
  const saved = await session.save(plan.plan);
  const before = readGeneratedZip(input), after = readGeneratedZip(saved.bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [part, body] of before) {
    if (part !== "ppt/slides/slide2.xml") { assert.deepEqual(after.get(part), body, part); continue; }
    let slot = -1, replacements = 0;
    const expected = body.toString().replace(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, cell => {
      slot++;
      const side = [0, 3, 4].includes(slot) ? "B" : [6, 7].includes(slot) ? "T" : undefined;
      if (!side) return cell;
      const token = `<a:ln${side} w="${[3, 4].includes(slot) ? 63500 : 57150}"`;
      assert.ok(cell.includes(token));
      replacements++;
      return cell.replace(token, `<a:ln${side} w="38100"`);
    });
    assert.equal(replacements, 5);
    assert.equal(after.get(part).toString(), expected);
  }
  const reopened = await importPptx(saved.bytes, options);
  t.after(() => reopened.dispose());
  assert.deepEqual(reopened.report.tableCellBorderWidthSources.filter(t => t.field.sharedEdge).map(t => t.expectedEmu), Array(5).fill(38100));
  const preview = await renderPresentationToSvg(reopened.document);
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.setContent(preview.slides[1].svg);
  for (const column of [0, 1]) {
    const edge = page.locator(`[data-pptkit-table-border="h:2:${column}"]`);
    assert.equal(await edge.getAttribute("stroke-width"), "3");
    assert.equal(await edge.getAttribute("stroke"), "#000000");
  }
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const actual = await page.evaluate(async ({ input, options, table }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      session.document.slides[1].replaceElement(table.id, table);
      const plan = await session.prepareSave({ mode: "edit" });
      if (plan.status !== "ready") throw Error(JSON.stringify(plan.report));
      const saved = await session.save(plan.plan);
      return { bytes: Array.from(saved.bytes), targets: session.report.tableCellBorderWidthSources.filter(t => t.field.sharedEdge), changes: saved.report.changes };
    } finally { session.dispose(); }
  }, { input: Array.from(input), options, table });
  assert.deepEqual(actual, { bytes: Array.from(saved.bytes), targets, changes: saved.report.changes });
});

for (const [fixture, width, segments] of [
  ["right", 2.25, [["76200", "FF0000"], ["76200", "FF0000"]]],
  ["segmented", 3, [["50800", "00AA00"], ["63500", "0000FF"]]],
]) test(`PowerPoint ${fixture} right border preview follows the black anchor despite stale continuations`, async t => {
  const input = await readFile(new URL(`../tests/fixtures/table-border-powerpoint-${fixture}.pptx`, import.meta.url));
  const options = { ...profile, tableCellBorderWidthSaveProfile: "shared-v3" };
  const session = await importPptx(input, options);
  t.after(() => session.dispose());
  const right = session.document.slides[1].elements[0].rows[0].cells[0].style.borders.right;
  assert.equal(right.width, width);
  const origin = session.report.tableStyleInheritance.properties.find(item => item.source.part === "/ppt/slides/slide2.xml" &&
    item.rowIndex === 0 && item.columnIndex === 0 && item.property === "cell.border.right");
  assert.equal(origin.source.path, origin.target.path + "/a:tcPr[1]/a:lnR[1]");
  assert.deepEqual(origin.value, right);
  assert.equal(right.paint.color, "000000");
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.setContent((await renderPresentationToSvg(session.document)).slides[1].svg);
  for (const row of [0, 1]) {
    const edge = page.locator(`[data-pptkit-table-border="v:${row}:2"]`);
    assert.equal(await edge.getAttribute("stroke-width"), String(width));
    assert.equal(await edge.getAttribute("stroke"), "#000000");
  }
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const result = await page.evaluate(async ({ input, options, xml }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      const cells = new DOMParser().parseFromString(xml, "application/xml").getElementsByTagNameNS("*", "tc");
      const sources = [0, 1, 4, 2, 5].map(i => {
        const line = cells[i].getElementsByTagNameNS("*", i === 2 || i === 5 ? "lnL" : "lnR")[0];
        return [line.getAttribute("w"), line.getElementsByTagNameNS("*", "solidFill")[0].firstElementChild.getAttribute("val")];
      });
      return { right: session.document.slides[1].elements[0].rows[0].cells[0].style.borders.right, sources };
    } finally { session.dispose(); }
  }, { input: Array.from(input), options, xml: readGeneratedZip(input).get("ppt/slides/slide2.xml").toString() });
  const confirmed = [String(width * 12700), "tx1"];
  assert.deepEqual(result, { right, sources: [confirmed, ...segments, confirmed, confirmed] });
});

test("off-origin segmented merges retain all four sides and hidden first segments over three rounds", async () => {
  let document = segmentedBorderDeck(createPresentation);
  const grids = doc => resolveLayout(doc).slides.map(s => s.elements[0].borderGrid);
  const expected = grids(document);
  for (let round = 0; round < 3; round++) {
    const result = await generatePptx(document), session = await importPptx(result.bytes, profile);
    try {
      assert.deepEqual(grids(session.document), expected);
      document = session.document;
    } finally { session.dispose(); }
  }
});

for (const rgb of [false, true]) test(`Segment ${rgb ? "colors" : "widths"} preserve gaps and edit ten lines identically in Node and Chromium`, async t => {
  const { bytes } = await generatePptx(segmentedBorderDeck(createPresentation));
  const options = { ...profile, tableCellBorderWidthSaveProfile: "segments-v4", ...(rgb ? { tableCellBorderColorSaveProfile: "segments-rgb-v1" } : {}) };
  const session = await importPptx(bytes, options);
  t.after(() => session.dispose());
  const [slide, hidden] = session.document.slides;
  const targets = session.report.tableCellBorderColorSources ?? session.report.tableCellBorderWidthSources.filter(s => s.field.segmentOf);
  assert.equal(targets.length, 38);
  const gaps = targets.filter(s => s.slideId === hidden.id && ["right", "bottom"].includes(s.field.segmentOf.side));
  assert.deepEqual(gaps.filter(s => s.field.segmentOf.role === "facing").map(s => s.field.segmentOf.index).sort(), [1, 1, 2]);
  const table = structuredClone(slide.elements[0]);
  const strokes = [table.rows[0].cells[2].style.borders.bottom, table.rows[1].cells[2].style.borders.left,
    table.rows[2].cells[0].style.borders.right, table.rows[3].cells[1].style.borders.top];
  const values = rgb ? ["FF0033", "FF9900", "2255AA", "7711DD"] : [7, 8, 5, 6];
  const value = stroke => rgb ? stroke.paint.color : stroke.width;
  const original = resolveLayout(session.document).slides[0].elements[0].borderGrid;
  strokes.forEach((stroke, i) => {
    if (rgb) stroke.paint.color = values[i];
    else stroke.width = values[i];
  });
  slide.replaceElement(table.id, table);
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  const saved = await session.save(plan.plan);
  assert.equal(saved.report.changes.length, 4);
  const before = readGeneratedZip(bytes), after = readGeneratedZip(saved.bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [name, payload] of before) {
    if (name !== "ppt/slides/slide1.xml") { assert.deepEqual(after.get(name), payload); continue; }
    const changes = new Map([["2B", "7T"], ["6R", "8R", "9L"], ["10R", "11L"], ["6B", "11B", "16T"]]
      .flatMap((keys, index) => keys.map(key => [key, values[index]])));
    let index = -1;
    const expected = payload.toString().replace(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, cell => {
      index++;
      return cell.replace(/<a:ln([LRTB]) w="\d+"[^>]*>[\s\S]*?<\/a:ln\1>/g, (line, side) => {
        const key = index + side, replacement = changes.get(key);
        if (!changes.delete(key)) return line;
        return rgb ? line.replace(/srgbClr val="[A-F0-9]{6}"/, `srgbClr val="${replacement}"`) : line.replace(/w="\d+"/, `w="${12700 * replacement}"`);
      });
    });
    assert.equal(changes.size, 0);
    assert.equal(after.get(name).toString(), expected);
  }
  const reopened = await importPptx(saved.bytes, options);
  t.after(() => reopened.dispose());
  const grid = resolveLayout(reopened.document).slides[0].elements[0].borderGrid;
  const expected = structuredClone(original);
  for (const [i, stroke] of [expected.horizontal[7], expected.vertical[10], expected.vertical[13], expected.horizontal[16]].entries()) {
    if (rgb) stroke.paint.color = values[i];
    else stroke.width = values[i];
  }
  assert.deepEqual(grid, expected);
  assert.deepEqual([grid.horizontal[7], grid.vertical[10], grid.vertical[13], grid.horizontal[16]].map(value), values);
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const result = await page.evaluate(async ({ input, options, table }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      session.document.slides[0].replaceElement(table.id, table);
      const plan = await session.prepareSave({ mode: "edit" });
      if (plan.status !== "ready") throw Error(JSON.stringify(plan.report));
      const output = await session.save(plan.plan);
      return { bytes: [...output.bytes], targets: session.report.tableCellBorderColorSources ?? session.report.tableCellBorderWidthSources.filter(s => s.field.segmentOf) };
    } finally { session.dispose(); }
  }, { input: [...bytes], options, table });
  assert.deepEqual(result, { bytes: [...saved.bytes], targets });
});

async function checkUniformRecolor(t, page, bytes, widthOptions) {
  const options = { ...widthOptions, tableCellBorderColorSaveProfile: "perimeter-rgb-v3" };
  const session = await importPptx(bytes, options);
  t.after(() => session.dispose());
  const sources = session.report.tableCellEdgeColorSources.filter(t => t.field.uniformPerimeter);
  const slide = session.document.slides[0], table = structuredClone(slide.elements[0]);
  assert.equal(sources.length, 22);
  assert.ok(sources.every(s => s.slideId === slide.id && s.expected === "2266CC"));
  assert.equal(sources.filter(s => s.field.role === "merged").length, 1);
  for (const { field } of sources) {
    if (field.role === "perimeter") continue;
    const style = table.rows[field.rowIndex].cells[field.cellIndex].style;
    const line = field.role === "merged" ? style.stroke : style.borders[field.side];
    line.paint.color = "DD1155";
  }
  slide.replaceElement(table.id, table);
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  const saved = await session.save(plan.plan);
  assert.equal(saved.report.changes.length, 11);
  const before = readGeneratedZip(bytes), after = readGeneratedZip(saved.bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [name, payload] of before) {
    if (name !== "ppt/slides/slide1.xml") { assert.deepEqual(after.get(name), payload); continue; }
    const xml = payload.toString();
    assert.equal(xml.match(/<a:srgbClr val="2266CC"/g).length, 22);
    assert.equal(after.get(name).toString(), xml.replaceAll('<a:srgbClr val="2266CC"', '<a:srgbClr val="DD1155"'));
  }
  const reopened = await importPptx(saved.bytes, options);
  t.after(() => reopened.dispose());
  const grid = resolveLayout(reopened.document).slides[0].elements[0].borderGrid;
  const strokes = [...grid.horizontal.slice(6, 9), ...grid.horizontal.slice(16, 19), ...[7, 13, 10, 16].map(i => grid.vertical[i])];
  assert.ok(strokes.every(s => s.paint.color === "DD1155" && s.width === 3.5));
  const observed = await page.evaluate(async ({ input, options, table }) => {
    const s = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      s.document.slides[0].replaceElement(table.id, table);
      const plan = await s.prepareSave({ mode: "edit" });
      const result = await s.save(plan.plan);
      return { bytes: [...result.bytes], targets: s.report.tableCellEdgeColorSources };
    } finally { s.dispose(); }
  }, { input: [...bytes], options, table });
  assert.deepEqual(observed, { bytes: [...saved.bytes], targets: session.report.tableCellEdgeColorSources });
}

test("equal widths consolidate a complete single-color perimeter without joining distinct paints or hidden gaps", async t => {
  const options = { ...profile, tableCellBorderWidthSaveProfile: "segments-v4" };
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  for (const color of ["2266CC", undefined]) {
    const { bytes } = await generatePptx(segmentedBorderDeck(createPresentation, { color }));
    const s = await importPptx(bytes, options);
    t.after(() => s.dispose());
    const tables = s.document.slides.map(slide => {
      const table = structuredClone(slide.elements[0]);
      for (const { slideId, field } of s.report.tableCellBorderWidthSources) {
        if (slideId === slide.id && field.segmentOf?.role === "facing") {
          table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side].width = 3.5;
        }
      }
      slide.replaceElement(table.id, table);
      return table;
    });
    const requested = normalizePresentation(s.document);
    const plan = await s.prepareSave({ mode: "edit" });
    assert.equal(plan.status, "ready");
    const saved = await s.save(plan.plan);
    assert.equal(saved.report.changes.length, 18);
    assert.deepEqual(normalizePresentation(s.document), requested);
    const original = readGeneratedZip(bytes), parts = readGeneratedZip(saved.bytes);
    assert.deepEqual([...parts.keys()].sort(), [...original.keys()].sort());
    let count = 0;
    for (const [name, body] of original) {
      if (!/^ppt\/slides\/slide[12]\.xml$/.test(name)) { assert.deepEqual(parts.get(name), body); continue; }
      const expected = body.toString().replace(/<a:ln([LRTB]) w="(\d+)"/g, (tag, side, width) => {
        if (Number(width) <= 12700) return tag;
        count++;
        return `<a:ln${side} w="44450"`;
      });
      assert.equal(parts.get(name).toString(), expected);
    }
    assert.equal(count, 38);
    const reopened = await importPptx(saved.bytes, options);
    t.after(() => reopened.dispose());
    const [first, second] = reopened.document.slides.map(slide => slide.elements[0].rows[1].cells[1].style);
    const remaining = reopened.report.tableCellBorderWidthSources.filter(t => t.field.segmentOf?.role === "facing");
    assert.equal(remaining.length, color ? 3 : 18);
    if (color) {
      const uniform = await importPptx(saved.bytes, { ...options, tableCellBorderColorSaveProfile: "edges-rgb-v2" });
      t.after(() => uniform.dispose());
      assert.ok(!uniform.report.tableCellEdgeColorSources.some(s => s.slideId === uniform.document.slides[0].id));
      await checkUniformRecolor(t, page, saved.bytes, options);
      assert.equal(first.stroke.width, 3.5);
      assert.equal(first.stroke.paint.color, color);
      assert.equal(first.borders, undefined);
      assert.equal(second.borders.top.width, 3.5);
      assert.equal(second.borders.left.width, 3.5);
      assert.equal(second.borders.right, undefined);
      assert.equal(second.borders.bottom, undefined);
    }
    assert.deepEqual(resolveLayout(reopened.document).slides.map(s => s.elements[0].borderGrid),
      resolveLayout(s.document).slides.map(s => s.elements[0].borderGrid));
    const result = await page.evaluate(async ({ input, tables, options }) => {
      const session = await PPTKit.importPptx(Uint8Array.from(input), options);
      try {
        tables.forEach((table, i) => session.document.slides[i].replaceElement(table.id, table));
        const plan = await session.prepareSave({ mode: "edit" });
        if (plan.status !== "ready") throw Error(JSON.stringify(plan.report));
        return Array.from((await session.save(plan.plan)).bytes);
      } finally { session.dispose(); }
    }, { input: Array.from(bytes), tables, options });
    assert.deepEqual(result, Array.from(saved.bytes));
  }
});

test("whole edge colors survive segment consolidation on four sides without filling gaps in Node and Chromium", async t => {
  const options = { ...profile, tableCellBorderWidthSaveProfile: "segments-v4", tableCellBorderColorSaveProfile: "edges-rgb-v2" };
  const { bytes } = await generatePptx(segmentedBorderDeck(createPresentation, { color: "2266CC" }));
  const widths = { top: 3, bottom: 4, left: 5, right: 6 };
  const colors = { top: "B01562", bottom: "5D22CC", left: "BB5011", right: "067655" };
  const initial = await importPptx(bytes, options);
  t.after(() => initial.dispose());
  assert.deepEqual(initial.report.tableCellEdgeColorSources, []);
  for (const slide of initial.document.slides) {
    const table = structuredClone(slide.elements[0]);
    for (const { slideId, field } of initial.report.tableCellBorderWidthSources) {
      if (slide.id !== slideId || field.segmentOf?.role !== "facing") continue;
      table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side].width = widths[field.segmentOf.side];
    }
    slide.replaceElement(table.id, table);
  }
  const joined = await initial.save((await initial.prepareSave({ mode: "edit" })).plan);
  const session = await importPptx(joined.bytes, options);
  t.after(() => session.dispose());
  const sources = session.report.tableCellEdgeColorSources;
  assert.equal(sources.length, 32);
  assert.equal(session.report.tableCellBorderColorSources.filter(s => s.field.segmentOf.role === "facing").length, 3);
  const tables = session.document.slides.map((slide, i) => {
    const table = structuredClone(slide.elements[0]);
    const group = sources.filter(s => s.slideId === slide.id);
    assert.deepEqual(group.filter(s => s.field.role === "merged").map(s => s.field.edge.side).sort(),
      i ? ["left", "top"] : ["bottom", "left", "right", "top"]);
    for (const { field } of group) {
      if (field.role === "perimeter") continue;
      table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side].paint.color = colors[field.edge.side];
    }
    slide.replaceElement(table.id, table);
    return table;
  });
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  const saved = await session.save(plan.plan);
  assert.equal(saved.report.changes.length, 21);
  const before = readGeneratedZip(joined.bytes), after = readGeneratedZip(saved.bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  let changed = 0;
  for (const [name, body] of before) {
    const page = /^ppt\/slides\/slide([12])\.xml$/.exec(name)?.[1];
    if (!page) { assert.deepEqual(after.get(name), body); continue; }
    const expected = body.toString().replace(/<a:ln[LRTB] w="(\d+)"><a:solidFill><a:srgbClr val="2266CC"/g, (tag, w) => {
      const side = Object.keys(widths).find(side => widths[side] * 12700 === Number(w));
      if (page === "2" && (side === "bottom" || side === "right")) return tag;
      changed++;
      return tag.replace("2266CC", colors[side]);
    });
    assert.equal(after.get(name).toString(), expected);
  }
  assert.equal(changed, 32);
  const reopened = await importPptx(saved.bytes, options);
  t.after(() => reopened.dispose());
  assert.equal(reopened.report.tableCellEdgeColorSources.length, 32);
  assert.deepEqual(resolveLayout(reopened.document).slides.map(s => s.elements[0].borderGrid),
    resolveLayout(session.document).slides.map(s => s.elements[0].borderGrid));
  await verifyEdgeBrowserSave(t, joined.bytes, options, tables, sources, saved.bytes);
});

async function verifyEdgeBrowserSave(t, input, options, tables, sources, output) {
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const result = await page.evaluate(async ({ input, options, tables }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      tables.forEach((table, i) => session.document.slides[i].replaceElement(table.id, table));
      const prepared = await session.prepareSave({ mode: "edit" });
      const saved = await session.save(prepared.plan);
      return { sources: session.report.tableCellEdgeColorSources, bytes: [...saved.bytes] };
    } finally { session.dispose(); }
  }, { input: [...input], options, tables });
  assert.deepEqual(result, { sources, bytes: [...output] });
}

test("staggered adjacent merges update all physical lines in Node and Chromium", async t => {
  const options = { ...profile, tableCellBorderWidthSaveProfile: "adjacent-v5", tableCellBorderColorSaveProfile: "perimeter-rgb-v3" };
  const { bytes } = await generatePptx(adjacentBorderDeck(createPresentation));
  const session = await importPptx(bytes, options);
  t.after(() => session.dispose());
  const sources = session.report.tableCellEdgeColorSources;
  const widths = [5, 6], colors = ["BB1155", "118855"];
  const tables = session.document.slides.map((slide, i) => {
    const table = structuredClone(slide.elements[0]);
    const group = sources.filter(s => s.slideId === slide.id && s.field.edge.adjacent && s.expected === "2266CC");
    assert.equal(group.length, 10);
    for (const { field } of group) {
      if (field.role === "perimeter") continue;
      const line = table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side];
      line.width = widths[i];
      line.paint.color = colors[i];
    }
    slide.replaceElement(table.id, table);
    return table;
  });
  const saved = await session.save((await session.prepareSave({ mode: "edit" })).plan);
  assert.equal(saved.report.changes.length, 16);
  const after = readGeneratedZip(saved.bytes);
  for (const [name, body] of readGeneratedZip(bytes)) {
    const i = Number(/^ppt\/slides\/slide([12])\.xml$/.exec(name)?.[1]) - 1;
    if (Number.isNaN(i)) { assert.deepEqual(after.get(name), body); continue; }
    const src = 'w="38100"><a:solidFill><a:srgbClr val="2266CC"';
    assert.equal(body.toString().split(src).length, 11);
    assert.equal(after.get(name).toString(), body.toString().replaceAll(src,
      src.replace("38100", String(widths[i] * 12700)).replace("2266CC", colors[i])));
  }
  const reopened = await importPptx(saved.bytes, options);
  t.after(() => reopened.dispose());
  assert.deepEqual(resolveLayout(reopened.document).slides.map(s => s.elements[0].borderGrid),
    resolveLayout(session.document).slides.map(s => s.elements[0].borderGrid));
  await verifyEdgeBrowserSave(t, bytes, options, tables, sources, saved.bytes);
});

test("compacted adjacent borders keep all three grid slots visible across native suppression in Node and Chromium", async t => {
  const options = { ...profile, tableCellBorderWidthSaveProfile: "adjacent-v5", tableCellBorderColorSaveProfile: "perimeter-rgb-v3" };
  for (const vertical of [false, true]) {
    const bytes = tableBytes(compactAdjacent(vertical), vertical);
    const s = await importPptx(bytes, options);
    t.after(() => s.dispose());
    const slide = s.document.slides[0], table = structuredClone(slide.elements[0]);
    const sources = s.report.tableCellEdgeColorSources;
    assert.equal(sources.length, 5);
    for (const { field } of sources) {
      if (field.role === "perimeter") continue;
      const line = table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side];
      line.width = 4;
      line.paint.color = "2244CC";
    }
    slide.replaceElement(table.id, table);
    const saved = await s.save((await s.prepareSave({ mode: "edit" })).plan);
    const reopened = await importPptx(saved.bytes, options);
    t.after(() => reopened.dispose());
    const grid = resolveLayout(reopened.document).slides[0].elements[0].borderGrid;
    const slots = vertical ? [1, 4, 7].map(i => grid.vertical[i]) : grid.horizontal.slice(3, 6);
    assert.deepEqual(slots.map(line => [line.width, line.paint.color]), Array(3).fill([4, "2244CC"]));
    await verifyEdgeBrowserSave(t, bytes, options, [table], sources, saved.bytes);
  }
});
