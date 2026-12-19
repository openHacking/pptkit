import assert from "node:assert/strict";
import test from "node:test";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { chromium } from "@playwright/test";
import { createPresentation, normalizePresentation } from "../packages/core/dist/index.js";
import { generatePptx } from "../packages/pptx-exporter/dist/index.js";
import { importPptx, compareOpcPackages, inspectOpcClosure } from "../packages/pptx-parser/dist/index.js";
import { createTableSaveFixture } from "../tests/fixtures/table-save.mjs";
import { png } from "../packages/pptx-parser/test/image-fixture.mjs";
import { zip } from "../packages/pptx-parser/test/zip-fixture.mjs";
import { readGeneratedZip } from "../tests/support/read-generated-zip.mjs";

const profile = { projection: "content", editSaveProfile: "text-runs-v3" };
const hash = bytes => createHash("sha256").update(bytes).digest("hex");
async function source({ solidCell = false } = {}) {
  const parts = readGeneratedZip((await generatePptx(createTableSaveFixture(createPresentation, png))).bytes);
  const name = "ppt/slides/slide1.xml", xml = parts.get(name).toString();
  const control = xml.replace("<a:tcPr", '<a:tcPr vert="horz" xmlns:x="urn:future" x:opaque="cell-control"');
  parts.set(name, Buffer.from(solidCell ? control.replace("<a:noFill/></a:tcPr>",
    '<a:solidFill><a:srgbClr val="ABCDEF"><a:alpha val="90000"/></a:srgbClr></a:solidFill></a:tcPr>') : control));
  parts.set("orphan.xml", Buffer.from('<future xmlns="urn:future">retained</future>'));
  return zip([...parts].map(([name, body]) => ({ name, body }))).bytes;
}
function edit(session, round) {
  const slide = session.document.slides[0];
  for (const element of slide.elements) {
    const copy = structuredClone(element);
    if (copy.type === "shape" && copy.text) copy.text.content[0].runs[0].text = `Shape round ${round}`;
    else if (copy.type === "table" && copy.columns.length === 2) copy.rows[0].cells[0].content[0].runs[0].text = `Cell round ${round}`;
    else if (copy.type === "table" && copy.columns.length === 3) {
      copy.rows[1].cells[0].content[0].runs[0].text = `Merged round ${round}`;
      copy.rows[2].cells[0].content[0].runs[0].text = `Last row round ${round}`;
    } else continue;
    const index = slide.elements.indexOf(element); slide.removeElement(element.id); slide.insertElement(index, copy);
  }
  const notes = structuredClone(slide.notes); notes[0].runs[0].text = `Notes round ${round}`; slide.setNotes(notes);
}
async function save(session) {
  const plan = await session.prepareSave({ mode: "edit" }); assert.equal(plan.status, "ready", JSON.stringify(plan.report));
  return session.save(plan.plan);
}

test("direct cell border widths, layout, fill, margin and matching grid size saves are identical in Node and the browser bundle", async t => {
  const input = await source({ solidCell: true }), options = { ...profile, tableCellMarginSaveProfile: "direct-v1", tableGridSizeSaveProfile: "exact-v1", tableCellTextLayoutSaveProfile: "direct-v1", tableCellFillSaveProfile: "solid-rgb-v1", tableCellBorderWidthSaveProfile: "merged-v2" };
  const node = await importPptx(input, options);
  t.after(() => node.dispose());
  const slide = node.document.slides[0], original = slide.elements.find(element => element.type === "table");
  const table = structuredClone(original);
  const style = table.rows[0].cells[0].style;
  assert.equal(node.report.tableCellBorderWidthSources.filter(item => item.field.mergedAnchor).length, 4);
  style.stroke.width = 3;
  table.rows[0].cells[1].style.stroke.width = 2;
  style.margin.left += 3;
  style.verticalAlign = "bottom";
  style.textDirection = "rotate270";
  style.fill = { type: "solid", color: "CC3300", opacity: 0.8 };
  table.columns[0] += 5;
  table.box.width += 5;
  slide.replaceElement(table.id, table);
  const expected = await save(node);
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.addScriptTag({ content: await readFile("packages/pptx-parser/dist/browser/global.js", "utf8") });
  const actual = await page.evaluate(async ({ input, options, table }) => {
    const session = await PPTKit.importPptx(Uint8Array.from(input), options);
    try {
      session.document.slides[0].replaceElement(table.id, table);
      const prepared = await session.prepareSave({ mode: "edit" });
      if (prepared.status !== "ready") throw Error(JSON.stringify(prepared.report.diagnostics));
      const { bytes, report } = await session.save(prepared.plan);
      return { bytes: Array.from(bytes), changes: report.changes };
    } finally { session.dispose(); }
  }, { input: Array.from(input), options, table });
  assert.deepEqual(actual.bytes, Array.from(expected.bytes));
  assert.deepEqual(actual.changes, expected.report.changes);
});

test("PowerPoint-interactive cell layout rebinds for another source-preserving save", async t => {
  const sourceUrl = new URL("../tests/fixtures/table-cell-text-layout-parser-edit.pptx", import.meta.url);
  const nativeUrl = new URL("../tests/fixtures/table-cell-text-layout-powerpoint-edit.pptx", import.meta.url);
  const [input, native] = await Promise.all([readFile(sourceUrl), readFile(nativeUrl)]);
  assert.equal(hash(input), "31391b023b16d683dd70df8addf5a0ec541d6475291af216f98e9d60e66a0a84");
  assert.equal(hash(native), "85f3dab1e35df47fc495bf3830883451aa6c3c66d2ad421e4c78acaf0b86f795");
  const slidePart = "ppt/slides/slide1.xml";
  const cellProperties = bytes => [...bytes.toString().matchAll(/<a:tcPr\b[^>]*>/g)].map(([tag]) =>
    ["anchor", "vert"].map(name => tag.match(new RegExp(`\\b${name}="([^"]+)"`))?.[1]));
  assert.deepEqual(cellProperties(readGeneratedZip(input).get(slidePart)), [["b", "horz"], ["ctr", "vert"], ["t", "vert"]]);
  const before = readGeneratedZip(native);
  assert.deepEqual(cellProperties(before.get(slidePart)), [["ctr", "vert270"], ["ctr", "vert"], [undefined, "vert"]]);

  const options = { ...profile, tableCellTextLayoutSaveProfile: "direct-v1" };
  const session = await importPptx(native, options);
  t.after(() => session.dispose());
  assert.deepEqual(session.report.tableCellTextLayoutSources.map(item => [item.field.cellIndex, item.field.property, item.expected]), [
    [0, "verticalAlign", "middle"], [0, "textDirection", "rotate270"],
    [1, "verticalAlign", "middle"], [1, "textDirection", "rotate90"], [2, "textDirection", "rotate90"],
  ]);
  const slide = session.document.slides[0], table = structuredClone(slide.elements.find(item => item.type === "table"));
  Object.assign(table.rows[0].cells[0].style, { verticalAlign: "bottom", textDirection: "horizontal" });
  slide.replaceElement(table.id, table);
  const { bytes } = await save(session);
  const after = readGeneratedZip(bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [part, contents] of before) {
    if (part === slidePart) assert.equal(after.get(part).toString(), contents.toString().replace('vert="vert270" anchor="ctr"', 'vert="horz" anchor="b"'));
    else assert.deepEqual(after.get(part), contents, part);
  }
});

test("PowerPoint uniform borders, RGB and quantized alpha rebind for another source-preserving save", async t => {
  const sourceUrl = new URL("../tests/fixtures/table-cell-fill-parser-edit.pptx", import.meta.url);
  const nativeUrl = new URL("../tests/fixtures/table-cell-fill-powerpoint-edit.pptx", import.meta.url);
  const [input, native] = await Promise.all([readFile(sourceUrl), readFile(nativeUrl)]);
  assert.equal(hash(input), "7732726023aa642b623959190b9d5499d62b5574f1c97bdc3e47eaf0b454ddda");
  assert.equal(hash(native), "22d38308754d97e368781046754697b05860abb2f88fa26b6003eb9a066392e3");
  const slidePart = "ppt/slides/slide1.xml";
  const cellFills = contents => [...contents.toString().matchAll(/<a:tcPr\b[^>]*>([\s\S]*?)<\/a:tcPr>/g)].map(([, body]) => {
    const rgb = body.match(/<a:solidFill><a:srgbClr val="([0-9A-F]+)"(?:\/>|>([\s\S]*?)<\/a:srgbClr>)<\/a:solidFill>/);
    return [rgb?.[1], rgb?.[2]?.match(/<a:alpha val="(\d+)"\/>/)?.[1]];
  });
  assert.deepEqual(cellFills(readGeneratedZip(input).get(slidePart)), [["D94618", "60000"], ["673EA5", "35000"], ["73C396", undefined]]);
  const before = readGeneratedZip(native);
  assert.deepEqual(cellFills(before.get(slidePart)), [["246CBD", "45098"], ["673EA5", "35000"], ["73C396", undefined]]);
  const options = { ...profile, tableCellFillSaveProfile: "solid-rgb-v1", tableCellBorderWidthSaveProfile: "direct-v1" };
  const session = await importPptx(native, options);
  t.after(() => session.dispose());
  assert.deepEqual(session.report.tableCellFillSources.map(item => [item.field.cellIndex, item.field.property, item.expected]), [
    [0, "color", "246CBD"], [0, "opacity", 0.45098], [1, "color", "673EA5"], [1, "opacity", 0.35], [2, "color", "73C396"],
  ]);
  const slide = session.document.slides[0], table = structuredClone(slide.elements.find(item => item.type === "table"));
  assert.equal(session.report.tableCellBorderWidthSources.length, 12);
  table.rows[0].cells[0].style.stroke.width = 2;
  table.rows[0].cells[0].style.fill = { type: "solid", color: "D94618", opacity: 0.6 };
  slide.replaceElement(table.id, table);
  const { bytes } = await save(session);
  const after = readGeneratedZip(bytes);
  assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
  for (const [part, contents] of before) {
    if (part === slidePart) assert.equal(after.get(part).toString(), contents.toString()
      .replace(/<a:tcPr\b[\s\S]*?<\/a:tcPr>/, cell => cell.replaceAll('w="12700"', 'w="25400"'))
      .replace('val="246CBD"><a:alpha val="45098"', 'val="D94618"><a:alpha val="60000"'));
    else assert.deepEqual(after.get(part), contents, part);
  }
});

test("three mixed-owner v3 rounds retain chart/workbook/images/unknown parts and both table grids", async () => {
  let input = await source(), previousSize;
  const original = readGeneratedZip(input), graph = await inspectOpcClosure(input, { roots: ["/"] });
  for (let round = 1; round <= 3; round++) {
    const session = await importPptx(input, profile); edit(session, round);
    const saved = await save(session), parts = readGeneratedZip(saved.bytes);
    assert.equal(saved.report.changes.length, 5); assert.deepEqual(saved.report.losses, []);
    const changes = (await compareOpcPackages(input, saved.bytes)).differences;
    assert.deepEqual(changes.map(d => [d.code, d.part]), [["payload-changed", "/ppt/notesSlides/notesSlide1.xml"], ["payload-changed", "/ppt/slides/slide1.xml"]]);
    for (const [name, bytes] of original) if (!["ppt/slides/slide1.xml", "ppt/notesSlides/notesSlide1.xml"].includes(name)) assert.equal(hash(parts.get(name)), hash(bytes), name);
    assert.ok(parts.get("ppt/slides/slide1.xml").toString().includes('x:opaque="cell-control"'));
    const currentGraph = await inspectOpcClosure(saved.bytes, { roots: ["/"] });
    assert.deepEqual(currentGraph.relationships, graph.relationships);
    const reopened = await importPptx(saved.bytes, profile);
    assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); reopened.dispose();
    const merged = session.report.tableTextRuns.filter(run => run.columnIndex === 2 && run.rowIndex === 1);
    assert.equal(merged.length, 1); assert.equal(merged[0].cellIndex, 0);
    if (previousSize) assert.equal(saved.bytes.length, previousSize);
    previousSize = saved.bytes.length; input = saved.bytes; session.dispose();
  }
});

test("v3 table/style mixtures block atomically and prior owner profiles remain compatible", async () => {
  const input = await source(), session = await importPptx(input, profile);
  edit(session, 1);
  const slide = session.document.slides[0], original = slide.elements.find(e => e.type === "table"), index = slide.elements.indexOf(original);
  const copy = structuredClone(original); copy.columns[0] += 10;
  slide.removeElement(original.id); slide.insertElement(index, copy);
  assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  slide.removeElement(original.id); slide.insertElement(index, original); await save(session); session.dispose();
  for (const editSaveProfile of ["text-runs-v1", "text-runs-v2"]) {
    const prior = await importPptx(input, { projection: "content", editSaveProfile });
    assert.equal(prior.report.tableTextRuns, undefined); edit(prior, 2);
    assert.equal((await prior.prepareSave({ mode: "edit" })).status, "blocked"); prior.dispose();
  }
});
