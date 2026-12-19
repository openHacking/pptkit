import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { runCliAsync } from "../dist/index.js";
import { importPptx, compareOpcPackages } from "@pptkit/pptx-parser";
import { table, cell, tableRow, tableBytes, uniformMerge, adjacentTable, compactAdjacent } from "../../pptx-parser/test/table-fixture.mjs";
import { group } from "../../pptx-parser/test/content-fixture.mjs";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";

const cli = fileURLToPath(new URL("../dist/cli.js", import.meta.url));
const inspectionOptions = ["--projection", "content", "--edit-save-profile", "text-runs-v3", "--table-values", "--text-values"];
const fixture = (strict, styled) => tableBytes(group(table({
  rows: [
    tableRow([cell({ text: "Anchor", attributes: 'gridSpan="2"', properties: styled
      ? `<a:tcPr marL="12700" anchor="t" vert="horz"><!--retain--><a:solidFill><a:srgbClr val="AABBCC"><a:alpha val="${strict ? "50%" : "50000"}"/></a:srgbClr></a:solidFill></a:tcPr>`
      : '<a:tcPr marL="12700"><!--retain--></a:tcPr>' }), cell({ body: "", attributes: 'hMerge="1"' })]),
    tableRow([cell({ text: "Bottom" }), cell({ text: "Untouched" })], 30),
  ],
})), strict);

const setup = (t, strict, styled = false) => setupSource(t, fixture(strict, styled));
async function setupSource(t, bytes) {
  const dir = await mkdtemp(join(tmpdir(), "pptkit-table-cli-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  await writeFile(join(dir, "source.pptx"), bytes);
  return { dir, bytes, run: (args, extra) => runCliAsync([...args, "--json"], { cwd: dir, ...extra }) };
}
const readResult = (result, code) => {
  assert.equal(result.exitCode, code, result.output);
  return JSON.parse(result.output);
};

function targetEdits(candidates) {
  const find = (kind, axis, index) => candidates.targets.find(({ field }) => field.kind === kind && field.axis === axis && field.index === index);
  return [
    { ...find("margin"), replacementEmu: 38101 },
    { ...find("size", "width", 1), field: { index: 1, axis: "width", kind: "size" }, replacementEmu: 889000 },
    { ...find("size", "width"), replacementEmu: 1397000 },
    { ...find("size", "height", 0), replacementEmu: 317500 },
    { ...find("size", "height"), replacementEmu: 698500 },
  ];
}

test("CLI inspects, previews and publishes mixed table and text edits in both dialects", async t => {
  for (const strict of [false, true]) {
    const { dir, bytes, run } = await setup(t, strict);
    const observed = readResult(await run(["inspect", "source.pptx", ...inspectionOptions]), 0);
    const { version, sourceSha256, targets } = observed.tableEditCandidates;
    assert.equal(version, "pptkit-table-edits-v1");
    assert.equal(targets.length, 7);
    assert.equal(observed.report.tableScalarSources.length, 7);
    assert.ok(observed.report.tableScalarSources.every(entry => entry.source.part === "/deck/z.xml"));
    const edits = targetEdits(observed.tableEditCandidates);
    const text = observed.textEditCandidates.targets.find(target => target.expected === "Anchor");
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
    await writeFile(join(dir, "text.json"), JSON.stringify({ version: observed.textEditCandidates.version, sourceSha256, edits: [{ ...text, replacement: "Edited" }] }));
    const args = ["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json", "--text-edits", "text.json"];
    const dry = readResult(await run([...args, "--dry-run"]), 0);
    assert.equal(dry.status, "ready");
    assert.equal(dry.report.changes.length, 6);
    assert.deepEqual(dry.report.losses, []);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    const published = JSON.parse(execFileSync(process.execPath, [cli, ...args, "--json"], { cwd: dir, encoding: "utf8" }));
    assert.equal(published.report.assurance, "scoped-preservation");
    assert.deepEqual(published.report.changes, dry.report.changes);
    const output = await readFile(join(dir, "out.pptx"));
    const xml = readGeneratedZip(bytes).get("deck/z.xml").toString();
    const result = readGeneratedZip(output).get("deck/z.xml").toString();
    assert.equal(result, xml.replace('marL="12700"', 'marL="38101"')
      .replace('<a:gridCol w="762000"/>', '<a:gridCol w="889000"/>').replace('<a:tr h="254000">', '<a:tr h="317500">')
      .replace('<a:ext cx="1270000" cy="635000"/></p:xfrm>', '<a:ext cx="1397000" cy="698500"/></p:xfrm>').replace(">Anchor</a:t>", ">Edited</a:t>"));
    assert.deepEqual((await compareOpcPackages(bytes, output)).differences.map(difference => difference.part), ["/deck/z.xml"]);
    const reopened = await importPptx(output, { projection: "content" });
    try {
      const table = reopened.document.slides[0].elements[0].children[0];
      assert.deepEqual([table.box.width, table.box.height], [110, 55]);
      assert.equal(table.rows[0].cells[0].colSpan, 2);
    } finally { reopened.dispose(); }
    assert.deepEqual(await readFile(join(dir, "source.pptx")), Buffer.from(bytes));
    assert.equal((await run(args)).exitCode, 3);
    assert.deepEqual(await readFile(join(dir, "out.pptx")), output);
  }
});

const v2Inspection = inspectionOptions.map(option => option === "--table-values" ? "--table-values-v2" : option);
test("v2 extends v1 discovery and publishes all direct style, size and text changes in one transaction", async t => {
  for (const strict of [false, true]) {
    const { dir, bytes, run } = await setup(t, strict, true);
    const legacy = readResult(await run(["inspect", "source.pptx", ...inspectionOptions]), 0);
    assert.equal(legacy.tableEditCandidates.version, "pptkit-table-edits-v1");
    assert.equal(legacy.report.tableCellTextLayoutSources, undefined);
    assert.equal(legacy.report.tableCellFillSources, undefined);
    const observed = readResult(await run(["inspect", "source.pptx", ...v2Inspection]), 0);
    const { version, sourceSha256, targets } = observed.tableEditCandidates;
    assert.equal(version, "pptkit-table-edits-v2");
    assert.deepEqual(targets.slice(0, legacy.tableEditCandidates.targets.length), legacy.tableEditCandidates.targets);
    const styleTargets = targets.slice(legacy.tableEditCandidates.targets.length);
    assert.deepEqual(styleTargets.map(({ field, expected }) => [field.kind, field.property, expected]), [
      ["text-layout", "verticalAlign", "top"], ["text-layout", "textDirection", "horizontal"],
      ["fill", "color", "AABBCC"], ["fill", "opacity", 0.5],
    ]);
    assert.ok([...observed.report.tableCellTextLayoutSources, ...observed.report.tableCellFillSources].every(entry => entry.source.part === "/deck/z.xml"));
    const edits = [...targetEdits(observed.tableEditCandidates), ...styleTargets.map((target, i) =>
      ({ ...target, field: { ...target.field }, replacement: ["bottom", "rotate270", "1166DD", 0.35][i] }))];
    const text = observed.textEditCandidates.targets.find(target => target.expected === "Anchor");
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
    await writeFile(join(dir, "text.json"), JSON.stringify({ version: observed.textEditCandidates.version, sourceSha256, edits: [{ ...text, replacement: "Edited" }] }));
    const args = ["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json", "--text-edits", "text.json"];
    const dry = readResult(await run([...args, "--dry-run"]), 0);
    assert.equal(dry.status, "ready");
    assert.equal(dry.report.changes.length, 10);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    const published = JSON.parse(execFileSync(process.execPath, [cli, ...args, "--json"], { cwd: dir, encoding: "utf8" }));
    assert.deepEqual(published.report.changes, dry.report.changes);
    const output = await readFile(join(dir, "out.pptx"));
    const xml = readGeneratedZip(bytes).get("deck/z.xml").toString();
    assert.equal(readGeneratedZip(output).get("deck/z.xml").toString(), xml
      .replace('marL="12700" anchor="t" vert="horz"', 'marL="38101" anchor="b" vert="vert270"')
      .replace('val="AABBCC"', 'val="1166DD"').replace(strict ? 'val="50%"' : 'val="50000"', strict ? 'val="35%"' : 'val="35000"')
      .replace('<a:gridCol w="762000"/>', '<a:gridCol w="889000"/>').replace('<a:tr h="254000">', '<a:tr h="317500">')
      .replace('<a:ext cx="1270000" cy="635000"/></p:xfrm>', '<a:ext cx="1397000" cy="698500"/></p:xfrm>').replace(">Anchor</a:t>", ">Edited</a:t>"));
    assert.deepEqual((await compareOpcPackages(bytes, output)).differences.map(difference => difference.part), ["/deck/z.xml"]);
    const reopened = readResult(await run(["inspect", "out.pptx", ...v2Inspection]), 0);
    assert.deepEqual(reopened.tableEditCandidates.targets.slice(-4).map(target => target.expected), ["bottom", "rotate270", "1166DD", 0.35]);
    assert.equal((await run(args)).exitCode, 3);
    assert.deepEqual(await readFile(join(dir, "out.pptx")), output);
  }
});

test("v2 rejects downgraded, stale, mistyped or inexact style changes before publication", async t => {
  const { dir, run } = await setup(t, false, true);
  const { tableEditCandidates: { version, sourceSha256, targets } } = readResult(await run(["inspect", "source.pptx", ...v2Inspection]), 0);
  const [alignment, direction, color, opacity] = targets.slice(-4);
  const good = { ...color, replacement: "ABCDEF" };
  const args = ["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json"];
  for (const [overrides, code] of [
    [{ version: "pptkit-table-edits-v1", edits: [good] }, "table-edits-invalid"],
    [{ edits: [{ ...good, expected: "123456" }] }, "table-edits-baseline-mismatch"],
    [{ edits: [{ ...good, replacementEmu: 1 }] }, "table-edits-invalid"],
    [{ edits: [good, { ...good, field: { property: "color", cellIndex: 0, rowIndex: 0, kind: "fill" } }] }, "table-edits-invalid"],
    [{ edits: [{ ...good, field: { ...good.field, cellIndex: 1 } }] }, "table-edits-target-unbound"],
    [{ edits: [good, { ...alignment, replacement: "rotate90" }] }, "table-edits-invalid"],
    [{ edits: [{ ...direction, replacement: "middle" }] }, "table-edits-invalid"],
    [{ edits: [{ ...good, replacement: "#2233AA" }] }, "table-edits-invalid"],
    [{ edits: [{ ...opacity, replacement: "0.5" }] }, "table-edits-invalid"],
    [{ edits: [good, { ...opacity, replacement: 0.123456 }] }, "save-edit-unsupported"],
  ]) {
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, ...overrides }));
    assert.equal(readResult(await run(args), 3).error.code, code);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  }
  assert.equal((await run(["inspect", "source.pptx", ...v2Inspection, "--table-values"])).exitCode, 2);
  assert.equal((await run(["inspect", "source.pptx", "--table-values-v2"])).exitCode, 2);
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [good] }));
  assert.equal(readResult(await run(args), 0).report.status, "committed");
});

test("v2 discovers and preserves a PowerPoint cell's exact stored opacity", async t => {
  const { dir, run } = await setup(t, false);
  const native = await readFile(new URL("../../../tests/fixtures/table-cell-fill-powerpoint-edit.pptx", import.meta.url));
  await writeFile(join(dir, "source.pptx"), native);
  const { tableEditCandidates: { version, sourceSha256, targets } } = readResult(await run(["inspect", "source.pptx", ...v2Inspection]), 0);
  const opacity = targets.find(item => item.field.kind === "fill" && item.field.property === "opacity" && item.field.cellIndex === 0);
  assert.equal(opacity.expected, 0.45098);
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [{ ...opacity, replacement: 0.6 }] }));
  const published = readResult(await run(["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json"]), 0);
  assert.deepEqual(published.report.changes.map(change => change.tableCellFill), [
    { property: "opacity", before: 0.45098, after: 0.6 },
  ]);
  const output = await readFile(join(dir, "out.pptx"));
  assert.deepEqual((await compareOpcPackages(native, output)).differences.map(difference => difference.part), ["/ppt/slides/slide1.xml"]);
  assert.equal(readGeneratedZip(output).get("ppt/slides/slide1.xml").toString(),
    readGeneratedZip(native).get("ppt/slides/slide1.xml").toString().replace('val="45098"', 'val="60000"'));
});

test("CLI table edits reject stale, duplicate, unbound and inconsistent changes before file publication", async t => {
  const { dir, run } = await setup(t, false);
  const { tableEditCandidates: candidates } = readResult(await run(["inspect", "source.pptx", ...inspectionOptions]), 0);
  const edits = targetEdits(candidates), [margin, column] = edits;
  const { version, sourceSha256 } = candidates;
  const args = ["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json"];
  for (const [overrides, expected] of [
    [{ sourceSha256: "0".repeat(64) }, "table-edits-source-mismatch"],
    [{ edits: [{ ...margin, expectedEmu: 12 }] }, "table-edits-baseline-mismatch"],
    [{ edits: [margin, margin] }, "table-edits-invalid"],
    [{ edits: [{ ...margin, field: { ...margin.field, cellIndex: 1 } }] }, "table-edits-target-unbound"],
    [{ edits: [{ ...margin, replacementEmu: 1.5 }] }, "table-edits-invalid"],
    [{ edits: [column] }, "save-edit-unsupported"],
  ]) {
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits, ...overrides }));
    assert.equal(readResult(await run(args), 3).error.code, expected);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  }
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
  const badMode = ["save", "source.pptx", "out.pptx", "--mode", "no-op", "--table-edits", "table.json"];
  assert.equal((await run(badMode)).exitCode, 2);
  assert.equal((await run(["inspect", "source.pptx", "--table-values"])).exitCode, 2);
  await writeFile(join(dir, "legacy.json"), JSON.stringify({ version: "pptkit-text-edits-v1", sourceSha256, edits: [{}] }));
  assert.equal(readResult(await run([...args, "--text-edits", "legacy.json"]), 3).error.code, "table-edits-incompatible");
  assert.equal((await run([...args, "--dry-run", "--max-output-bytes", "512"])).exitCode, 4);
  assert.equal((await run(args, { signal: AbortSignal.abort() })).exitCode, 130);
  await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  assert.equal(readResult(await run(args), 0).report.status, "committed");
});

const v3Inspection = inspectionOptions.map(option => option === "--table-values" ? "--table-values-v3" : option);
function borderDeck(strict, uniform, { right = "012700", bottom = "25400", anchor = "t", margin = 12700, text = "Merged" } = {}) {
  const line = (name, width) => `<a:ln${name} w='${width}'><!--keep--><a:solidFill><a:srgbClr val="246BCD"/></a:solidFill></a:ln${name}>`;
  const other = uniform ? right : "38100";
  return tableBytes(group(table({ rows: [
    tableRow([
      cell({ text, attributes: 'gridSpan="2"', properties: `<a:tcPr marL="${margin}" anchor="${anchor}">${line("L", other)}${line("R", right)}${line("T", other)}${line("B", right)}</a:tcPr>` }),
      cell({ body: "", attributes: 'hMerge="1"', properties: `<a:tcPr>${line("L", "7777")}${line("R", right)}${line("T", other)}${line("B", right)}</a:tcPr>` }),
    ]),
    tableRow([cell({ text: "Below", properties: `<a:tcPr>${line("B", bottom)}</a:tcPr>` }), cell({ text: "Control" })], 30),
  ] })), strict);
}
const borderArgs = ["save", "source.pptx", "out.pptx", "--mode", "edit", "--table-edits", "table.json"];

test("v3 groups border sources into logical widths and publishes mixed edits in both dialects", async t => {
  for (const strict of [false, true]) for (const uniform of [true, false]) {
    const { dir, bytes: input, run } = await setupSource(t, borderDeck(strict, uniform));
    const legacy = readResult(await run(["inspect", "source.pptx", ...v2Inspection]), 0);
    assert.equal(legacy.report.tableCellBorderWidthSources, undefined);
    const observed = readResult(await run(["inspect", "source.pptx", ...v3Inspection]), 0);
    const { version, sourceSha256, targets } = observed.tableEditCandidates;
    assert.equal(version, "pptkit-table-edits-v3");
    assert.deepEqual(targets.slice(0, legacy.tableEditCandidates.targets.length), legacy.tableEditCandidates.targets);
    const widths = targets.filter(target => target.field.kind === "border-width");
    assert.equal(observed.report.tableCellBorderWidthSources.length, 8);
    assert.deepEqual(widths.map(({ field, expectedEmu }) => [field.rowIndex, field.side, expectedEmu]),
      [...(uniform ? [[0, "all", 12700]] : [[0, "left", 38100], [0, "right", 12700], [0, "top", 38100], [0, "bottom", 12700]]), [1, "bottom", 25400]]);
    const edits = [
      ...widths.filter(({ field }) => ["all", "right", "bottom"].includes(field.side)).map(target =>
        ({ ...target, replacementEmu: target.field.rowIndex ? 0 : 19051 })),
      { ...targets.find(target => target.field.kind === "margin"), replacementEmu: 38100 },
      { ...targets.find(target => target.field.property === "verticalAlign"), replacement: "bottom" },
    ];
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
    const text = observed.textEditCandidates.targets.find(item => item.expected === "Merged");
    await writeFile(join(dir, "text.json"), JSON.stringify({ version: observed.textEditCandidates.version, sourceSha256, edits: [{ ...text, replacement: "Edited" }] }));
    const args = [...borderArgs, "--text-edits", "text.json"];
    const dry = readResult(await run([...args, "--dry-run"]), 0);
    assert.equal(dry.status, "ready");
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    const published = JSON.parse(execFileSync(process.execPath, [cli, ...args, "--json"], { cwd: dir, encoding: "utf8" }));
    assert.deepEqual(published.report.changes, dry.report.changes);
    assert.equal(published.report.changes.length, edits.length + 1);
    const output = await readFile(join(dir, "out.pptx"));
    const expected = borderDeck(strict, uniform, { right: "19051", bottom: "0", anchor: "b", margin: 38100, text: "Edited" });
    assert.deepEqual(readGeneratedZip(output).get("deck/z.xml"), readGeneratedZip(expected).get("deck/z.xml"));
    assert.deepEqual((await compareOpcPackages(input, output)).differences.map(change => change.part), ["/deck/z.xml"]);
    const reopened = readResult(await run(["inspect", "out.pptx", ...v3Inspection]), 0);
    assert.deepEqual(reopened.tableEditCandidates.targets.filter(item => item.field.kind === "border-width").map(item => item.expectedEmu),
      uniform ? [19051, 0] : [38100, 19051, 38100, 19051, 0]);
    assert.equal((await run(args)).exitCode, 3);
    assert.deepEqual(await readFile(join(dir, "out.pptx")), output);
  }
});

test("v3 rejects physical segment addressing, stale, duplicate and unavailable border targets atomically", async t => {
  const { dir, bytes: input, run } = await setupSource(t, borderDeck(false, true));
  const { tableEditCandidates: { version, sourceSha256, targets } } = readResult(await run(["inspect", "source.pptx", ...v3Inspection]), 0);
  const [all, single] = targets.slice(-2);
  const good = { ...all, replacementEmu: 20116800 }, other = { ...single, replacementEmu: 0 };
  const invalid = "table-edits-invalid", unbound = "table-edits-target-unbound";
  for (const [edits, code, manifest = version] of [
    [[good], invalid, "pptkit-table-edits-v1"], [[good], invalid, "pptkit-table-edits-v2"],
    [[other, { ...good, expectedEmu: 1 }], "table-edits-baseline-mismatch"],
    [[other, { ...good, field: { ...good.field, segmentIndex: 0 } }], invalid],
    [[other, { ...good, field: { ...good.field, mergedAnchor: true } }], invalid],
    [[other, { ...good, field: { ...good.field, side: "left" } }], unbound],
    [[good, { ...other, field: { ...other.field, side: "all" } }], unbound],
    [[good, { ...good, field: { cellIndex: 0, side: "all", kind: "border-width", rowIndex: 0 } }], invalid],
    ...[-1, 0.5, 20116801, "12700"].map(replacementEmu => [[other, { ...good, replacementEmu }], invalid]),
  ]) {
    await writeFile(join(dir, "table.json"), JSON.stringify({ version: manifest, sourceSha256, edits }));
    assert.equal(readResult(await run(borderArgs), 3).error.code, code);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  }
  for (const flag of ["--table-values", "--table-values-v2", "--capabilities"]) {
    assert.equal((await run(["inspect", "source.pptx", ...v3Inspection, flag])).exitCode, 2);
  }
  assert.equal((await run(["inspect", "source.pptx", "--table-values-v3"])).exitCode, 2);
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [good] }));
  assert.equal(readResult(await run(borderArgs), 0).report.status, "committed");
  assert.deepEqual(await readFile(join(dir, "source.pptx")), input);
});

test("v3 refuses a merged edge collapse before publishing other changes and permits a corrected retry", async t => {
  const { dir, run } = await setupSource(t, borderDeck(false, false));
  const { tableEditCandidates: { version, sourceSha256, targets } } = readResult(await run(["inspect", "source.pptx", ...v3Inspection]), 0);
  const write = async width => {
    const edits = targets.filter(({ field }) => field.kind === "border-width" && ["right", "bottom"].includes(field.side))
      .map(target => ({ ...target, replacementEmu: target.field.rowIndex ? 0 : width }));
    assert.equal(edits.length, 3);
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
  };
  await write(38100);
  const dry = readResult(await run([...borderArgs, "--dry-run"]), 1);
  assert.equal(dry.status, "blocked");
  assert.equal(dry.report.diagnostics[0].code, "save-edit-unsupported");
  await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  assert.equal(readResult(await run(borderArgs), 3).error.code, "save-edit-unsupported");
  await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  await write(25400);
  assert.equal(readResult(await run(borderArgs), 0).report.status, "committed");
});

test("PowerPoint round-join edits rebind across three CLI saves while a conflicting merged bottom remains unavailable", async t => {
  const native = await readFile(new URL("../../../tests/fixtures/table-border-powerpoint-edit.pptx", import.meta.url));
  const { dir, run } = await setupSource(t, native);
  let name = "source.pptx", bytes = native, left = 28575, right = 76200;
  for (const [nextLeft, nextRight] of [[38100, 25400], [12700, 50800], [28575, 76200]]) {
    const { tableEditCandidates: { version, sourceSha256, targets } } = readResult(await run(["inspect", name, ...v3Inspection]), 0);
    const target = (id, side) => targets.find(item => item.slideId === `source-slide-${id}` && item.field.kind === "border-width" &&
      item.field.rowIndex === 0 && item.field.cellIndex === 0 && item.field.side === side);
    const direct = target(256, "left"), merged = target(258, "right");
    assert.equal(direct.expectedEmu, left);
    assert.equal(merged.expectedEmu, right);
    assert.equal(target(257, "bottom"), undefined);
    assert.equal(targets.some(item => item.slideId === "source-slide-257" && item.field.kind === "border-width" &&
      item.field.rowIndex === 2 && item.field.cellIndex < 2 && item.field.side === "top"), false);
    const edits = [{ ...direct, replacementEmu: nextLeft }, { ...merged, replacementEmu: nextRight }];
    const output = `round-${nextLeft}.pptx`, args = ["save", name, output, ...borderArgs.slice(3)];
    if (name === "source.pptx") {
      assert.equal(sourceSha256, "ec6ec8547c0a18671b23803c5a3ca11d3aa4a9492abcc6f9eb55df2779797ab4");
      const top = target(257, "top");
      const conflict = { ...top, field: { ...top.field, side: "bottom" }, expectedEmu: 57150, replacementEmu: 38100 };
      await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [...edits, conflict] }));
      assert.equal(readResult(await run(args), 3).error.code, "table-edits-target-unbound");
      await assert.rejects(readFile(join(dir, output)), { code: "ENOENT" });
    }
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
    const dry = readResult(await run([...args, "--dry-run"]), 0);
    assert.deepEqual(readResult(await run(args), 0).report.changes, dry.report.changes);
    const saved = await readFile(join(dir, output)), before = readGeneratedZip(bytes), after = readGeneratedZip(saved);
    assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
    for (const [part, payload] of before) {
      if (part === "ppt/slides/slide1.xml") {
        assert.equal(after.get(part).toString(), payload.toString().replace(`<a:lnL w="${left}" cap="flat"`, `<a:lnL w="${nextLeft}" cap="flat"`));
      } else if (part === "ppt/slides/slide3.xml") {
        const match = `<a:lnR w="${right}"`;
        assert.equal(payload.toString().split(match).length, 5);
        assert.equal(after.get(part).toString(), payload.toString().replaceAll(match, `<a:lnR w="${nextRight}"`));
      } else assert.deepEqual(after.get(part), payload, part);
    }
    name = output; bytes = saved; left = nextLeft; right = nextRight;
  }
  assert.deepEqual((await compareOpcPackages(native, bytes)).differences, []);
});

const v4Inspection = inspectionOptions.map(option => option === "--table-values" ? "--table-values-v4" : option);
const sharedTargets = candidates => candidates.targets.filter(t => t.field.kind === "shared-border-width");

test("v4 edits one shared PowerPoint edge across three rounds without exposing or changing other owners", async t => {
  for (const [fixture, side, initial, stale, segments, facing] of [
    ["right", "right", 28575, [76200, 76200], [1, 4], [2, 5]],
    ["segmented", "right", 38100, [50800, 63500], [1, 4], [2, 5]],
    ["edit", "bottom", 57150, [63500, 63500], [3, 4], [6, 7]],
  ]) {
    const source = await readFile(new URL(`../../../tests/fixtures/table-border-powerpoint-${fixture}.pptx`, import.meta.url));
    const { dir, run } = await setupSource(t, source);
    let name = "source.pptx", bytes = source, width = initial, perimeter = stale;
    for (const replacementEmu of [side === "right" ? 57150 : 38100, 25401, initial]) {
      const observed = readResult(await run(["inspect", name, ...v4Inspection]), 0);
      const { version, sourceSha256, targets } = observed.tableEditCandidates;
      assert.equal(version, "pptkit-table-edits-v4");
      if (fixture === "right" && name === "source.pptx") assert.equal(sourceSha256, "4704708a5790a3479d8f89d66acd24324238637675b6d26dbaada41e8629e531");
      if (fixture === "segmented" && name === "source.pptx") assert.equal(sourceSha256, "f79901a573171274bdefd4dd1b82b95b38c32afbe651150a6090debb45e2acf8");
      const matches = sharedTargets(observed.tableEditCandidates).filter(item => item.field.side === side);
      assert.deepEqual(matches, [{ slideId: "source-slide-257", elementId: "source-slide-257-object-2",
        field: { kind: "shared-border-width", rowIndex: 0, cellIndex: 0, side }, expectedEmu: width }]);
      const owners = observed.report.tableCellBorderWidthSources.filter(t => t.field.sharedEdge?.side === side);
      assert.deepEqual(owners.map(t => t.expectedEmu), [...perimeter, width, width, width]);
      for (const { field, elementId } of owners) assert.ok(!targets.some(t => t.elementId === elementId && t.field.kind === "border-width" &&
        t.field.rowIndex === field.rowIndex && t.field.cellIndex === field.cellIndex && t.field.side === field.side));
      const output = `round-${replacementEmu}.pptx`, args = ["save", name, output, ...borderArgs.slice(3)];
      await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [{ ...matches[0], replacementEmu }] }));
      const dry = readResult(await run([...args, "--dry-run"]), 0);
      assert.equal(dry.report.changes.length, 3);
      await assert.rejects(readFile(join(dir, output)), { code: "ENOENT" });
      assert.deepEqual(readResult(await run(args), 0).report.changes, dry.report.changes);
      const saved = await readFile(join(dir, output)), before = readGeneratedZip(bytes), after = readGeneratedZip(saved);
      assert.deepEqual([...after.keys()].sort(), [...before.keys()].sort());
      for (const [part, payload] of before) {
        if (part !== "ppt/slides/slide2.xml") { assert.deepEqual(after.get(part), payload, part); continue; }
        let slot = -1, count = 0;
        const expected = payload.toString().replace(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g, xml => {
          slot++;
          if (slot !== 0 && !segments.includes(slot) && !facing.includes(slot)) return xml;
          const edge = side === "right" ? (facing.includes(slot) ? "L" : "R") : (facing.includes(slot) ? "T" : "B");
          const token = `<a:ln${edge} w="${perimeter[segments.indexOf(slot)] ?? width}"`;
          assert.ok(xml.includes(token));
          count++;
          return xml.replace(token, `<a:ln${edge} w="${replacementEmu}"`);
        });
        assert.equal(count, 5);
        assert.equal(after.get(part).toString(), expected);
      }
      name = output; bytes = saved; width = replacementEmu; perimeter = segments.map(() => width);
    }
    assert.deepEqual(await readFile(join(dir, "source.pptx")), source);
  }
});

test("v4 rejects partial owner aliases, stale segment baselines and group injection before publishing mixed changes", async t => {
  const { dir, run } = await setupSource(t, await readFile(new URL("../../../tests/fixtures/table-border-powerpoint-right.pptx", import.meta.url)));
  const observed = readResult(await run(["inspect", "source.pptx", ...v4Inspection]), 0);
  const { version, sourceSha256, targets } = observed.tableEditCandidates;
  const right = sharedTargets(observed.tableEditCandidates).find(t => t.field.side === "right");
  const good = { ...right, replacementEmu: 38100 };
  const ordinary = { ...targets.find(t => t.field.kind === "border-width" && t.slideId === "source-slide-256"), replacementEmu: 25401 };
  const invalid = "table-edits-invalid", unbound = "table-edits-target-unbound";
  for (const [edit, code, manifest = version] of [
    [good, invalid, "pptkit-table-edits-v3"],
    [{ ...good, expectedEmu: 76200 }, "table-edits-baseline-mismatch"],
    ...[0, -1, 1.5, 20116801, "38100"].map(replacementEmu => [{ ...good, replacementEmu }, invalid]),
    ...[{ side: "all" }, { side: "left" }, { span: 2 }, { segmentIndex: 0 }, { members: [] }].map(extra =>
      [{ ...good, field: { ...good.field, ...extra } }, invalid]),
    [{ ...good, field: { ...good.field, kind: "border-width" } }, unbound],
    [{ ...good, field: { kind: "border-width", rowIndex: 1, cellIndex: 0, side: "left" } }, unbound],
    [{ ...good, field: { ...good.field, rowIndex: 1 } }, unbound],
  ]) {
    await writeFile(join(dir, "table.json"), JSON.stringify({ version: manifest, sourceSha256, edits: [ordinary, edit] }));
    assert.equal(readResult(await run(borderArgs), 3).error.code, code);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  }
  for (const flag of ["--table-values", "--table-values-v2", "--table-values-v3", "--capabilities"]) {
    assert.equal((await run(["inspect", "source.pptx", ...v4Inspection, flag])).exitCode, 2);
  }
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [good, good] }));
  assert.equal(readResult(await run(borderArgs), 3).error.code, invalid);
  const bottom = sharedTargets(observed.tableEditCandidates).find(t => t.field.side === "bottom");
  await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [good, { ...bottom, replacementEmu: 12700 }, ordinary] }));
  const text = observed.textEditCandidates.targets.find(t => t.expected === "Merged anchor");
  await writeFile(join(dir, "text.json"), JSON.stringify({ version: observed.textEditCandidates.version, sourceSha256, edits: [{ ...text, replacement: "Edited" }] }));
  const result = readResult(await run([...borderArgs, "--text-edits", "text.json"]), 0);
  assert.equal(result.report.changes.length, 8);
  const reopened = readResult(await run(["inspect", "out.pptx", ...v4Inspection]), 0);
  assert.deepEqual(sharedTargets(reopened.tableEditCandidates).map(t => t.expectedEmu), [38100, 12700]);
  assert.ok(reopened.textEditCandidates.targets.some(t => t.expected === "Edited"));
});

test("v4 follows compact indices in grouped rectangular merges for Strict and Transitional tables", async t => {
  const slot = (attributes, side, width, text) => cell({ attributes, ...(text ? { text } : { body: "" }),
    properties: `<a:tcPr><a:ln${side} w="${width}"><a:solidFill><a:srgbClr val="AA2233"/></a:solidFill></a:ln${side}></a:tcPr>` });
  const deck = (strict, width, old = width) => tableBytes(group(table({ columns: [20, 20, 20, 40], rows: [
    tableRow([cell({ text: "A" }), slot('gridSpan="2" rowSpan="3"', "R", width, "Merged"), slot('hMerge="1"', "R", old), slot("", "L", width, "One")]),
    tableRow([cell({ text: "B" }), cell({ attributes: 'vMerge="1"', body: "" }), slot('hMerge="1" vMerge="1"', "R", old), slot("", "L", width, "Two")]),
    tableRow([cell({ text: "C" }), cell({ attributes: 'vMerge="1"', body: "" }), slot('hMerge="1" vMerge="1"', "R", old), slot("", "L", width, "Three")], 10),
  ] })), strict);
  for (const strict of [false, true]) {
    const { dir, run } = await setupSource(t, deck(strict, 12700, 50800));
    const { tableEditCandidates: candidates } = readResult(await run(["inspect", "source.pptx", ...v4Inspection]), 0);
    const { version, sourceSha256, targets } = candidates;
    assert.equal(targets.filter(t => t.field.kind === "border-width").length, 0);
    const shared = sharedTargets(candidates);
    assert.deepEqual(shared.map(t => t.field), [{ kind: "shared-border-width", rowIndex: 0, cellIndex: 1, side: "right" }]);
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits: [{ ...shared[0], replacementEmu: 19050 }] }));
    assert.equal(readResult(await run(borderArgs), 0).report.changes.length, 4);
    const saved = readGeneratedZip(await readFile(join(dir, "out.pptx")));
    assert.deepEqual(saved.get("deck/z.xml"), readGeneratedZip(deck(strict, 19050)).get("deck/z.xml"));
  }
});

const v5Inspection = inspectionOptions.map(option => option === "--table-values" ? "--table-values-v5" : option);
function groupedSegments(strict, a, b, first = "AA2233", last = "AA2233") {
  const slot = (attributes, side, width, text, rgb = first) => cell({ attributes, ...(text ? { text } : { body: "" }),
    properties: `<a:tcPr><a:ln${side} w="${width}"><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></a:ln${side}></a:tcPr>` });
  return tableBytes(group(table({ columns: [20, 20, 20, 40], rows: [
    tableRow([cell({ text: "A" }), slot('gridSpan="2" rowSpan="2"', "R", a, "Merged"), slot('hMerge="1"', "R", a), slot("", "L", a, "One")]),
    tableRow([cell({ text: "B" }), cell({ attributes: 'vMerge="1"', body: "" }), slot('hMerge="1" vMerge="1"', "R", b, undefined, last), slot("", "L", b, "Two", last)], 30),
  ] })), strict);
}

test("v5 edits separate segments on a grouped merge and rejects one-sided or stale writes", async t => {
  for (const strict of [false, true]) {
    const { dir, run } = await setupSource(t, groupedSegments(strict, 12700, 50800));
    const { version, sourceSha256, targets } = readResult(await run(["inspect", "source.pptx", ...v5Inspection]), 0).tableEditCandidates;
    assert.equal(version, "pptkit-table-edits-v5");
    const segments = targets.filter(t => t.field.kind === "segment-border-width");
    assert.deepEqual(segments.map(t => t.field), [0, 1].map(index => ({ kind: "segment-border-width", rowIndex: 0, cellIndex: 1, side: "right", index })));
    assert.deepEqual(segments.map(t => t.expectedEmu), [12700, 50800]);
    assert.ok(!targets.some(t => t.field.kind === "border-width"));
    const edits = segments.map((s, i) => ({ ...s, replacementEmu: [19050, 38100][i] }));
    const write = (edits, v = version) => writeFile(join(dir, "table.json"), JSON.stringify({ version: v, sourceSha256, edits }));
    const [first, last] = edits;
    for (const [bad, error, v] of [
      [last, "table-edits-invalid", "pptkit-table-edits-v4"],
      [first, "table-edits-invalid"],
      [{ ...last, replacementEmu: 0 }, "table-edits-invalid"],
      [{ ...last, expectedEmu: 1 }, "table-edits-baseline-mismatch"],
      [{ ...last, field: { ...last.field, index: -1 } }, "table-edits-invalid"],
      [{ ...last, field: { ...last.field, index: 2 } }, "table-edits-target-unbound"],
      [{ ...last, field: { kind: "border-width", rowIndex: 1, cellIndex: 1, side: "left" } }, "table-edits-target-unbound"],
    ]) {
      await write([first, bad], v);
      assert.equal(readResult(await run(borderArgs), 3).error.code, error);
      await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    }
    await write(edits);
    const dry = readResult(await run([...borderArgs, "--dry-run"]), 0);
    assert.equal(dry.report.changes.length, 2);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(borderArgs), 0).report.changes, dry.report.changes);
    const saved = readGeneratedZip(await readFile(join(dir, "out.pptx")));
    assert.deepEqual(saved.get("deck/z.xml"), readGeneratedZip(groupedSegments(strict, 19050, 38100)).get("deck/z.xml"));
    await write([{ ...last, replacementEmu: 12700 }]);
    const joinArgs = ["save", "source.pptx", "joined.pptx", ...borderArgs.slice(3)];
    const joinedDry = readResult(await run([...joinArgs, "--dry-run"]), 0);
    assert.equal(joinedDry.report.changes.length, 1);
    await assert.rejects(readFile(join(dir, "joined.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(joinArgs), 0).report.changes, joinedDry.report.changes);
    const joined = readGeneratedZip(await readFile(join(dir, "joined.pptx")));
    assert.deepEqual(joined.get("deck/z.xml"), readGeneratedZip(groupedSegments(strict, 12700, 12700)).get("deck/z.xml"));
    const rebound = readResult(await run(["inspect", "joined.pptx", ...v5Inspection]), 0).tableEditCandidates;
    assert.ok(!rebound.targets.some(t => t.field.kind === "segment-border-width"));
    const [shared] = sharedTargets(rebound);
    assert.deepEqual(shared.field, { kind: "shared-border-width", rowIndex: 0, cellIndex: 1, side: "right" });
    const next = ["save", "joined.pptx", "next.pptx", ...borderArgs.slice(3)];
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256: rebound.sourceSha256, edits: [{ ...first, replacementEmu: 25400 }] }));
    assert.equal(readResult(await run(next), 3).error.code, "table-edits-target-unbound");
    await assert.rejects(readFile(join(dir, "next.pptx")), { code: "ENOENT" });
    await writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256: rebound.sourceSha256, edits: [{ ...shared, replacementEmu: 25400 }] }));
    readResult(await run(next), 0);
    const updated = readGeneratedZip(await readFile(join(dir, "next.pptx")));
    assert.deepEqual(updated.get("deck/z.xml"), readGeneratedZip(groupedSegments(strict, 25400, 25400)).get("deck/z.xml"));
  }
});

test("v6 edits matched colors and widths atomically on grouped tables", async t => {
  const flags = v5Inspection.map(arg => arg === "--table-values-v5" ? "--table-values-v6" : arg);
  for (const strict of [false, true]) {
    const { dir, run } = await setupSource(t, groupedSegments(strict, 12700, 50800, "00aa55"));
    const { version, sourceSha256, targets } = readResult(await run(["inspect", "source.pptx", ...flags]), 0).tableEditCandidates;
    assert.equal(version, "pptkit-table-edits-v6");
    readResult(await run(["inspect", "source.pptx", ...flags, "--table-values-v5"]), 2);
    const colors = targets.filter(t => t.field.kind === "segment-border-color");
    assert.deepEqual(colors.map(t => t.field), [0, 1].map(index => ({ kind: "segment-border-color", rowIndex: 0, cellIndex: 1, side: "right", index })));
    assert.deepEqual(colors.map(t => t.expected), ["00AA55", "AA2233"]);
    const width = { ...targets.find(t => t.field.kind === "segment-border-width"), replacementEmu: 19050 };
    const color = { ...colors[0], replacement: "5588FF" };
    const write = (edits, v = version) => writeFile(join(dir, "table.json"), JSON.stringify({ version: v, sourceSha256, edits }));
    for (const [bad, error, v] of [
      [color, "table-edits-invalid", "pptkit-table-edits-v5"],
      [{ ...color, replacement: "#112233" }], [{ ...color, replacement: "abcdef" }],
      [{ ...color, replacementEmu: 12345 }], [{ ...color, field: { ...color.field, role: "anchor" } }],
      [{ ...color, field: { ...color.field, index: 2 } }, "table-edits-target-unbound"],
      [{ ...color, expected: "110022" }, "table-edits-baseline-mismatch"],
    ]) {
      await write([width, bad], v);
      assert.equal(readResult(await run(borderArgs), 3).error.code, error ?? "table-edits-invalid");
      await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    }
    await write([color, color]);
    assert.equal(readResult(await run(borderArgs), 3).error.code, "table-edits-invalid");
    await write([width, color]);
    const dry = readResult(await run([...borderArgs, "--dry-run"]), 0);
    assert.equal(dry.report.changes.length, 2);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(borderArgs), 0).report.changes, dry.report.changes);
    const saved = readGeneratedZip(await readFile(join(dir, "out.pptx")));
    assert.deepEqual(saved.get("deck/z.xml"), readGeneratedZip(groupedSegments(strict, 19050, 50800, "5588FF")).get("deck/z.xml"));
  }
});

test("v7 recolors a grouped edge after v6 joins its segments, preserving old manifest boundaries", async t => {
  const flags = v => v5Inspection.map(arg => arg === "--table-values-v5" ? "--table-values-v" + v : arg);
  for (const strict of [false, true]) {
    const { dir, run } = await setupSource(t, groupedSegments(strict, 12700, 12700, "885599"));
    const inspect = async (name, v) => readResult(await run(["inspect", name, ...flags(v)]), 0).tableEditCandidates;
    const write = ({ version, sourceSha256 }, ...edits) => writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256, edits }));
    const before = await inspect("source.pptx", 6);
    const segment = before.targets.find(t => t.field.kind === "segment-border-color");
    await write(before, { ...segment, replacement: "AA2233" });
    readResult(await run(borderArgs), 0);
    assert.ok(!(await inspect("out.pptx", 6)).targets.some(t => t.field.kind.endsWith("-color")));
    const next = await inspect("out.pptx", 7);
    assert.equal(next.version, "pptkit-table-edits-v7");
    const edges = next.targets.filter(t => t.field.kind === "edge-border-color");
    assert.equal(edges.length, 1);
    assert.deepEqual(edges[0].field, { kind: "edge-border-color", rowIndex: 0, cellIndex: 1, side: "right" });
    assert.equal(edges[0].expected, "AA2233");
    const color = { ...edges[0], replacement: "33FFBB" };
    const width = { ...next.targets.find(t => t.field.kind === "shared-border-width"), replacementEmu: 38100 };
    const args = ["save", "out.pptx", "final.pptx", ...borderArgs.slice(3)];
    for (const [bad, error, version = next.version] of [
      [color, "table-edits-invalid", before.version],
      [{ ...color, expected: "222222" }, "table-edits-baseline-mismatch"],
      [{ ...color, field: { ...color.field, index: 0 } }, "table-edits-invalid"],
      [{ ...color, field: { ...color.field, side: "left" } }, "table-edits-target-unbound"],
      [{ ...segment, replacement: "FFFF00" }, "table-edits-target-unbound"],
    ]) {
      await write({ ...next, version }, width, bad);
      assert.equal(readResult(await run(args), 3).error.code, error);
      await assert.rejects(readFile(join(dir, "final.pptx")), { code: "ENOENT" });
    }
    await write(next, width, color);
    const dry = readResult(await run([...args, "--dry-run"]), 0);
    assert.equal(dry.report.changes.length, 6);
    await assert.rejects(readFile(join(dir, "final.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(args), 0).report.changes, dry.report.changes);
    const actual = readGeneratedZip(await readFile(join(dir, "final.pptx")));
    assert.deepEqual(actual.get("deck/z.xml"), readGeneratedZip(groupedSegments(strict, 38100, 38100, "33FFBB", "33FFBB")).get("deck/z.xml"));
  }
});

test("v8 exposes one all-sides color for grouped uniform merges and rejects independent sides", async t => {
  const flags = version => v5Inspection.map(arg => arg === "--table-values-v5" ? "--table-values-v" + version : arg);
  for (const strict of [false, true]) {
    const { dir, run } = await setupSource(t, tableBytes(group(uniformMerge()), strict));
    const inspect = async (file, v) => readResult(await run(["inspect", file, ...flags(v)]), 0).tableEditCandidates;
    const edges = candidates => candidates.targets.filter(t => t.field.kind === "edge-border-color");
    const older = await inspect("source.pptx", 7);
    assert.deepEqual(edges(older), []);
    const current = await inspect("source.pptx", 8);
    assert.equal(current.version, "pptkit-table-edits-v8");
    assert.deepEqual(current.targets.filter(t => t.field.kind !== "edge-border-color"), older.targets);
    assert.equal(edges(current).length, 1);
    const target = edges(current)[0];
    assert.deepEqual(target.field, { kind: "edge-border-color", rowIndex: 0, cellIndex: 0, side: "all" });
    assert.equal(target.expected, "AABBCC");
    const valid = { ...target, replacement: "229966" };
    const write = (edits, version = current.version) => writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256: current.sourceSha256, edits }));
    for (const [edits, error, version] of [
      [[valid], "table-edits-invalid", older.version],
      [[valid, valid], "table-edits-invalid"],
      [[{ ...valid, expected: "123456" }], "table-edits-baseline-mismatch"],
      [[{ ...valid, replacement: "#112233" }], "table-edits-invalid"],
      [[valid, { ...valid, field: { ...target.field, side: "top" } }], "table-edits-target-unbound"],
      [[{ ...valid, field: { ...target.field, cellIndex: 1, side: "left" } }], "table-edits-target-unbound"],
    ]) {
      await write(edits, version);
      assert.equal(readResult(await run(borderArgs), 3).error.code, error);
      await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    }
    await write([valid]);
    const dry = readResult(await run([...borderArgs, "--dry-run"]), 0);
    assert.equal(dry.report.changes.length, 5);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(borderArgs), 0).report.changes, dry.report.changes);
    assert.deepEqual(edges(await inspect("out.pptx", 8)), [{ ...target, expected: valid.replacement }]);
    const actual = readGeneratedZip(await readFile(join(dir, "out.pptx")));
    assert.deepEqual(actual.get("deck/z.xml"), readGeneratedZip(tableBytes(group(uniformMerge("229966")), strict)).get("deck/z.xml"));
  }
});

test("v9 coordinates adjacent merges through one address per property", async t => {
  const flags = v => v5Inspection.map(arg => arg === "--table-values-v5" ? "--table-values-v" + v : arg);
  for (const vertical of [false, true]) {
    const strict = vertical;
    const { dir, run } = await setupSource(t, tableBytes(group(adjacentTable(vertical)), strict));
    const inspect = async (file, v) => readResult(await run(["inspect", file, ...flags(v)]), 0).tableEditCandidates;
    const shared = m => m.targets.filter(t => ["shared-border-width", "edge-border-color"].includes(t.field.kind));
    const older = await inspect("source.pptx", 8);
    assert.deepEqual(shared(older), []);
    const m = await inspect("source.pptx", 9);
    assert.equal(m.version, "pptkit-table-edits-v9");
    assert.equal(shared(m).length, 2);
    const width = { ...shared(m).find(t => t.expectedEmu === 25400), replacementEmu: 63500 };
    const color = { ...shared(m).find(t => t.expected === "AABBCC"), replacement: "BB1155" };
    for (const { field } of [width, color]) assert.deepEqual(field, {
      kind: field.kind, rowIndex: 0, cellIndex: 0, side: vertical ? "right" : "bottom",
    });
    const write = (edits, version = m.version) => writeFile(join(dir, "table.json"), JSON.stringify({ version, sourceSha256: m.sourceSha256, edits }));
    for (const [edits, error, version] of [
      [[width, color], "table-edits-target-unbound", older.version],
      [[width, color, color], "table-edits-invalid"],
      [[width, { ...color, expected: "123456" }], "table-edits-baseline-mismatch"],
      [[color, { ...width, field: { ...width.field, cellIndex: 1 } }], "table-edits-target-unbound"],
    ]) {
      await write(edits, version);
      assert.equal(readResult(await run(borderArgs), 3).error.code, error);
      await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    }
    await write([width, color]);
    const dry = readResult(await run([...borderArgs, "--dry-run"]), 0);
    assert.equal(dry.report.changes.length, 8);
    await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
    assert.deepEqual(readResult(await run(borderArgs), 0).report.changes, dry.report.changes);
    const actual = readGeneratedZip(await readFile(join(dir, "out.pptx")));
    assert.deepEqual(actual.get("deck/z.xml"), readGeneratedZip(tableBytes(group(adjacentTable(vertical, "63500", "BB1155")), strict)).get("deck/z.xml"));
    assert.deepEqual(shared(await inspect("out.pptx", 9)), shared(m).map(t =>
      t.expectedEmu ? { ...t, expectedEmu: 63500 } : { ...t, expected: "BB1155" }));
  }
});

test("v9 re-edits compacted native borders without painting disabled copies", async t => {
  const { dir, run } = await setupSource(t, tableBytes(group(compactAdjacent(false))));
  const flags = v5Inspection.map(arg => arg === "--table-values-v5" ? "--table-values-v9" : arg);
  const inspect = async file => readResult(await run(["inspect", file, ...flags]), 0).tableEditCandidates;
  const before = await inspect("source.pptx");
  const borders = m => m.targets.filter(t => t.field.kind.includes("border"));
  const edits = borders(before).map(t => t.expectedEmu ? { ...t, replacementEmu: 50800 } : { ...t, replacement: "2244CC" });
  assert.equal(edits.length, 2);
  const write = edits => writeFile(join(dir, "table.json"), JSON.stringify({ version: before.version, sourceSha256: before.sourceSha256, edits }));
  const width = edits.find(t => t.expectedEmu === 63500);
  await write([...edits, { ...width, field: { ...width.field, kind: "border-width" } }]);
  assert.equal(readResult(await run(borderArgs), 3).error.code, "table-edits-target-unbound");
  await assert.rejects(readFile(join(dir, "out.pptx")), { code: "ENOENT" });
  await write(edits);
  assert.equal(readResult(await run(borderArgs), 0).report.changes.length, 8);
  const output = readGeneratedZip(await readFile(join(dir, "out.pptx")));
  assert.deepEqual(output.get("deck/z.xml"), readGeneratedZip(tableBytes(group(compactAdjacent(false, 50800, "2244CC")))).get("deck/z.xml"));
  assert.deepEqual(borders(await inspect("out.pptx")).map(t => t.expected ?? t.expectedEmu), ["2244CC", 50800]);
});
