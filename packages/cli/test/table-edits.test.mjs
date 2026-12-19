import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { runCliAsync } from "../dist/index.js";
import { importPptx, compareOpcPackages } from "@pptkit/pptx-parser";
import { table, cell, tableRow, tableBytes } from "../../pptx-parser/test/table-fixture.mjs";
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
