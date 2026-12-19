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

async function setup(t, strict, styled = false) {
  const dir = await mkdtemp(join(tmpdir(), "pptkit-table-cli-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const bytes = fixture(strict, styled);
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
