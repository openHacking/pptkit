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
const fixture = strict => tableBytes(group(table({
  rows: [
    tableRow([cell({ text: "Anchor", attributes: 'gridSpan="2"', properties: '<a:tcPr marL="12700"><!--retain--></a:tcPr>' }), cell({ body: "", attributes: 'hMerge="1"' })]),
    tableRow([cell({ text: "Bottom" }), cell({ text: "Untouched" })], 30),
  ],
})), strict);

async function setup(t, strict) {
  const dir = await mkdtemp(join(tmpdir(), "pptkit-table-cli-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const bytes = fixture(strict);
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
