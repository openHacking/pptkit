import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { runCliAsync } from "../dist/index.js";
import { inspectPptx, inspectPptxNotes } from "../../pptx-parser/dist/index.js";
import { rebuildDecimalProperty, rebuildFieldFixture, rebuildFixture, rebuildMediaFixture, rebuildSectionFixture, rebuildShapeEffectFixture, rebuildTableFixture } from "../../pptx-parser/test/rebuild-fixture.mjs";

const cli = fileURLToPath(new URL("../dist/cli.js", import.meta.url));

async function setup(t, bytes) {
  const cwd = await mkdtemp(path.join(tmpdir(), "pptkit-cli-rebuild-"));
  t.after(() => rm(cwd, { recursive: true, force: true }));
  const source = path.join(cwd, "source.pptx"), destination = path.join(cwd, "output.pptx");
  await writeFile(source, bytes);
  const args = ["save", "source.pptx", "output.pptx", "--mode", "rebuild"];
  const run = (...extra) => runCliAsync([...args, ...extra, "--json"], { cwd });
  return { cwd, source, destination, args, run };
}

function readReport(result, code) {
  assert.equal(result.exitCode, code, result.output);
  return JSON.parse(result.output);
}

test("CLI reviews and publishes a verified rebuild with exact approval across processes", async t => {
  const { source, candidate, effects, packWithEffects } = await rebuildShapeEffectFixture();
  const f = await setup(t, source);
  const reviewed = readReport(await f.run("--dry-run"), 0);
  assert.equal(reviewed.status, "ready");
  assert.equal(reviewed.report.mode, "rebuild");
  assert.equal(reviewed.report.assurance, "semantic-rebuild");
  assert.equal(reviewed.report.losses.length, 4);
  assert.ok(reviewed.report.losses.some(loss => loss.feature === "rebuild.shape-effect.glow" && loss.source?.path?.endsWith("/a:glow[1]")));
  assert.match(reviewed.approvalSha256, /^[a-f0-9]{64}$/);
  const human = await runCliAsync([...f.args, "--dry-run"], { cwd: f.cwd });
  assert.equal(human.exitCode, 0);
  assert.ok(human.output.includes(`--accept-rebuild ${reviewed.approvalSha256}`));
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
  assert.equal(readReport(await f.run(), 3).error.code, "rebuild-approval-required");
  assert.equal(readReport(await f.run("--accept-rebuild", "0".repeat(64)), 3).error.code, "rebuild-approval-mismatch");

  // Different source bytes still yield the same candidate and loss keys.
  await writeFile(f.source, packWithEffects(effects.replace("DC3E61", "DC3E62")));
  const changed = readReport(await f.run("--dry-run"), 0);
  assert.deepEqual(changed.report.losses.map(loss => loss.key), reviewed.report.losses.map(loss => loss.key));
  assert.notEqual(changed.approvalSha256, reviewed.approvalSha256);
  assert.equal(readReport(await f.run("--accept-rebuild", reviewed.approvalSha256), 3).error.code, "rebuild-approval-mismatch");
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
  assert.equal(readReport(await f.run("--accept-rebuild", changed.approvalSha256), 0).report.status, "committed");
  assert.deepEqual(await readFile(f.destination), Buffer.from(candidate));
  await rm(f.destination);

  await writeFile(f.source, source);
  await writeFile(f.destination, "existing");
  assert.equal(readReport(await f.run("--accept-rebuild", reviewed.approvalSha256), 3).error.code, "file-target-exists");
  assert.equal(await readFile(f.destination, "utf8"), "existing");
  await rm(f.destination);
  const published = JSON.parse(execFileSync(process.execPath, [cli, ...f.args, "--accept-rebuild", reviewed.approvalSha256, "--json"], { cwd: f.cwd, encoding: "utf8" }));
  assert.equal(published.report.status, "committed");
  assert.equal(published.approvalSha256, reviewed.approvalSha256);
  assert.deepEqual(published.report.losses.map(loss => loss.key), reviewed.report.losses.map(loss => loss.key));
  assert.deepEqual(await readFile(f.destination), Buffer.from(candidate));
  assert.deepEqual(await readFile(f.source), source);
  assert.deepEqual((await readdir(f.cwd)).sort(), ["output.pptx", "source.pptx"]);
  assert.equal((await inspectPptx(await readFile(f.destination))).slides.length, 1);
});

test("loss-free section rebuild needs no approval and preserves native identities", async t => {
  const { source, guids } = await rebuildSectionFixture();
  const f = await setup(t, source);
  const reviewed = readReport(await f.run("--dry-run"), 0);
  assert.deepEqual(reviewed.report.losses, []);
  assert.equal(reviewed.approvalSha256, undefined);
  assert.equal(readReport(await f.run("--accept-rebuild", "0".repeat(64)), 3).error.code, "rebuild-approval-mismatch");
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
  assert.equal(readReport(await f.run(), 0).report.status, "committed");
  const output = await readFile(f.destination);
  assert.deepEqual(output, Buffer.from(source));
  const reopened = await inspectPptx(output);
  assert.deepEqual(reopened.sectionList.sections.map(section => section.id), guids);
});

test("CLI rebuild preserves exact decimals and embedded WAVE and MP4 while listing omitted media hints", async t => {
  const { source, candidate } = await rebuildMediaFixture([rebuildDecimalProperty]);
  const f = await setup(t, source);
  const reviewed = readReport(await f.run("--dry-run"), 0);
  const hints = reviewed.report.losses.filter(loss => loss.feature === "rebuild.media.content-type-hint");
  assert.equal(hints.filter(loss => loss.source.path.includes("audioFile") && loss.source.path.endsWith("/@contentType")).length, 2);
  assert.equal(hints.filter(loss => loss.source.path.includes("videoFile") && loss.source.path.endsWith("/@contentType")).length, 2);
  assert.ok(reviewed.report.diagnostics.some(diagnostic => diagnostic.code === "rebuild-video-playback-unverified"));
  assert.equal(readReport(await f.run("--accept-rebuild", reviewed.approvalSha256), 0).report.status, "committed");
  assert.deepEqual(await readFile(f.destination), Buffer.from(candidate));
  const reopened = await inspectPptx(await readFile(f.destination));
  assert.equal(reopened.metadata.custom.properties[0].valueType, "decimal");
  assert.equal(reopened.metadata.custom.properties[0].value.value, rebuildDecimalProperty.value);
});

test("CLI publishes native text and notes fields alongside exact decimals without losses", async t => {
  const { source, fields, caches } = await rebuildFieldFixture([rebuildDecimalProperty]);
  const f = await setup(t, source);
  const preview = readReport(await f.run("--dry-run"), 0);
  assert.equal(preview.status, "ready");
  assert.deepEqual(preview.report.losses, []);
  assert.equal(preview.approvalSha256, undefined);
  assert.equal(readReport(await f.run(), 0).report.status, "committed");
  const output = await readFile(f.destination);
  assert.deepEqual(output, Buffer.from(source));
  const notes = await inspectPptxNotes(output);
  const first = notes.parts.find(part => part.part === notes.pages[0].notesPart);
  assert.ok(first.fields.some(field => field.id === `{${fields[3].id.toUpperCase()}}` &&
    field.type === "datetime9" && field.cachedTexts[0].value === caches[3]));
});

test("CLI preserves a preset table and reports its native appearance advisory", async t => {
  const { source } = await rebuildTableFixture("medium-2-accent-1");
  const f = await setup(t, source);
  const preview = readReport(await f.run("--dry-run"), 0);
  assert.deepEqual(preview.report.losses, []);
  assert.equal(preview.approvalSha256, undefined);
  const report = readReport(await f.run(), 0).report;
  const advisory = diagnostic => diagnostic.code === "rebuild-native-table-preset-direct-formatting";
  assert.deepEqual(report.diagnostics.filter(advisory), preview.report.diagnostics.filter(advisory));
  assert.equal(report.diagnostics.filter(advisory).length, 1);
  assert.ok(report.diagnostics.find(advisory).elementId);
  assert.deepEqual(await readFile(f.destination), Buffer.from(source));
});

test("blocked, cancelled, over-budget and invalid rebuild requests do not publish", async t => {
  const { source, packWithEffects } = await rebuildShapeEffectFixture();
  const f = await setup(t, packWithEffects('<a:glow rad="12700"><a:schemeClr val="accent1"/></a:glow>'));
  const blocked = readReport(await f.run("--dry-run"), 1);
  assert.equal(blocked.status, "blocked");
  assert.equal(blocked.approvalSha256, undefined);
  assert.ok(blocked.report.diagnostics.length);
  assert.equal(readReport(await f.run(), 3).error.code, blocked.report.diagnostics[0].code);
  await writeFile(f.source, source);
  assert.equal(readReport(await f.run("--dry-run", "--max-output-bytes", "512"), 4).error.code, "output-limit-exceeded");
  assert.equal(readReport(await f.run("--max-input-bytes", "512"), 4).error.code, "input-limit-exceeded");
  assert.equal((await runCliAsync(f.args, { cwd: f.cwd, signal: AbortSignal.abort() })).exitCode, 130);
  for (const flags of [
    ["--accept-rebuild", "bad"],
    ["--dry-run", "--accept-rebuild", "0".repeat(64)],
    ["--first-slide-number", "2"],
    ["--text-edits", "missing.json"],
  ]) assert.equal((await f.run(...flags)).exitCode, 2, flags.join(" "));
  assert.equal((await runCliAsync(["save", "missing", "output", "--mode", "no-op", "--accept-rebuild", "0".repeat(64)], { cwd: f.cwd })).exitCode, 2);
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
});

test("a failed destination lookup leaves an approved rebuild available for retry", async t => {
  const { source, candidate } = await rebuildFixture();
  const f = await setup(t, source);
  const { approvalSha256 } = readReport(await f.run("--dry-run"), 0);
  const args = [...f.args, "--accept-rebuild", approvalSha256, "--json"];
  args[2] = "new-directory/output.pptx";
  assert.equal((await runCliAsync(args, { cwd: f.cwd })).exitCode, 3);
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
  await mkdir(path.join(f.cwd, "new-directory"));
  assert.equal(readReport(await runCliAsync(args, { cwd: f.cwd }), 0).report.status, "committed");
  assert.deepEqual(await readFile(path.join(f.cwd, args[2])), Buffer.from(candidate));
});

test("CLI rebuild retains additional core properties and blocks inexact print times", async t => {
  const { createPresentation } = await import("@pptkit/core");
  const { generatePptx } = await import("@pptkit/pptx-exporter");
  const doc = createPresentation({ metadata: {
    version: "01.00", identifier: "0007", category: "QA & Test", contentStatus: "Draft",
    lastModifiedBy: "Reviewer", lastPrintedAt: "2024-02-29T12:34:56.123Z", manager: "Owner", templateName: "Review.potx",
  } });
  doc.addSlide();
  const { bytes } = await generatePptx(doc);
  const f = await setup(t, bytes);
  const reviewed = readReport(await f.run("--dry-run"), 0);
  assert.deepEqual(reviewed.report.losses, []);
  assert.equal(readReport(await f.run(), 0).report.status, "committed");
  assert.deepEqual(await readFile(f.destination), Buffer.from(bytes));
  const { readGeneratedZip } = await import("../../../tests/support/read-generated-zip.mjs");
  const { pack } = await import("../../pptx-parser/test/opc-fixture.mjs");
  const parts = readGeneratedZip(bytes), types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  parts.set("docProps/core.xml", Buffer.from(parts.get("docProps/core.xml").toString().replace(".123Z", ".1234Z")));
  const unsafe = await setup(t, pack(Object.fromEntries(parts), types));
  assert.equal(readReport(await unsafe.run("--dry-run"), 1).status, "blocked");
  await assert.rejects(readFile(unsafe.destination), { code: "ENOENT" });
});

test("CLI legacy section repair binds reviewed names to the exact old file", async t => {
  const file = name => readFile(new URL(`../../../tests/fixtures/legacy-section-rebuild/${name}.pptx`, import.meta.url));
  const source = await file("legacy"), f = await setup(t, source);
  const review = readReport(await f.run("--dry-run"), 0);
  assert.deepEqual(review.report.losses.slice(0, 2).map(l => [l.feature, l.source.sourceObjectId]),
    (await inspectPptx(source)).sectionList.sections.slice(0, 2).map(s => ["rebuild.section-name-materialized", s.id]));
  assert.equal(readReport(await f.run(), 3).error.code, "rebuild-approval-required");
  assert.equal(readReport(await f.run("--accept-rebuild", "0".repeat(64)), 3).error.code, "rebuild-approval-mismatch");
  assert.deepEqual(await readdir(f.cwd), ["source.pptx"]);
  const published = readReport(await f.run("--accept-rebuild", review.approvalSha256), 0);
  assert.equal(published.report.status, "committed");
  assert.deepEqual(await readFile(f.destination), await file("repaired"));
  assert.deepEqual(await readFile(f.source), source);
});
