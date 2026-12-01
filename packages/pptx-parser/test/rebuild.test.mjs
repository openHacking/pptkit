import assert from "node:assert/strict";
import test from "node:test";
import { mkdtemp, readFile, rm, stat } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { importPptx, compareOpcPackages } from "../dist/index.js";
import { writePptxFile } from "../dist/node.js";
import { rebuildFixture } from "./rebuild-fixture.mjs";
import { pack, relationships } from "./opc-fixture.mjs";

const open = (bytes, sessionLimits) => importPptx(bytes, { projection: "content", sessionLimits });

test("rebuild issues a verified candidate and requires exact consent for the isolated part and serialization", async () => {
  const { source, candidate } = await rebuildFixture();
  const session = await open(source);
  try {
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report));
    assert.equal(prepared.plan.report.assurance, "semantic-rebuild");
    assert.equal(prepared.plan.byteLength, candidate.length);
    assert.deepEqual(prepared.plan.report.losses.map(loss => [loss.feature, loss.source.part]), [
      ["rebuild.isolated-part", "/orphan/vendor.xml"],
      ["rebuild.package-serialization", "/"],
    ]);
    const ids = prepared.plan.report.losses.map(loss => loss.id);
    assert.equal(new Set(ids).size, ids.length);
    for (const consent of [undefined, [ids[0]], [ids[0], ids[0]], [...ids, "extra"]]) {
      await assert.rejects(session.save(prepared.plan, consent ? { acceptLossIds: consent } : undefined), { code: "save-loss-consent-mismatch" });
    }
    const second = await session.prepareSave({ mode: "rebuild" });
    assert.equal(second.status, "ready");
    await assert.rejects(session.save(second.plan, { acceptLossIds: ids }), { code: "save-loss-consent-mismatch" });
    session.document.addSlide({ id: "new" });
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: ids }), { code: "save-snapshot-stale" });
    assert.equal((await session.prepareSave({ mode: "rebuild" })).report.diagnostics.at(-1).code, "rebuild-document-changed");
    session.document.removeSlide("new");
    const output = await session.save(prepared.plan, { acceptLossIds: ids.reverse() });
    assert.deepEqual(output.bytes, candidate);
    assert.equal((await compareOpcPackages(candidate, output.bytes)).equal, true);
    output.bytes.fill(0);
    assert.deepEqual((await session.save(prepared.plan, { acceptLossIds: ids })).bytes, candidate);
    const noOp = await session.prepareSave({ mode: "no-op" });
    assert.deepEqual(Buffer.from((await session.save(noOp.plan)).bytes), Buffer.from(source));
  } finally { session.dispose(); }
});

test("rebuild admits a byte-identical source without losses", async () => {
  const { candidate } = await rebuildFixture();
  const session = await open(candidate);
  try {
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready");
    assert.deepEqual(prepared.plan.report.losses, []);
    assert.deepEqual((await session.save(prepared.plan)).bytes, candidate);
  } finally { session.dispose(); }
});

test("file publication requires the verified rebuild plan's nonempty consent", async t => {
  const { source, candidate } = await rebuildFixture();
  const session = await open(source);
  t.after(() => session.dispose());
  const directory = await mkdtemp(join(tmpdir(), "pptkit-rebuild-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const target = join(directory, "candidate.pptx");
  const prepared = await session.prepareSave({ mode: "rebuild" });
  assert.equal(prepared.status, "ready");
  await assert.rejects(writePptxFile(session, prepared.plan, target, { mode: "create" }), { code: "save-loss-consent-mismatch" });
  await assert.rejects(stat(target), { code: "ENOENT" });
  const accepted = prepared.plan.report.losses.map(loss => loss.id);
  const output = await writePptxFile(session, prepared.plan, target, { mode: "create", acceptLossIds: accepted });
  assert.equal(output.status, "committed");
  assert.deepEqual(await readFile(target), Buffer.from(candidate));
});

test("rebuild blocks changed retained XML and releases capacity after candidate budget failure", async () => {
  const { source, parts, types } = await rebuildFixture();
  const slide = "ppt/slides/slide1.xml";
  parts.set(slide, Buffer.from(parts.get(slide).toString().replace("</p:sld>", '<p:extLst><p:ext uri="urn:vendor"/></p:extLst></p:sld>')));
  const session = await open(pack(Object.fromEntries(parts), types), { maxLivePlans: 1 });
  try {
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "blocked");
    assert.equal(prepared.report.diagnostics.at(-1).source.part, "/" + slide);
    assert.deepEqual(prepared.report.losses, []);
    assert.equal((await session.prepareSave({ mode: "no-op" })).status, "ready");
  } finally { session.dispose(); }
  const limited = await open(source, { maxSaveValidationBytes: 1, maxLivePlans: 1 });
  try {
    await assert.rejects(limited.prepareSave({ mode: "rebuild" }), { code: "save-limit-exceeded" });
    assert.equal((await limited.prepareSave({ mode: "no-op" })).status, "ready");
  } finally { limited.dispose(); }
});

test("rebuild cannot omit an ordinary part together with its source relationship set", async () => {
  const { parts, types } = await rebuildFixture();
  parts.set("orphan/_rels/vendor.xml.rels", relationships([
    { Id: "sidecar", Type: "urn:sidecar", Target: "sidecar.xml" },
  ]));
  parts.set("orphan/sidecar.xml", '<vendor xmlns="urn:vendor"/>');
  const session = await open(pack(Object.fromEntries(parts), types));
  try {
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "blocked");
    assert.equal(prepared.report.diagnostics.at(-1).source.part, "/orphan/_rels/vendor.xml.rels");
    assert.deepEqual(prepared.report.losses, []);
  } finally { session.dispose(); }
});
