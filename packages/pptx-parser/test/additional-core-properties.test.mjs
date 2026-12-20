import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createPresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { importPptx } from "../dist/index.js";
import { importPptxFile } from "../dist/node.js";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { metadataFixture, encodeMetadata } from "./metadata-fixture.mjs";

const options = { projection: "content", metadataSaveProfile: "core-properties-v18" };
const fields = { category: "A & B", contentStatus: "", identifier: "0004", lastModifiedBy: "夏\r冬", version: "01.00", lastPrintedAt: "2001-02-03T04:05:06.000Z" };
const sentinel = "<!--keep-->";
function source(strict) {
  const f = metadataFixture(strict);
  f.add("core", '<d:creator>Owner</d:creator><c:category><![CDATA[A & B]]></c:category><c:contentStatus/><d:identifier>0004</d:identifier><c:lastModifiedBy>夏&#13;冬</c:lastModifiedBy><c:version>01.00</c:version><c:lastPrinted>2001-02-03T06:05:06+02:00</c:lastPrinted>' + sentinel);
  return encodeMetadata(f);
}
async function save(session, mode = "edit", expectedLosses = []) {
  const p = await session.prepareSave({ mode });
  assert.equal(p.status, "ready", JSON.stringify(p.report));
  try {
    assert.deepEqual(p.plan.report.losses.map(loss => loss.feature), expectedLosses);
    const acceptLossIds = p.plan.report.losses.map(loss => loss.id);
    return (await session.save(p.plan, { acceptLossIds })).bytes;
  } finally { p.plan.dispose(); }
}

for (const strict of [false, true]) {
  test(`additional core properties require opt-in and v18 for source edits (strict=${strict})`, async () => {
    const bytes = source(strict);
    for (const projection of ["structure", "content"]) {
      const legacy = await importPptx(bytes, { projection });
      try {
        for (const key of Object.keys(fields)) {
          assert.equal(legacy.document.metadata[key], undefined);
          assert.ok(legacy.report.findings.some(row => row.feature === "metadata.core." + (key === "lastPrintedAt" ? "lastPrinted" : key) && row.tier === "unsupported"));
        }
      } finally { legacy.dispose(); }
      const session = await importPptx(bytes, { projection, corePropertyProjection: "additional-v1", ...(projection === "content" ? { metadataSaveProfile: "metadata-default-remove-v17" } : {}) });
      try {
        assert.deepEqual(session.document.metadata, { author: "Owner", ...fields });
        for (const key of Object.keys(fields)) assert.equal(session.report.findings.filter(row => row.feature === "metadata." + key && row.tier === "editable").length, 1);
        assert.ok(!session.report.findings.some(row => row.feature === "metadata.core.lastPrinted"));
        assert.deepEqual(await save(session, "no-op"), Uint8Array.from(bytes));
        session.document.setMetadata({ ...session.document.metadata, category: "new" });
        assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
        if (projection === "content") {
          session.document.setMetadata({ ...fields, author: "Changed" });
          assert.ok(readGeneratedZip(await save(session)).get("inventory/core.data").toString().includes(sentinel));
        }
      } finally { session.dispose(); }
    }
  });

  test(`v18 creates, replaces, removes and restores strings and the print timestamp (strict=${strict})`, async () => {
    for (const existing of [false, true]) {
      let bytes = existing ? source(strict) : encodeMetadata(metadataFixture(strict));
      for (const next of [{ ...fields, category: "新<1>", identifier: "", contentStatus: "Done", version: "v2", lastModifiedBy: "B", lastPrintedAt: "2024-02-29T10:20:30.400Z" }, {}, fields]) {
        const session = await importPptx(bytes, options);
        try {
          for (const key of Object.keys(fields)) {
            const row = session.report.coreMetadataSources.find(item => item.field === key);
            assert.equal(row.status, session.document.metadata[key] === undefined ? "insertable" : "bound");
            if (row.status === "bound") assert.equal(row.removable, true);
          }
          session.document.setMetadata({ ...(existing ? { author: "Owner" } : {}), ...next });
          const before = readGeneratedZip(bytes);
          bytes = await save(session);
          const after = readGeneratedZip(bytes);
          if (existing) {
            assert.equal(after.size, before.size);
            for (const [name, value] of before) if (name !== "inventory/core.data") assert.deepEqual(after.get(name), value, name);
            assert.ok(after.get("inventory/core.data").toString().includes(sentinel));
          }
        } finally { session.dispose(); }
        const reopened = await importPptx(bytes, { projection: "structure", corePropertyProjection: "additional-v1" });
        try { assert.deepEqual(reopened.document.metadata, { ...(existing ? { author: "Owner" } : {}), ...next }); }
        finally { reopened.dispose(); }
      }
    }
  });
}

test("verified rebuild and file import retain the selected string profile", async t => {
  const deck = createPresentation({ metadata: fields });
  deck.addSlide();
  const source = (await generatePptx(deck)).bytes;
  const dir = await mkdtemp(join(tmpdir(), "pptkit-properties-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, "deck.pptx");
  await writeFile(path, source);
  const config = { projection: "content", corePropertyProjection: "additional-v1" };
  const pending = importPptxFile(path, config);
  delete config.corePropertyProjection;
  const { session } = await pending;
  try {
    assert.equal(session.document.metadata.version, fields.version);
    assert.deepEqual(await save(session, "rebuild"), source);
    session.document.setMetadata({ ...session.document.metadata, version: "02.0" });
    const reopened = await importPptx(await save(session, "rebuild", ["rebuild.package-serialization"]), options);
    try { assert.equal(reopened.document.metadata.version, "02.0"); }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("invalid profiles, unsafe mixed edits and stale plans produce no output", async () => {
  const bytes = source(false);
  await assert.rejects(importPptx(bytes, { ...options, corePropertyProjection: "unknown" }), TypeError);
  await assert.rejects(importPptx(bytes, { ...options, projection: "structure" }), TypeError);
  const s = await importPptx(bytes, options);
  try {
    s.document.setMetadata({ ...s.document.metadata, category: "X" });
    const prepared = await s.prepareSave({ mode: "edit" });
    assert.equal(prepared.status, "ready");
    s.document.setMetadata({ ...s.document.metadata, identifier: "bad\0" });
    await assert.rejects(s.save(prepared.plan), { code: "save-snapshot-stale" });
    const result = await s.prepareSave({ mode: "edit" });
    assert.equal(result.status, "blocked");
    assert.equal(result.plan, undefined);
  } finally { s.dispose(); }
});

test("unrepresentable printing dates stay source-only through adjacent edits", async () => {
  for (const value of ["2024-02-29T01:02:03.0001Z", "2024-02-29T01:02:03", "2024-02-29T01:02:03-00:00", "2023-02-29T01:02:03Z"]) {
    const f = metadataFixture();
    const original = `<c:lastPrinted>${value}</c:lastPrinted>`;
    f.add("core", original + "<c:category>Old</c:category>");
    const session = await importPptx(encodeMetadata(f), options);
    try {
      assert.equal(session.document.metadata.lastPrintedAt, undefined);
      assert.ok(session.report.findings.some(row => row.feature === "metadata.core.lastPrinted" && row.tier === "unsupported"));
      assert.equal(session.report.coreMetadataSources.find(row => row.field === "lastPrintedAt").status, "unmapped");
      session.document.setMetadata({ category: "New", lastPrintedAt: fields.lastPrintedAt });
      assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
      session.document.setMetadata({ category: "New" });
      assert.ok(readGeneratedZip(await save(session)).get("inventory/core.data").toString().includes(original));
    } finally { session.dispose(); }
  }
});

test("new properties are verified during rebuild even when absent from the baseline", async () => {
  const deck = createPresentation();
  deck.addSlide();
  const session = await importPptx((await generatePptx(deck)).bytes, { projection: "content" });
  try {
    session.document.setMetadata({ ...session.document.metadata, ...fields });
    const reopened = await importPptx(await save(session, "rebuild", ["rebuild.package-serialization"]), options);
    try {
      for (const [key, value] of Object.entries(fields)) assert.equal(reopened.document.metadata[key], value);
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("mixed text blocks the whole edit while adjacent bound changes preserve source spelling", async () => {
  const f = metadataFixture();
  const untouched = "<c:category>A<!--comment-->B</c:category><c:lastPrinted>2001-02-03T06:05:06.0000+02:00</c:lastPrinted>";
  f.add("core", untouched + "<d:identifier>old</d:identifier>");
  const bytes = encodeMetadata(f);
  const session = await importPptx(bytes, options);
  try {
    assert.equal(session.report.coreMetadataSources.find(row => row.field === "category").status, "unmapped");
    const next = { ...session.document.metadata, identifier: "new" };
    session.document.setMetadata({ ...next, category: "Edited" });
    assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
    session.document.setMetadata(next);
    const xml = readGeneratedZip(await save(session)).get("inventory/core.data").toString();
    assert.equal(xml, f.core(untouched + "<d:identifier>new</d:identifier>"));
  } finally { session.dispose(); }

  const limited = await importPptx(bytes, { ...options, sessionLimits: { maxSaveChanges: 1, maxLivePlans: 1 } });
  try {
    const next = { ...limited.document.metadata, identifier: "new" };
    limited.document.setMetadata({ ...next, version: "2" });
    await assert.rejects(limited.prepareSave({ mode: "edit" }), { code: "save-limit-exceeded" });
    limited.document.setMetadata(next);
    await save(limited);
  } finally { limited.dispose(); }
});
