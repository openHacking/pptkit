import assert from "node:assert/strict";
import test from "node:test";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createPresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { importPptx } from "../dist/index.js";
import { importPptxFile } from "../dist/node.js";
import { metadataFixture, encodeMetadata, MC } from "./metadata-fixture.mjs";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";

const options = { projection: "content", metadataSaveProfile: "extended-descriptive-v19" };
const descriptive = { extendedPropertyProjection: "descriptive-v1" };
const part = "inventory/extended.data";
const controls = '<!--opaque--><Slides>17</Slides><HyperlinkBase>https://example.invalid/</HyperlinkBase><Application>Original</Application>';
const original = "<Company>Co</Company><Manager><![CDATA[A & B]]></Manager><Template/>" + controls;
function input(strict, body = original, attrs = "") {
  const f = metadataFixture(strict);
  f.add("extended", body);
  f.parts[part] = f.properties("extended", body, attrs);
  return encodeMetadata(f);
}
async function save(session, mode = "edit", expectedLosses = []) {
  const prepared = await session.prepareSave({ mode });
  assert.equal(prepared.status, "ready", JSON.stringify(prepared.report));
  try {
    assert.deepEqual(prepared.plan.report.losses.map(loss => loss.feature), expectedLosses);
    const acceptLossIds = prepared.plan.report.losses.map(loss => loss.id);
    return (await session.save(prepared.plan, { acceptLossIds })).bytes;
  } finally { prepared.plan.dispose(); }
}

for (const strict of [false, true]) {
  test(`manager and template projections are independent of edit authority (strict=${strict})`, async () => {
    const bytes = input(strict);
    for (const projection of ["structure", "content"]) {
      const base = await importPptx(bytes, { projection });
      try {
        assert.deepEqual(base.document.metadata, { company: "Co" });
        for (const name of ["Manager", "Template"]) assert.ok(base.report.findings.some(row => row.feature === "metadata.extended." + name && row.tier === "unsupported"));
      } finally { base.dispose(); }
      const session = await importPptx(bytes, { projection, ...descriptive, ...(projection === "content" ? { metadataSaveProfile: "core-properties-v18" } : {}) });
      try {
        assert.deepEqual(session.document.metadata, { manager: "A & B", templateName: "", company: "Co" });
        for (const name of ["manager", "templateName"]) assert.ok(session.report.findings.some(row => row.feature === "metadata." + name && row.tier === "editable"));
        for (const name of ["HyperlinkBase", "Slides", "Application"]) assert.ok(session.report.findings.some(row => row.feature === "metadata.extended." + name && row.tier === "unsupported"));
        assert.deepEqual(await save(session, "no-op"), Uint8Array.from(bytes));
        session.document.setMetadata({ ...session.document.metadata, manager: "Changed" });
        assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
        if (projection === "content") {
          session.document.setMetadata({ manager: "A & B", templateName: "", company: "New" });
          const result = readGeneratedZip(await save(session)).get(part).toString();
          assert.equal(result, readGeneratedZip(bytes).get(part).toString().replace(">Co<", ">New<"));
        }
      } finally { session.dispose(); }
    }
  });

  test(`three rounds mix updates, removals and insertions on one extended part (strict=${strict})`, async () => {
    let bytes = input(strict);
    for (const metadata of [
      { company: "Changed", manager: "研发\r&", templateName: "A.potx" },
      { manager: "", templateName: "B & <C>" },
      { company: "Again", manager: "Final" },
    ]) {
      const before = readGeneratedZip(bytes);
      const session = await importPptx(bytes, options);
      try {
        for (const [field, local] of [["manager", "Manager"], ["company", "Company"], ["templateName", "Template"]]) {
          const row = session.report.coreMetadataSources.find(item => item.field === field);
          assert.equal(row.source.path, "Properties/" + local);
          assert.equal(row.status, session.document.metadata[field] === undefined ? "insertable" : "bound");
          if (row.status === "bound") assert.equal(row.removable, true);
        }
        session.document.setMetadata(metadata);
        bytes = await save(session);
      } finally { session.dispose(); }
      const after = readGeneratedZip(bytes);
      assert.equal(before.size, after.size);
      for (const [name, value] of before) if (name !== part) assert.deepEqual(after.get(name), value, name);
      assert.ok(after.get(part).toString().includes(controls));
      const reopened = await importPptx(bytes, { projection: "structure", ...descriptive });
      try { assert.deepEqual(reopened.document.metadata, metadata); }
      finally { reopened.dispose(); }
    }
  });

  test(`creating all three extended strings uses a single part and relationship (strict=${strict})`, async () => {
    const session = await importPptx(encodeMetadata(metadataFixture(strict)), options);
    try {
      const metadata = { manager: "李", templateName: "Blank.potx", company: "", version: "01" };
      session.document.setMetadata(metadata);
      const bytes = await save(session);
      const zip = readGeneratedZip(bytes);
      const xml = zip.get("pptkit-extended-properties-1.xml").toString();
      assert.ok(xml.includes(strict ? "http://purl.oclc.org/ooxml/officeDocument/extendedProperties" : "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"));
      for (const local of ["Manager", "Company", "Template"]) assert.equal(xml.split("<ep:" + local + " ").length, 2);
      assert.equal(zip.get("_rels/.rels").toString().split("pptkit-extended-properties-1.xml").length, 2);
      const reopened = await importPptx(bytes, options);
      try { assert.deepEqual(reopened.document.metadata, metadata); }
      finally { reopened.dispose(); }
    } finally { session.dispose(); }
  });
}

test("mixed text and compatibility processing block unsafe edits, while retries preserve unknown content", async () => {
  for (const attrs of ["", `xmlns:mc="${MC}"`]) {
    const raw = "<Manager>Na<!--private-->me</Manager><Company>Co</Company>";
    const s = await importPptx(input(false, raw, attrs), options);
    try {
      assert.equal(s.report.coreMetadataSources.find(row => row.field === "manager").status, "unmapped");
      s.document.setMetadata({ manager: "Changed", company: "X", templateName: "New" });
      assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
      s.document.setMetadata({ manager: "Name", company: "X" });
      if (attrs) assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
      else assert.ok(readGeneratedZip(await save(s)).get(part).toString().includes(raw.replace(">Co<", ">X<")));
    } finally { s.dispose(); }
  }
  await assert.rejects(importPptx(input(false), { ...options, extendedPropertyProjection: "unknown" }), TypeError);
  await assert.rejects(importPptx(input(false), { ...options, projection: "structure" }), TypeError);
});

test("file options are captured before I/O and rebuild verifies the full descriptive projection", async t => {
  const doc = createPresentation({ metadata: { manager: "Reviewer", templateName: "Document.potx" } });
  doc.addSlide();
  const source = (await generatePptx(doc)).bytes;
  const dir = await mkdtemp(join(tmpdir(), "pptkit-descriptive-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, "deck.pptx");
  await writeFile(path, source);
  const config = { projection: "content", ...descriptive };
  const pending = importPptxFile(path, config);
  delete config.extendedPropertyProjection;
  const { session } = await pending;
  try {
    assert.equal(session.document.metadata.manager, "Reviewer");
    assert.deepEqual(await save(session, "rebuild"), source);
    session.document.setMetadata({ ...session.document.metadata, manager: "Changed", templateName: "" });
    const output = await save(session, "rebuild", ["rebuild.package-serialization"]);
    const reopened = await importPptx(output, options);
    try {
      assert.equal(reopened.document.metadata.manager, "Changed");
      assert.equal(reopened.document.metadata.templateName, "");
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("descriptive edits release reservations after over-budget changes and reject stale plans", async () => {
  const session = await importPptx(input(false), { ...options, sessionLimits: { maxLivePlans: 1, maxSaveChanges: 1 } });
  try {
    const previous = session.document.metadata;
    session.document.setMetadata({ ...previous, manager: "B", templateName: "More" });
    await assert.rejects(session.prepareSave({ mode: "edit" }), { code: "save-limit-exceeded" });
    session.document.setMetadata({ ...previous, manager: "B" });
    const p = await session.prepareSave({ mode: "edit" });
    assert.equal(p.status, "ready");
    assert.equal(p.plan.report.changes[0].source.path, "Properties/Manager");
    session.document.setMetadata({ ...previous, manager: "C" });
    await assert.rejects(session.save(p.plan), { code: "save-snapshot-stale" });
    p.plan.dispose();
    const xml = readGeneratedZip(await save(session)).get(part).toString();
    assert.ok(xml.includes("<Manager>C</Manager>"));
    assert.ok(xml.includes(controls));
  } finally { session.dispose(); }
});
