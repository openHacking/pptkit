import { getEventListeners } from "node:events";
import assert from "node:assert/strict";
import test from "node:test";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { importPptx, compareOpcPackages, inspectPptx } from "../dist/index.js";
import { importPptxFile, writePptxFile } from "../dist/node.js";
import { createPresentation, editTable, normalizePresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { verifyRebuildIdentities } from "../dist/import/verify-rebuild-identities.js";
import { rebuildAssetFixture, rebuildAuthoredTimelineFixture, rebuildDecimalFixture, rebuildDecimalProperty, rebuildFieldFixture, rebuildFieldOptions, rebuildFixture, rebuildMediaFixture, rebuildMediaOptions, rebuildSectionFixture, rebuildSectionOptions, rebuildShapeEffectFixture, rebuildTableFixture, rebuildTextRunFixture, rebuildTrendlineFixture } from "./rebuild-fixture.mjs";
import { pack, relationships } from "./opc-fixture.mjs";
import { nativeTimingSpecimen } from "../../../scripts/research/native-timing-fixture.mjs";

const open = (bytes, sessionLimits) => importPptx(bytes, { projection: "content", sessionLimits });

test("verified rebuild retains preset tables, merged cells and native fields through grid edits", async () => {
  const { source, field, cache } = await rebuildTableFixture();
  let bytes = source;
  for (let round = 0; round < 3; round++) {
    const session = await importPptx(bytes, rebuildFieldOptions);
    try {
      const from = round % 2, slide = session.document.slides[from], table = slide.elements[0];
      const initial = await session.prepareSave({ mode: "rebuild" });
      assert.equal(initial.status, "ready", JSON.stringify(initial.report?.diagnostics.at(-1)));
      assert.deepEqual(initial.plan.report.losses, []);
      assert.deepEqual((await session.save(initial.plan)).bytes, bytes);
      assert.ok(initial.plan.report.diagnostics.some(item => item.code === "rebuild-native-table-preset-direct-formatting" &&
        item.slideId === slide.id && item.elementId === table.id));

      const cell = table.rows[0].cells[1];
      const operation = [
        { type: "insert-row", index: 1, height: 32, cell },
        { type: "insert-column", index: 1, width: 50, cell },
        { type: "delete-row", index: 1 },
      ][round];
      const edited = editTable(table, [operation], { frame: "fit-grid" }).table;
      slide.replaceElement(table.id, edited);
      session.document.moveSlide(slide.id, 1 - from);
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
      assert.deepEqual(prepared.plan.report.losses.map(loss => loss.feature), ["rebuild.package-serialization"]);
      const result = await session.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
      assert.ok(result.report.rebuildIdentities.some(item => item.kind === "element" && item.requestedId === table.id));
      bytes = result.bytes;
      const xml = readGeneratedZip(bytes).get(`ppt/slides/slide${2 - from}.xml`).toString();
      assert.match(xml, /<a:tblPr firstRow="0" bandRow="0" lastRow="1"><a:tableStyleId>\{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0\}/);
      assert.equal((xml.match(/<a:gridCol /g) ?? []).length, round === 0 ? 2 : 3);
      assert.equal((xml.match(/<a:tr /g) ?? []).length, round === 2 ? 2 : 3);
      assert.ok(xml.includes(`gridSpan="${round === 0 ? 2 : 3}"`));
      assert.ok(xml.includes(`<a:fld id="{${field.id.toUpperCase()}}" type="slidenum">`));
      assert.ok(xml.includes(`<a:t>${cache}</a:t></a:fld>`));
      const reopened = await importPptx(bytes, rebuildFieldOptions);
      try {
        const actual = normalizePresentation(reopened.document).slides[1 - from].elements[0];
        const expected = normalizePresentation(session.document).slides[1 - from].elements[0];
        assert.deepEqual(actual, { ...expected, id: actual.id });
      } finally { reopened.dispose(); }
    } finally { session.dispose(); }
  }
});

test("table rebuild keeps unverified source XML and unmodeled header semantics outside the profile", async () => {
  const { source } = await rebuildTableFixture();
  const parts = readGeneratedZip(source), types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const slidePart = "ppt/slides/slide1.xml";
  const annotated = parts.get(slidePart).toString().replace("<a:tblGrid>", "<a:tblGrid><!--retain-->");
  const modified = pack(Object.fromEntries(new Map(parts).set(slidePart, annotated)), types);
  const unknown = await importPptx(modified, rebuildFieldOptions);
  try {
    const blocked = await unknown.prepareSave({ mode: "rebuild" });
    assert.equal(blocked.status, "blocked");
    assert.equal(blocked.report.diagnostics.at(-1).source.part, "/" + slidePart);
    const noop = await unknown.prepareSave({ mode: "no-op" });
    assert.equal(noop.status, "ready");
    assert.equal(Buffer.compare((await unknown.save(noop.plan)).bytes, modified), 0);
  } finally { unknown.dispose(); }

  const authored = await importPptx(source, rebuildFieldOptions);
  try {
    const slide = authored.document.slides[0], table = structuredClone(slide.elements[0]);
    table.rows[0].cells[0].headerScope = "column";
    slide.replaceElement(table.id, table);
    const blocked = await authored.prepareSave({ mode: "rebuild" });
    assert.equal(blocked.status, "blocked");
    assert.deepEqual(blocked.report.losses, []);
  } finally { authored.dispose(); }
});

test("native field rebuilds verify slide order, field identities and caches across three reopens", async () => {
  const { source, fields, caches } = await rebuildFieldFixture();
  let bytes = source;
  const officeTypes = ["slidenum", "datetimeFigureOut", "datetime11", "datetime9"];
  for (let round = 0; round < 3; round++) {
    const session = await importPptx(bytes, rebuildFieldOptions);
    try {
      const unchanged = await session.prepareSave({ mode: "rebuild" });
      assert.equal(unchanged.status, "ready", JSON.stringify(unchanged.report?.diagnostics.at(-1)));
      assert.deepEqual(unchanged.plan.report.losses, []);
      assert.deepEqual((await session.save(unchanged.plan)).bytes, bytes);

      const from = round % 2, slide = session.document.slides[from];
      session.document.moveSlide(slide.id, 1 - from);
      const text = structuredClone(slide.elements[0]);
      text.content[0].runs[1].text = String(98 + round);
      slide.replaceElement(text.id, text);
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
      assert.deepEqual(prepared.plan.report.losses.map(loss => loss.feature), ["rebuild.package-serialization"]);
      const result = await session.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
      assert.ok(result.report.rebuildIdentities.some(entry => entry.kind === "slide" && entry.requestedId === slide.id));
      bytes = result.bytes;
      const page = 2 - from;
      const parts = readGeneratedZip(bytes);
      const xml = parts.get(`ppt/slides/slide${page}.xml`).toString() + parts.get(`ppt/notesSlides/notesSlide${page}.xml`).toString();
      assert.deepEqual([...xml.matchAll(/<a:fld id="\{([^}]+)\}" type="([^"]+)">[\s\S]*?<a:t>([^<]*)<\/a:t><\/a:fld>/g)]
        .map(([, id, type, cache]) => [id, type, cache]),
      fields.map((field, index) => [field.id.toUpperCase(), officeTypes[index], index === 0 ? String(98 + round) : caches[index]]));
      const reopened = await importPptx(bytes, rebuildFieldOptions);
      try {
        const actual = normalizePresentation(reopened.document).slides[1 - from];
        const expected = normalizePresentation(session.document).slides[1 - from];
        const owners = value => [value.elements[0].content, value.elements[1].text.content, value.elements[2].children[0].content, value.notes];
        assert.deepEqual(owners(actual), owners(expected));
      } finally { reopened.dispose(); }
    } finally { session.dispose(); }
  }
});

test("native field rebuilds verify newly authored fields and reject unmodeled source field payloads", async () => {
  const { source, fields } = await rebuildFieldFixture();
  const { candidate } = await rebuildFixture();
  const authoring = await open(candidate);
  try {
    authoring.document.slides[0].setNotes([{ runs: [{ text: "00:00:01", field: fields[2] }] }]);
    const prepared = await authoring.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { bytes } = await authoring.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
    assert.match(readGeneratedZip(bytes).get("ppt/notesSlides/notesSlide1.xml").toString(), /type="datetime11">[\s\S]*?<a:t>00:00:01<\/a:t>/);
  } finally { authoring.dispose(); }

  const parts = readGeneratedZip(source);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const slidePart = "ppt/slides/slide1.xml", slide = parts.get(slidePart).toString();
  const withSlide = xml => pack(Object.fromEntries(new Map(parts).set(slidePart, xml)), types);
  for (const [input, options, expectedPart = slidePart] of [
    [source, { projection: "content", fieldTextProfile: "slide-number-v1" }, "ppt/notesSlides/notesSlide1.xml"],
    [withSlide(slide.replace('type="datetime11"', 'type="footer"')), rebuildFieldOptions],
    [withSlide(slide.replace('type="datetime11">', 'type="datetime11" extra="1">')), rebuildFieldOptions],
    [withSlide(slide.replace('type="datetime11">', 'type="datetime11"><!--opaque-->')), rebuildFieldOptions],
  ]) {
    const session = await importPptx(input, options);
    try {
      const blocked = await session.prepareSave({ mode: "rebuild" });
      assert.equal(blocked.status, "blocked");
      assert.equal(blocked.report.diagnostics.at(-1).source.part, "/" + expectedPart);
      assert.deepEqual(blocked.report.losses, []);
      const noop = await session.prepareSave({ mode: "no-op" });
      assert.equal(noop.status, "ready");
      assert.equal(Buffer.compare((await session.save(noop.plan)).bytes, input), 0);
    } finally { session.dispose(); }
  }
});

test("rebuild verifies exact custom decimals across three edits and reopens", async () => {
  const { source } = await rebuildDecimalFixture();
  let bytes = source;
  for (const profile of [
    { customDecimalProjection: "exact-v1" },
    { customDecimalProjection: "exact-save-v2", customPropertySaveProfile: "scalar-v1" },
    { customDecimalProjection: "exact-save-v3", customPropertySaveProfile: "append-and-remove-v4" },
  ]) {
    const options = { projection: "content", ...profile };
    const session = await importPptx(bytes, options);
    try {
      const before = session.document.metadata.customProperties;
      const initial = await session.prepareSave({ mode: "rebuild" });
      assert.equal(initial.status, "ready", JSON.stringify(initial.report?.diagnostics.at(-1)));
      assert.deepEqual(initial.plan.report.losses, []);
      assert.equal(Buffer.compare((await session.save(initial.plan)).bytes, bytes), 0);
      const revision = (session.document.metadata.revision ?? 0) + 1;
      const edited = [{ ...before[0], value: `-9007199254740993.000${revision}` }, before[1]];
      session.document.setMetadata({ ...session.document.metadata, revision, customProperties: edited });
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
      assert.deepEqual(prepared.plan.report.losses.map(loss => loss.feature), ["rebuild.package-serialization"]);
      bytes = (await session.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) })).bytes;
      assert.ok(readGeneratedZip(bytes).get("docProps/custom.xml").toString().includes(`<vt:decimal>${edited[0].value}</vt:decimal>`));
      const reopened = await importPptx(bytes, options);
      try { assert.deepEqual(reopened.document.metadata.customProperties, edited); }
      finally { reopened.dispose(); }
    } finally { session.dispose(); }
  }
});

test("rebuild admits newly authored decimals and leaves unverified decimal source XML intact", async () => {
  const { candidate } = await rebuildFixture();
  const authoring = await open(candidate);
  try {
    authoring.document.setMetadata({ ...authoring.document.metadata, customProperties: [rebuildDecimalProperty] });
    const prepared = await authoring.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { bytes } = await authoring.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
    assert.ok(readGeneratedZip(bytes).get("docProps/custom.xml").toString().includes(`<vt:decimal>${rebuildDecimalProperty.value}</vt:decimal>`));
  } finally { authoring.dispose(); }
  const { source, withCustomXml } = await rebuildDecimalFixture();
  for (const [input, options] of [
    [source, { projection: "content" }],
    [withCustomXml(xml => xml.replace(rebuildDecimalProperty.value, "+" + rebuildDecimalProperty.value)), { projection: "content", customDecimalProjection: "exact-v1" }],
    [withCustomXml(xml => xml.replace("<vt:decimal>", "<vt:decimal><!--opaque-->")), { projection: "content", customDecimalProjection: "exact-v1" }],
  ]) {
    const session = await importPptx(input, options);
    try {
      const blocked = await session.prepareSave({ mode: "rebuild" });
      assert.equal(blocked.status, "blocked");
      assert.equal(blocked.report.diagnostics.at(-1).source.part, "/docProps/custom.xml");
      assert.deepEqual(blocked.report.losses, []);
      const noop = await session.prepareSave({ mode: "no-op" });
      assert.equal(noop.status, "ready");
      assert.equal(Buffer.compare((await session.save(noop.plan)).bytes, input), 0);
    } finally { session.dispose(); }
  }
});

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
    const other = await open(source);
    try {
      await assert.rejects(other.save(prepared.plan, { acceptLossIds: ids }), { code: "plan-session-mismatch" });
    } finally { other.dispose(); }
    for (const consent of [undefined, [ids[0]], [ids[0], ids[0]], [...ids, "extra"]]) {
      await assert.rejects(session.save(prepared.plan, consent ? { acceptLossIds: consent } : undefined), { code: "save-loss-consent-mismatch" });
    }
    const second = await session.prepareSave({ mode: "rebuild" });
    assert.equal(second.status, "ready");
    await assert.rejects(session.save(second.plan, { acceptLossIds: ids }), { code: "save-loss-consent-mismatch" });
    session.document.addSlide({ id: "new", customData: { local: true } });
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: ids }), { code: "save-snapshot-stale" });
    assert.equal((await session.prepareSave({ mode: "rebuild" })).report.diagnostics.at(-1).code, "rebuild-candidate-unverified");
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

test("edited rebuild verifies the source baseline and reopens with every requested field and identity", async () => {
  const { source } = await rebuildFixture();
  const session = await open(source);
  try {
    const [slide] = session.document.slides;
    const [shape] = slide.elements;
    slide.replaceElement(shape.id, { ...shape, box: { x: 17, y: 24, width: 123, height: 81 } });
    session.document.setMetadata({ ...session.document.metadata, title: "Edited presentation α" });
    const expected = normalizePresentation(session.document);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report));
    assert.deepEqual(prepared.plan.report.losses.map(item => item.feature), ["rebuild.isolated-part", "rebuild.package-serialization"]);
    const ids = prepared.plan.report.losses.map(item => item.id);
    const saved = await session.save(prepared.plan, { acceptLossIds: ids });
    const parts = readGeneratedZip(saved.bytes);
    const slideXml = parts.get("ppt/slides/slide1.xml").toString();
    assert.match(slideXml, /<a:off x="215900" y="304800"\/><a:ext cx="1562100" cy="1028700"\/>/);
    assert.equal(parts.has("orphan/vendor.xml"), false);
    const reopened = await open(saved.bytes);
    try {
      assert.deepEqual(normalizePresentation(reopened.document), expected);
    } finally { reopened.dispose(); }
    assert.equal((await session.prepareSave({ mode: "no-op" })).status, "blocked");
  } finally { session.dispose(); }
});

test("rebuild inventories explicit source shape effects and verifies all remaining XML", async () => {
  const { source, candidate } = await rebuildShapeEffectFixture();
  const slide = "/ppt/slides/slide1.xml";
  const compared = await compareOpcPackages(source, candidate, { profile: "opc-xml-v1" });
  assert.ok(compared.differences.some(item => item.code === "xml-changed" && item.part === slide));
  const session = await open(source);
  try {
    const noOp = await session.prepareSave({ mode: "no-op" });
    assert.equal(noOp.status, "ready");
    assert.deepEqual(Buffer.from((await session.save(noOp.plan)).bytes), Buffer.from(source));
    noOp.plan.dispose();
    const first = await session.prepareSave({ mode: "rebuild" });
    assert.equal(first.status, "ready", JSON.stringify(first.report?.diagnostics.at(-1)));
    const losses = first.plan.report.losses;
    const path = "/p:sld[1]/p:cSld[1]/p:spTree[1]/p:sp[1]/p:spPr[1]/a:effectLst[1]";
    assert.deepEqual(losses.map(({ feature, source }) => [feature, source]), [
      ["rebuild.isolated-part", { part: "/orphan/vendor.xml" }],
      ["rebuild.shape-effect.glow", { part: slide, path: path + "/a:glow[1]", sourceObjectId: "2" }],
      ["rebuild.shape-effect.softEdge", { part: slide, path: path + "/a:softEdge[1]", sourceObjectId: "2" }],
      ["rebuild.package-serialization", { part: "/" }],
    ]);
    assert.equal(new Set(losses.map(loss => loss.key)).size, losses.length);
    await assert.rejects(session.save(first.plan, { acceptLossIds: losses.map(loss => loss.key) }), { code: "save-loss-consent-mismatch" });
    await assert.rejects(session.save(first.plan, { acceptLossIds: losses.filter(loss => !loss.feature.endsWith("glow")).map(loss => loss.id) }),
      { code: "save-loss-consent-mismatch" });
    const saved = await session.save(first.plan, { acceptLossIds: losses.map(loss => loss.id) });
    assert.deepEqual(saved.bytes, candidate);

    session.document.setMetadata({ ...session.document.metadata, title: "Edited with effect consent" });
    const edited = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edited.status, "ready", JSON.stringify(edited.report?.diagnostics.at(-1)));
    const newLosses = edited.plan.report.losses;
    assert.deepEqual(newLosses.map(loss => loss.key), losses.map(loss => loss.key));
    await assert.rejects(session.save(edited.plan, { acceptLossIds: losses.map(loss => loss.id) }), { code: "save-loss-consent-mismatch" });
    const editedOutput = await session.save(edited.plan, { acceptLossIds: newLosses.map(loss => loss.id) });
    assert.doesNotMatch(readGeneratedZip(editedOutput.bytes).get(slide.slice(1)).toString(), /<a:(?:glow|softEdge)\b/);
    const reopened = await open(editedOutput.bytes);
    try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild blocks unproven changes even next to otherwise admissible effects", async () => {
  const { base, effects, packWithEffects } = await rebuildShapeEffectFixture();
  for (const [name, source] of [
    ["foreign attribute", packWithEffects(effects.replace('rad="12700"', 'r:embed="rId1" rad="12700"'))],
    ["effect-tree comment", packWithEffects(effects.replace("</a:glow>", "<!--opaque--></a:glow>"))],
    ["extra effect", packWithEffects(effects + "<a:innerShdw/>")],
    ["unmapped shape attribute", packWithEffects(effects, base.replace("<p:spPr>", '<p:spPr bwMode="gray">'))],
    ["other XML", packWithEffects(effects, base.replace("</p:sld>", '<p:extLst><p:ext uri="urn:retained"/></p:extLst></p:sld>'))],
  ]) {
    const session = await open(source);
    try {
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "blocked", name);
      assert.deepEqual(prepared.report.losses, [], name);
      assert.equal(prepared.report.diagnostics.at(-1).source.part, "/ppt/slides/slide1.xml", name);
      assert.ok(prepared.report.diagnostics.at(-1).source.path, name);
      if (name === "other XML") {
        const xml = readGeneratedZip(source).get("ppt/slides/slide1.xml").toString();
        const beforeExtension = xml.slice(0, xml.indexOf("<p:extLst>"));
        const extensionIndex = Array.from(beforeExtension.matchAll(/<[a-z][\w:-]*(?=[\s/>])/gi)).length + 1;
        assert.equal(prepared.report.diagnostics.at(-1).source.path, `$element[${extensionIndex}]`);
      }
    } finally { session.dispose(); }
  }
});

test("rebuild accounts for local run formatting alongside a shape effect without changing retained content", async () => {
  const { source, candidate } = await rebuildTextRunFixture();
  const part = "/ppt/slides/slide1.xml";
  assert.deepEqual((await compareOpcPackages(source, candidate, { profile: "opc-xml-v1" })).differences.map(item => [item.code, item.part]), [
    ["xml-changed", part],
  ]);
  const session = await open(source);
  try {
    const noop = await session.prepareSave({ mode: "no-op" });
    assert.equal(noop.status, "ready");
    assert.equal(Buffer.compare((await session.save(noop.plan)).bytes, source), 0);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const losses = prepared.plan.report.losses;
    const shapePath = "/p:sld[1]/p:cSld[1]/p:spTree[1]/p:sp[1]";
    assert.deepEqual(losses.slice(0, -1).map(({ feature, source }) => [feature, source]), [
      ["rebuild.shape-effect.softEdge", { part, path: shapePath + "/p:spPr[1]/a:effectLst[1]/a:softEdge[1]", sourceObjectId: "2" }],
      ...[
        ["kern", "a:p[1]/a:r[1]/a:rPr[1]/@kern"],
        ["baseline", "a:p[1]/a:r[2]/a:rPr[1]/@baseline"],
        ["spc", "a:p[1]/a:r[2]/a:rPr[1]/@spc"],
        ["cap", "a:p[1]/a:r[3]/a:rPr[1]/@cap"],
        ["outline", "a:p[1]/a:r[3]/a:rPr[1]/a:ln[1]"],
        ["highlight", "a:p[1]/a:r[3]/a:rPr[1]/a:highlight[1]"],
        ["baseline", "a:p[2]/a:r[1]/a:rPr[1]/@baseline"],
      ].map(([property, path]) => [`rebuild.text-run.${property}`, { part, path: shapePath + "/p:txBody[1]/" + path, sourceObjectId: "2" }]),
    ]);
    assert.equal(losses.at(-1).feature, "rebuild.package-serialization");
    assert.equal(new Set(losses.map(loss => loss.key)).size, losses.length);
    const acceptLossIds = losses.map(loss => loss.id);
    const outlineId = losses.find(loss => loss.feature === "rebuild.text-run.outline").id;
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: acceptLossIds.filter(id => id !== outlineId) }),
      { code: "save-loss-consent-mismatch" });
    const saved = await session.save(prepared.plan, { acceptLossIds });
    assert.deepEqual(saved.bytes, candidate);

    session.document.setMetadata({ ...session.document.metadata, title: "Mixed runs" });
    const edited = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edited.status, "ready", JSON.stringify(edited.report?.diagnostics.at(-1)));
    assert.deepEqual(edited.plan.report.losses.map(loss => loss.key), losses.map(loss => loss.key));
    const output = await session.save(edited.plan, { acceptLossIds: edited.plan.report.losses.map(loss => loss.id) });
    const reopened = await open(output.bytes);
    try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild leaves unclassified text formatting and hyperlink changes outside the run-loss profile", async () => {
  const { xml, outline, packWithText } = await rebuildTextRunFixture();
  for (const [label, altered] of [
    ["invalid kerning", xml.replace('kern="1200"', 'kern="-1"')],
    ["namespaced lookalike", xml.replace('kern="1200"', 'r:kern="1200"')],
    ["non-RGB highlight", xml.replace('<a:srgbClr val="FFE000"/>', '<a:schemeClr val="accent1"/>')],
    ["outline width out of range", xml.replace('w="25400"', 'w="20116801"')],
    ["outline with color transform", xml.replace('<a:srgbClr val="14A36C"/>', '<a:srgbClr val="14A36C"><a:alpha val="50000"/></a:srgbClr>')],
    ["outline with comment", xml.replace("</a:ln>", "<!--retained--></a:ln>")],
    ["outline with namespaced width", xml.replace('w="25400"', 'r:w="25400"')],
    ["outline with namespaced declaration", xml.replace('w="25400"', 'xmlns:z="urn:foreign" w="25400"')],
    ["duplicate outline", xml.replace(outline, outline + outline)],
    ["outline after text fill", xml.replace(outline, "").replace("<a:highlight>", outline + "<a:highlight>")],
    ["paragraph defaults outline", xml.replace(outline, "").replace(/(<a:endParaRPr [^>]*>)/, "$1" + outline)],
    ["insertion formatting", xml.replace("<a:endParaRPr ", '<a:endParaRPr baseline="30000" ')],
    ["hyperlink history", xml.replace("<a:hlinkClick ", '<a:hlinkClick history="0" ')],
  ]) {
    const session = await open(packWithText(altered));
    try {
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "blocked", label);
      assert.deepEqual(prepared.report.losses, [], label);
      assert.equal(prepared.report.diagnostics.at(-1).source.part, "/ppt/slides/slide1.xml", label);
      assert.ok(prepared.report.diagnostics.at(-1).source.path, label);
    } finally { session.dispose(); }
  }
});

test("rebuild accounts for each chart trendline and preserves the source cache, workbook, and relationships", async () => {
  const { source, candidate, chart, workbook } = await rebuildTrendlineFixture();
  const part = "/" + chart;
  const session = await open(source);
  try {
    assert.deepEqual((await compareOpcPackages(source, candidate, { profile: "opc-xml-v1" })).differences.map(item => item.part),
      [part, "/ppt/slides/slide1.xml"]);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses } = prepared.plan.report;
    const prefix = "/c:chartSpace[1]/c:chart[1]/c:plotArea[1]/c:lineChart[1]";
    assert.deepEqual(losses.slice(0, 3).map(loss => [loss.feature, loss.source]), [
      ["rebuild.chart-series.trendline", { part, path: prefix + "/c:ser[1]/c:trendline[1]", sourceObjectId: "0" }],
      ["rebuild.chart-series.trendline", { part, path: prefix + "/c:ser[1]/c:trendline[2]", sourceObjectId: "0" }],
      ["rebuild.chart-series.trendline", { part, path: prefix + "/c:ser[2]/c:trendline[1]", sourceObjectId: "1" }],
    ]);
    assert.deepEqual(losses.slice(3).map(loss => loss.feature), ["rebuild.shape-effect.softEdge", "rebuild.package-serialization"]);
    assert.equal(new Set(losses.map(loss => loss.key)).size, losses.length);
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: losses.filter((_, index) => index !== 1).map(loss => loss.id) }),
      { code: "save-loss-consent-mismatch" });
    const saved = await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) });
    assert.deepEqual(saved.bytes, candidate);
    assert.deepEqual(readGeneratedZip(saved.bytes).get(workbook), readGeneratedZip(source).get(workbook));

    const [slide] = session.document.slides;
    const [sourceChart] = slide.elements;
    slide.replaceElement(sourceChart.id, {
      ...sourceChart,
      series: [...sourceChart.series].reverse().map((series, index) => ({ ...series, values: index === 0 ? [7, 8, 9] : [11, 12, 13] })),
    });
    const edited = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edited.status, "ready", JSON.stringify(edited.report?.diagnostics.at(-1)));
    assert.deepEqual(edited.plan.report.losses.map(loss => loss.key), losses.map(loss => loss.key));
    const editedOutput = await session.save(edited.plan, { acceptLossIds: edited.plan.report.losses.map(loss => loss.id) });
    const editedParts = readGeneratedZip(editedOutput.bytes);
    const chartXml = editedParts.get(chart).toString();
    assert.doesNotMatch(chartXml, /<c:trendline\b/);
    assert.deepEqual(Array.from(chartXml.matchAll(/<c:val>.*?<c:pt idx="0"><c:v>([^<]+)<\/c:v>/g), match => match[1]), ["7", "11"]);
    const sheet = readGeneratedZip(editedParts.get(workbook)).get("xl/worksheets/sheet1.xml").toString();
    assert.match(sheet, /<c r="B2"><v>7<\/v><\/c>/);
    assert.match(sheet, /<c r="C2"><v>11<\/v><\/c>/);
    const reopened = await open(editedOutput.bytes);
    try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild locates trendlines in each admitted classic chart family", async () => {
  for (const [family, fit, name] of [
    ["area", "log", "logarithmic"],
    ["bar", "exp", "exponential"],
    ["bubble", "power", "power"],
    ["scatter", "linear", "linear"],
  ]) {
    const { candidate, xml, packWithChart } = await rebuildTrendlineFixture(family);
    const session = await open(packWithChart(xml.replace('val="linear"', `val="${fit}"`)));
    try {
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
      const { losses } = prepared.plan.report;
      const trendlines = losses.filter(loss => loss.feature === "rebuild.chart-series.trendline");
      assert.equal(trendlines.length, 3, family);
      assert.ok(trendlines[0].reason.includes(name), family);
      assert.ok(trendlines[0].source.path.includes(`/c:${family}Chart[1]/c:ser[1]/`), family);
      assert.deepEqual((await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) })).bytes, candidate, family);
    } finally { session.dispose(); }
  }
});

test("trendline loss consent cannot hide auxiliary payloads or changes to chart data dependencies", async () => {
  const { candidate, chart, workbook, xml, packWithChart } = await rebuildTrendlineFixture();
  const parts = readGeneratedZip(candidate);
  const bookParts = readGeneratedZip(parts.get(workbook));
  const bookTypes = bookParts.get("[Content_Types].xml");
  bookParts.delete("[Content_Types].xml");
  bookParts.set("xl/retained.xml", "<retained/>");
  const workbookWithPayload = pack(Object.fromEntries(bookParts), bookTypes);
  const relationshipsPart = "ppt/charts/_rels/chart1.xml.rels";
  const modifiedRelationships = parts.get(relationshipsPart).toString().replace("</Relationships>",
    '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.test/asset.png" TargetMode="External"/></Relationships>');
  for (const [label, source, expectedPart] of [
    ["unsupported trendline label", packWithChart(xml.replace("</c:trendline>", "<c:trendlineLbl><c:layout/></c:trendlineLbl></c:trendline>")), chart],
    ["unknown trendline attribute", packWithChart(xml.replace("<c:trendline>", '<c:trendline hidden="1">')), chart],
    ["invalid polynomial order", packWithChart(xml.replace('<c:order val="2"/></c:trendline>', '<c:order val="7"/></c:trendline>')), chart],
    ["nonfinite extrapolation", packWithChart(xml.replace('val="1.5"', 'val="INF"')), chart],
    ["unmodeled adjacent chart data", packWithChart(xml.replace('<c:ptCount val="3"/>', '<c:ptCount val="3"/><!--retain chart cache-->')), chart],
    ["extra workbook payload", packWithChart(xml, [[workbook, workbookWithPayload]]), workbook],
    ["extra chart relationship", packWithChart(xml, [[relationshipsPart, modifiedRelationships]]), relationshipsPart],
  ]) {
    const session = await open(source);
    try {
      const prepared = await session.prepareSave({ mode: "rebuild" });
      assert.equal(prepared.status, "blocked", label);
      assert.deepEqual(prepared.report.losses, [], label);
      assert.equal(prepared.report.diagnostics.at(-1).source.part, "/" + expectedPart, label);
    } finally { session.dispose(); }
  }
});

test("structural rebuild maps slide and drawing IDs while preserving slide links and attached connectors", async () => {
  const document = createPresentation();
  const first = document.addSlide({ id: "first" });
  const second = document.addSlide({ id: "second" });
  document.addSlide({ id: "remove-me" });
  first.addElement({ id: "one", name: "One", type: "shape", shape: "rect", box: { x: 20, y: 20, width: 100, height: 60 }, action: { type: "slide", slideId: second.id } });
  first.addElement({ id: "two", name: "Two", type: "shape", shape: "rect", box: { x: 200, y: 20, width: 100, height: 60 } });
  first.addElement({ id: "edge", name: "Edge", type: "connector", start: { elementId: "one", anchor: "right" }, end: { elementId: "two", anchor: "left" } });
  const source = await generatePptx(document, { connectorMode: "native" });
  const session = await open(source.bytes);
  try {
    const [originalFirst, originalSecond, removed] = session.document.slides;
    const [one, two, edge] = originalFirst.elements;
    session.document.removeSlide(removed.id);
    session.document.moveSlide(originalSecond.id, 0);
    session.document.insertSlide(1, { id: "new-intro" });
    originalFirst.moveElement(two.id, 0);
    const requested = normalizePresentation(session.document);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report));
    const mappings = prepared.plan.report.rebuildIdentities;
    assert.deepEqual(mappings.filter(item => item.kind === "slide"), [
      { kind: "slide", requestedId: originalSecond.id, outputId: "source-slide-256" },
      { kind: "slide", requestedId: "new-intro", outputId: "source-slide-257" },
      { kind: "slide", requestedId: originalFirst.id, outputId: "source-slide-258" },
    ]);
    const plan = await session.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(item => item.id) });
    const reopened = await open(plan.bytes);
    try {
      const [target, , slide] = reopened.document.slides;
      const [outputTwo, outputOne, outputEdge] = slide.elements;
      assert.deepEqual(mappings.filter(item => item.kind === "element"), [
        { kind: "element", slideId: originalFirst.id, requestedId: two.id, outputId: outputTwo.id },
        { kind: "element", slideId: originalFirst.id, requestedId: one.id, outputId: outputOne.id },
        { kind: "element", slideId: originalFirst.id, requestedId: edge.id, outputId: outputEdge.id },
      ]);
      assert.equal(outputOne.action.slideId, target.id);
      assert.equal(outputEdge.start.elementId, outputOne.id);
      assert.equal(outputEdge.end.elementId, outputTwo.id);
      const limits = { maxSnapshotValues: 100000, maxSaveChanges: 100 };
      const wrongLink = normalizePresentation(reopened.document);
      wrongLink.slides[2].elements[1].action.slideId = wrongLink.slides[1].id;
      assert.equal(await verifyRebuildIdentities(requested, wrongLink, limits, async () => {}), undefined);
      const wrongConnector = normalizePresentation(reopened.document);
      wrongConnector.slides[2].elements[2].start.elementId = outputTwo.id;
      assert.equal(await verifyRebuildIdentities(requested, wrongConnector, limits, async () => {}), undefined);
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild verifies shared image references despite asset encounter order changing", async () => {
  const session = await open(await rebuildAssetFixture());
  try {
    const [first, second] = session.document.slides;
    const [shared, other] = session.document.assets;
    session.document.moveSlide(second.id, 0);
    const requested = normalizePresentation(session.document);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    assert.deepEqual(prepared.plan.report.rebuildIdentities.filter(item => item.kind === "asset"), [
      { kind: "asset", requestedId: shared.id, outputId: other.id },
      { kind: "asset", requestedId: other.id, outputId: shared.id },
    ]);
    const output = await session.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
    const reopened = await open(output.bytes);
    try {
      assert.equal(reopened.document.slides[0].elements[0].assetId, shared.id);
      assert.equal(reopened.document.slides[0].elements[1].assetId, other.id);
      assert.equal(reopened.document.slides[1].elements[0].assetId, other.id);
      assert.deepEqual(reopened.document.getAsset(other.id).source, shared.source);
      assert.deepEqual(reopened.document.getAsset(shared.id).source, other.source);
      const limits = { maxSnapshotValues: 100000, maxSaveChanges: 100 };
      const wrongPayload = normalizePresentation(reopened.document);
      wrongPayload.assets[0].source = structuredClone(wrongPayload.assets[1].source);
      assert.equal(await verifyRebuildIdentities(requested, wrongPayload, limits, async () => {}), undefined);

      const matchingPayloads = structuredClone(requested);
      matchingPayloads.assets[1] = { ...matchingPayloads.assets[0], id: other.id };
      const matchingOutput = normalizePresentation(reopened.document);
      matchingOutput.assets[0] = { ...matchingOutput.assets[1], id: shared.id };
      assert.ok(await verifyRebuildIdentities(matchingPayloads, structuredClone(matchingOutput), limits, async () => {}));
      matchingOutput.slides[1].elements[0].assetId = matchingOutput.slides[0].elements[0].assetId;
      assert.equal(await verifyRebuildIdentities(matchingPayloads, matchingOutput, limits, async () => {}), undefined);
    } finally { reopened.dispose(); }
    assert.equal(session.document.slides[1].id, first.id);
    assert.deepEqual(session.document.assets.map(asset => asset.id), [shared.id, other.id]);
  } finally { session.dispose(); }
});

test("rebuild preserves shared embedded audio, video, and posters while reporting explicit MIME hints", async () => {
  const { source, candidate, slide } = await rebuildMediaFixture();
  const sourceParts = readGeneratedZip(source);
  const session = await importPptx(source, rebuildMediaOptions);
  try {
    assert.deepEqual((await compareOpcPackages(source, candidate, { profile: "opc-xml-v1" })).differences.map(item => item.part), ["/" + slide]);
    const baseline = await importPptx(candidate, rebuildMediaOptions);
    try {
      const unmodified = await baseline.prepareSave({ mode: "rebuild" });
      assert.equal(unmodified.status, "ready");
      assert.deepEqual(unmodified.plan.report.losses, []);
      assert.deepEqual((await baseline.save(unmodified.plan)).bytes, candidate);
    } finally { baseline.dispose(); }

    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses, diagnostics } = prepared.plan.report;
    const hintLosses = losses.filter(loss => loss.feature === "rebuild.media.content-type-hint");
    assert.equal(hintLosses.length, 4);
    assert.equal(new Set(hintLosses.map(loss => loss.key)).size, 4);
    const media = [...session.report.videoSources, ...session.report.audioSources]
      .filter(item => item.declaration === "videoFile" || item.declaration === "audioFile");
    for (const [index, loss] of hintLosses.entries()) {
      const { source: at } = media[index];
      assert.deepEqual(loss.source, { part: at.part, path: at.path + "/@contentType", sourceObjectId: at.sourceObjectId, relationshipId: at.relationshipId });
    }
    assert.equal(diagnostics.filter(item => item.code === "rebuild-audio-playback-unverified").length, 2);
    assert.equal(diagnostics.filter(item => item.code === "rebuild-video-playback-unverified").length, 2);
    assert.equal(losses.at(-1).feature, "rebuild.package-serialization");
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: losses.slice(1).map(loss => loss.id) }), { code: "save-loss-consent-mismatch" });
    assert.deepEqual((await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) })).bytes, candidate);

    const [owner] = session.document.slides;
    const audio = owner.elements.filter(element => element.type === "audio"), video = owner.elements.filter(element => element.type === "video");
    assert.equal(audio[0].audioAssetId, audio[1].audioAssetId);
    assert.equal(video[0].videoAssetId, video[1].videoAssetId);
    owner.replaceElement(video[0].id, { ...video[0], box: { ...video[0].box, x: video[0].box.x + 12 } });
    const edited = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edited.status, "ready", JSON.stringify(edited.report?.diagnostics.at(-1)));
    assert.deepEqual(edited.plan.report.losses.map(loss => loss.key), losses.map(loss => loss.key));
    const output = await session.save(edited.plan, { acceptLossIds: edited.plan.report.losses.map(loss => loss.id) });
    const outputParts = readGeneratedZip(output.bytes);
    for (const [name, payload] of sourceParts) {
      if (name.startsWith("ppt/media/") || name === "ppt/slides/_rels/slide1.xml.rels") assert.deepEqual(outputParts.get(name), payload, name);
    }
    const reopened = await importPptx(output.bytes, rebuildMediaOptions);
    try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild rejects mismatched media hints, unmodeled extensions and changed companion references", async () => {
  const { source, slide, xml, packWithMedia } = await rebuildMediaFixture();
  for (const [label, input, options] of [
    ["without media projection", source, { projection: "content" }],
    ["wrong MIME hint", packWithMedia(xml.replace('contentType="video/mp4"', 'contentType="video/webm"')), rebuildMediaOptions],
    ["different WAVE MIME spelling", packWithMedia(xml.replace('contentType="audio/x-wav"', 'contentType="audio/wav"')), rebuildMediaOptions],
    ["unsupported media metadata", packWithMedia(xml.replace('contentType="audio/x-wav"/>', 'contentType="audio/x-wav"><a:extLst/></a:audioFile>')), rebuildMediaOptions],
    ["altered companion", packWithMedia(xml.replace(/(<p14:media [^>]* r:embed=")rId\d+/, "$1missing")), rebuildMediaOptions],
  ]) {
    const session = await importPptx(input, options);
    try {
      const result = await session.prepareSave({ mode: "rebuild" });
      assert.equal(result.status, "blocked", label);
      assert.deepEqual(result.report.losses, [], label);
      if (label !== "without media projection") assert.ok(result.report.diagnostics.some(item => item.source?.part === "/" + slide), label);
    } finally { session.dispose(); }
  }
});

test("rebuild resolves poster and media identities after mixed playback objects are reordered", async () => {
  const { source } = await rebuildMediaFixture();
  const session = await importPptx(source, rebuildMediaOptions);
  try {
    const [slide] = session.document.slides;
    const last = slide.elements.at(-1);
    slide.removeElement(last.id);
    slide.insertElement(0, last);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses, rebuildIdentities } = prepared.plan.report;
    const ids = new Map(rebuildIdentities.filter(item => item.kind === "asset").map(item => [item.requestedId, item.outputId]));
    assert.ok(ids.has(last.posterAssetId));
    const saved = await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) });
    const reopened = await importPptx(saved.bytes, rebuildMediaOptions);
    try {
      const output = reopened.document.slides[0].elements;
      assert.deepEqual(output.map(element => element.type), ["audio", "video", "video", "audio"]);
      for (const [index, expected] of slide.elements.entries()) {
        const mediaField = expected.type === "audio" ? "audioAssetId" : "videoAssetId";
        for (const field of [mediaField, "posterAssetId"]) {
          const expectedId = expected[field], actualId = output[index][field];
          assert.equal(actualId, ids.get(expectedId) ?? expectedId);
          assert.deepEqual(reopened.document.getAsset(actualId).source, session.document.getAsset(expectedId).source);
        }
        assert.equal(output[index].playbackStart, expected.playbackStart);
      }
      for (const sources of [reopened.report.audioSources, reopened.report.videoSources]) {
        assert.equal(sources.filter(item => item.companionStatus === "same-part").length, 2);
      }
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("the file adapter captures media projection options and publishes a verified media rebuild", async t => {
  const { source, candidate } = await rebuildMediaFixture();
  const directory = await mkdtemp(join(tmpdir(), "pptkit-rebuild-media-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const input = join(directory, "source.pptx"), output = join(directory, "output.pptx");
  await writeFile(input, source);
  const options = { ...rebuildMediaOptions };
  const imported = importPptxFile(input, options);
  delete options.audioProjection;
  delete options.videoProjection;
  const { session } = await imported;
  try {
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready");
    await assert.rejects(writePptxFile(session, prepared.plan, output, { mode: "create" }), { code: "save-loss-consent-mismatch" });
    await writePptxFile(session, prepared.plan, output, { mode: "create", acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
    assert.deepEqual(new Uint8Array(await readFile(output)), candidate);
  } finally { session.dispose(); }
});

test("an admitted media playback diagnostic cannot mask another exporter warning", async () => {
  const { source } = await rebuildMediaFixture();
  const session = await importPptx(source, rebuildMediaOptions);
  try {
    const [slide] = session.document.slides;
    const poster = session.document.assets.find(asset => asset.kind === "image");
    slide.addElement({
      type: "image", assetId: poster.id, box: { x: 0, y: 0, width: 100, height: 50 }, fit: "crop",
      crop: { left: 0.500003, right: 0.499996, top: 0, bottom: 0 },
    });
    const output = await generatePptx(session.document, { audioMode: "wave-pcm-v1", videoMode: "iso-bmff-v1" });
    assert.ok(output.warnings.some(warning => warning.code === "image-crop-quantized-empty"));
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "blocked");
    assert.equal(prepared.report.diagnostics.at(-1).code, "rebuild-candidate-unverified");
  } finally { session.dispose(); }
});

test("rebuild inventories authored stages and binds static output consent to the complete authored snapshot", async () => {
  const { source, timeline } = await rebuildAuthoredTimelineFixture();
  const session = await open(source);
  try {
    const [slide] = session.document.slides;
    const before = normalizePresentation(session.document);
    slide.setEventTimeline(timeline);
    const pending = normalizePresentation(session.document);
    assert.equal((await session.prepareSave({ mode: "no-op" })).status, "blocked");
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses } = prepared.plan.report;
    assert.deepEqual(losses.map(({ feature, slideId, elementId, stageId, documentPath, source }) => [feature, slideId, elementId, stageId, documentPath, source]), [
      ["rebuild.authored-event-timeline.stage", slide.id, slide.elements[0].id, "entrance", "slides.0.eventTimeline.stages.0", undefined],
      ["rebuild.authored-event-timeline.stage", slide.id, slide.elements[0].id, "follow-up", "slides.0.eventTimeline.stages.1", undefined],
    ]);
    assert.equal(new Set(losses.map(loss => loss.key)).size, 2);
    assert.deepEqual(normalizePresentation(session.document), pending);
    const ids = losses.map(loss => loss.id);
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: ids.slice(1) }), { code: "save-loss-consent-mismatch" });
    const saved = await session.save(prepared.plan, { acceptLossIds: ids });
    assert.deepEqual(saved.bytes, source);
    const reopened = await open(saved.bytes);
    try { assert.deepEqual(normalizePresentation(reopened.document), before); }
    finally { reopened.dispose(); }
    assert.deepEqual(normalizePresentation(session.document), pending);

    const changed = structuredClone(timeline);
    changed.stages[1].timing.durationMs = 48;
    slide.setEventTimeline(changed);
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: ids }), { code: "save-snapshot-stale" });
    const next = await session.prepareSave({ mode: "rebuild" });
    assert.equal(next.status, "ready");
    assert.deepEqual(next.plan.report.losses.map(loss => loss.key), losses.map(loss => loss.key));
    await assert.rejects(session.save(next.plan, { acceptLossIds: ids }), { code: "save-loss-consent-mismatch" });
    assert.deepEqual((await session.save(next.plan, { acceptLossIds: next.plan.report.losses.map(loss => loss.id) })).bytes, source);

    session.document.insertSlide(0, { id: "intro" });
    const renumbered = await session.prepareSave({ mode: "rebuild" });
    assert.equal(renumbered.status, "ready");
    const renumberedLosses = renumbered.plan.report.losses.filter(loss => loss.stageId !== undefined);
    assert.deepEqual(renumberedLosses.map(loss => loss.key), losses.map(loss => loss.key));
    assert.deepEqual(renumberedLosses.map(loss => loss.documentPath), ["slides.1.eventTimeline.stages.0", "slides.1.eventTimeline.stages.1"]);
    assert.ok(renumbered.plan.report.rebuildIdentities.some(item => item.kind === "slide" && item.requestedId === slide.id));
  } finally { session.dispose(); }
});

test("rebuild inventories an empty authored timeline and verifies unrelated edits on the static candidate", async () => {
  const { source } = await rebuildFixture();
  const session = await open(source);
  try {
    const [slide] = session.document.slides;
    slide.setEventTimeline({ stages: [] });
    session.document.setMetadata({ ...session.document.metadata, title: "Static rebuild" });
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses } = prepared.plan.report;
    assert.deepEqual(losses.map(loss => loss.feature), ["rebuild.isolated-part", "rebuild.authored-event-timeline", "rebuild.package-serialization"]);
    assert.equal(losses[1].documentPath, "slides.0.eventTimeline");
    assert.equal(losses[1].slideId, slide.id);
    assert.equal(losses[1].stageId, undefined);
    const output = await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) });
    const reopened = await open(output.bytes);
    try {
      assert.equal(reopened.document.metadata.title, "Static rebuild");
      assert.equal(reopened.document.slides[0].eventTimeline, undefined);
      assert.deepEqual(reopened.document.slides[0].elements, slide.elements);
    } finally { reopened.dispose(); }
    assert.deepEqual(slide.eventTimeline, { stages: [] });
  } finally { session.dispose(); }
});

test("an authored timeline omission cannot authorize dropping unrelated PowerPoint timing", async () => {
  const { parts, types } = await rebuildFixture();
  const { timeline } = await rebuildAuthoredTimelineFixture();
  const slidePart = "ppt/slides/slide1.xml";
  parts.set(slidePart, parts.get(slidePart).toString().replace("</p:sld>", nativeTimingSpecimen("fade-in", 2) + "</p:sld>"));
  const source = pack(Object.fromEntries(parts), types);
  const session = await open(source);
  try {
    const [slide] = session.document.slides;
    assert.equal(slide.eventTimeline, undefined);
    const noOp = await session.prepareSave({ mode: "no-op" });
    assert.equal(noOp.status, "ready");
    assert.deepEqual(Buffer.from((await session.save(noOp.plan)).bytes), Buffer.from(source));
    slide.setEventTimeline(timeline);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "blocked");
    assert.deepEqual(prepared.report.losses, []);
    assert.equal(prepared.report.diagnostics.at(-1).source.part, "/" + slidePart);
  } finally { session.dispose(); }
});

test("authored timelines consume the rebuild loss budget without holding a plan reservation", async () => {
  const { source, timeline } = await rebuildAuthoredTimelineFixture();
  const maxSaveChanges = 128;
  const session = await open(source, { maxSaveChanges, maxLivePlans: 1 });
  try {
    const [slide] = session.document.slides;
    const [stage] = timeline.stages;
    slide.setEventTimeline({ stages: Array.from({ length: maxSaveChanges + 1 }, (_, index) => ({
      ...stage, id: `stage-${index}`, trigger: index ? { type: "after-previous" } : stage.trigger,
      timing: { ...stage.timing, id: `time-${index}` },
    })) });
    await assert.rejects(session.prepareSave({ mode: "rebuild" }), { code: "save-limit-exceeded", message: "Rebuild losses exceed maxSaveChanges." });
    slide.setEventTimeline();
    const recovered = await session.prepareSave({ mode: "rebuild" });
    assert.equal(recovered.status, "ready");
    assert.deepEqual(recovered.plan.report.losses, []);
  } finally { session.dispose(); }
});

test("authored stage omission preserves verified native media timing and its playback diagnostics", async () => {
  const { candidate } = await rebuildMediaFixture();
  const session = await importPptx(candidate, rebuildMediaOptions);
  try {
    const [slide] = session.document.slides;
    const video = slide.elements.find(element => element.type === "video");
    const timeline = { stages: [{ id: "foreground", target: { pageId: slide.id, elementId: video.id },
      trigger: { type: "enter" }, timing: { id: "duration", kind: "span", durationMs: 40 } }] };
    slide.setEventTimeline(timeline);
    await assert.rejects(generatePptx(session.document, { audioMode: "wave-pcm-v1", videoMode: "iso-bmff-v1" }),
      /video cannot share a slide with authored event timing/);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses, diagnostics } = prepared.plan.report;
    assert.deepEqual(losses.map(loss => [loss.feature, loss.stageId]), [["rebuild.authored-event-timeline.stage", "foreground"]]);
    assert.equal(diagnostics.filter(item => item.code === "rebuild-audio-playback-unverified").length, 2);
    assert.equal(diagnostics.filter(item => item.code === "rebuild-video-playback-unverified").length, 2);
    assert.deepEqual((await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) })).bytes, candidate);
    assert.deepEqual(slide.eventTimeline, timeline);
  } finally { session.dispose(); }
});

test("rebuild retains native section GUIDs through reordering, membership edits and numbering", async () => {
  const { source, guids } = await rebuildSectionFixture();
  const session = await importPptx(source, rebuildSectionOptions);
  try {
    const initial = await session.prepareSave({ mode: "rebuild" });
    assert.equal(initial.status, "ready", JSON.stringify(initial.report?.diagnostics.at(-1)));
    assert.deepEqual(initial.plan.report.losses, []);
    assert.deepEqual((await session.save(initial.plan)).bytes, source);

    const [opening, empty, closing] = session.document.sections;
    const [one, two, three] = session.document.slides;
    const added = session.document.addSlide({ id: "new-slide" });
    session.document.setSectionStructure([three.id, two.id, one.id, added.id], [
      { ...closing, name: "Renamed", slideIds: [three.id] },
      empty,
      { ...opening, slideIds: [two.id, one.id] },
      { id: "new-section", slideIds: [added.id] },
    ]);
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses, rebuildIdentities } = prepared.plan.report;
    assert.deepEqual(losses.map(loss => loss.feature), ["rebuild.section-name-materialized", "rebuild.package-serialization"]);
    assert.equal(losses[0].documentPath, "sections.3.name");
    assert.equal(prepared.plan.report.diagnostics.at(-1).code, "rebuild-section-name-materialized");
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: [losses[1].id] }), { code: "save-loss-consent-mismatch" });
    assert.equal(session.document.sections[3].name, undefined);
    assert.deepEqual(rebuildIdentities.filter(item => item.kind === "section"), [
      { kind: "section", requestedId: closing.id, outputId: "source-section-1" },
      { kind: "section", requestedId: opening.id, outputId: "source-section-3" },
      { kind: "section", requestedId: "new-section", outputId: "source-section-4" },
    ]);
    const output = await session.save(prepared.plan, { acceptLossIds: losses.map(loss => loss.id) });
    const native = (await inspectPptx(output.bytes)).sectionList.sections;
    assert.deepEqual(native.map(section => [section.name, section.slides.map(slide => slide.id)]), [
      ["Renamed", [256]], ["Empty", []], ["Repeated", [257, 258]], ["", [259]],
    ]);
    assert.deepEqual(native.slice(0, 3).map(section => section.id), [guids[2], guids[1], guids[0]]);
    assert.ok(native[3].id && !guids.includes(native[3].id));

    const reopened = await importPptx(output.bytes, rebuildSectionOptions);
    try {
      reopened.document.setSectionStructure(reopened.document.slides.map(slide => slide.id), undefined);
      const removed = await reopened.prepareSave({ mode: "rebuild" });
      assert.equal(removed.status, "ready", JSON.stringify(removed.report?.diagnostics.at(-1)));
      const noSections = await reopened.save(removed.plan, { acceptLossIds: removed.plan.report.losses.map(loss => loss.id) });
      assert.equal((await inspectPptx(noSections.bytes)).sectionList, undefined);
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("rebuild verifies new sections from an unsectioned source and rejects unmodeled native section data", async () => {
  const { candidate: unsectioned } = await rebuildFixture();
  const fresh = await open(unsectioned);
  try {
    fresh.document.setSections([{ id: "authored-group", name: "Group", slideIds: [fresh.document.slides[0].id] }]);
    const prepared = await fresh.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const output = await fresh.save(prepared.plan, { acceptLossIds: prepared.plan.report.losses.map(loss => loss.id) });
    assert.equal((await inspectPptx(output.bytes)).sectionList.sections[0].name, "Group");
  } finally { fresh.dispose(); }

  const { source } = await rebuildSectionFixture();
  const parts = readGeneratedZip(source), types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const main = "ppt/presentation.xml";
  parts.set(main, parts.get(main).toString().replace("</p14:section>",
    '<p14:extLst><p:ext uri="urn:source"><v:data xmlns:v="urn:vendor"/></p:ext></p14:extLst></p14:section>'));
  const withExtension = await importPptx(pack(Object.fromEntries(parts), types), rebuildSectionOptions);
  try {
    const prepared = await withExtension.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "blocked");
    assert.deepEqual(prepared.report.losses, []);
    assert.equal(prepared.report.diagnostics.at(-1).source.part, "/" + main);
  } finally { withExtension.dispose(); }
});

test("native section GUID overrides are captured before export and reject unrelated identities and collisions", async () => {
  const { document, overrides, guids } = await rebuildSectionFixture();
  const mutable = overrides.map(item => ({ ...item }));
  const pending = generatePptx(document, { sectionGuidOverrides: mutable });
  mutable[0].guid = guids[1];
  assert.deepEqual((await inspectPptx((await pending).bytes)).sectionList.sections.map(section => section.id), guids);
  await assert.rejects(generatePptx(document, { sectionGuidOverrides: mutable }), /GUID collision/);
  await assert.rejects(generatePptx(document, { sectionGuidOverrides: [{ sectionId: "unrelated", guid: guids[0] }] }), TypeError);
  await assert.rejects(generatePptx(document, { sectionGuidOverrides: [{ sectionId: "opening", guid: "{invalid}" }] }), TypeError);
  const defaultExport = (await inspectPptx((await generatePptx(document)).bytes)).sectionList.sections;
  await assert.rejects(generatePptx(document, { sectionGuidOverrides: [{ sectionId: "opening", guid: defaultExport[1].id }] }), /GUID collision/);
});

test("rebuild rejects interleaved membership and GUID reuse by a replacement section", async () => {
  const { document, overrides } = await rebuildSectionFixture();
  const [opening, empty, closing] = document.sections;
  const replacement = { ...opening, id: "replacement" };
  document.setSections([replacement, empty, closing]);
  const replacementGuid = (await inspectPptx((await generatePptx(document)).bytes)).sectionList.sections[0].id;
  document.setSections([opening, empty, closing]);
  const { bytes: source } = await generatePptx(document, {
    sectionGuidOverrides: overrides.map((entry, index) => index === 0 ? { ...entry, guid: replacementGuid } : entry),
  });
  const session = await importPptx(source, rebuildSectionOptions);
  try {
    const [sourceOpening, sourceEmpty, sourceClosing] = session.document.sections;
    const [one, two, three] = session.document.slides;
    session.document.setSections([
      { ...sourceOpening, slideIds: [one.id, three.id] }, sourceEmpty, { ...sourceClosing, slideIds: [two.id] },
    ]);
    const interleaved = await session.prepareSave({ mode: "rebuild" });
    assert.equal(interleaved.status, "blocked");
    assert.deepEqual(interleaved.report.losses, []);

    session.document.setSections([{ ...sourceOpening, id: replacement.id }, sourceEmpty, sourceClosing]);
    const collision = await session.prepareSave({ mode: "rebuild" });
    assert.equal(collision.status, "blocked");
    assert.deepEqual(collision.report.losses, []);
    assert.match(collision.report.diagnostics.at(-1).message, /native section GUID differs/);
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

test("rebuild releases a cancelled or disposed operation even when a caller intercepts abort", async () => {
  const { source, candidate } = await rebuildFixture();
  for (const action of ["abort", "dispose"]) {
    const session = await open(source, { maxLivePlans: 1 });
    try {
      const controller = new AbortController(), { signal } = controller;
      if (action === "abort") signal.addEventListener("abort", event => event.stopImmediatePropagation(), { once: true });
      const add = signal.addEventListener.bind(signal);
      signal.addEventListener = (...args) => {
        add(...args);
        // Interrupt after the initial snapshot yield, while diagnostics are running.
        queueMicrotask(() => action === "abort" ? controller.abort() : session.dispose());
      };
      await assert.rejects(session.prepareSave({ mode: "rebuild", signal }), {
        code: action === "abort" ? "operation-aborted" : "session-disposed",
      });
      assert.equal(getEventListeners(signal, "abort").length, 0);
      if (action === "dispose") continue;
      const retry = await session.prepareSave({ mode: "rebuild" });
      assert.equal(retry.status, "ready");
      const acceptLossIds = retry.plan.report.losses.map(loss => loss.id);
      assert.ok(acceptLossIds.length);
      assert.deepEqual((await session.save(retry.plan, { acceptLossIds })).bytes, candidate);
    } finally { session.dispose(); }
  }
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
  await writeFile(target, source);
  await assert.rejects(writePptxFile(session, prepared.plan, target, { mode: "create", acceptLossIds: accepted }), { code: "file-target-exists" });
  assert.deepEqual(await readFile(target), Buffer.from(source));
  await rm(target);
  await assert.rejects(writePptxFile(session, prepared.plan, target, { mode: "create" }), { code: "save-loss-consent-mismatch" });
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
    const noOp = await session.prepareSave({ mode: "no-op" });
    assert.equal(noOp.status, "ready");
    noOp.plan.dispose();
    session.document.setMetadata({ ...session.document.metadata, title: "Edited despite extra XML" });
    const edited = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edited.status, "blocked");
    assert.equal(edited.report.diagnostics.at(-1).source.part, "/" + slide);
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

test("rebuilding unnamed sections accounts for each absent name without charging explicit empty names", async () => {
  const { source } = await rebuildSectionFixture();
  const session = await importPptx(source, rebuildSectionOptions);
  try {
    session.document.setSections(session.document.sections.map(({ id, slideIds }, index) => ({ id, slideIds, ...(index === 1 ? { name: "" } : {}) })));
    const plan = await session.prepareSave({ mode: "rebuild" });
    assert.equal(plan.status, "ready");
    const losses = plan.plan.report.losses;
    assert.deepEqual(losses.filter(l => l.feature === "rebuild.section-name-materialized").map(l => l.documentPath), ["sections.0.name", "sections.2.name"]);
    assert.equal(new Set(losses.map(l => l.key)).size, losses.length);
    const output = await session.save(plan.plan, { acceptLossIds: losses.map(l => l.id) });
    const reopened = await importPptx(output.bytes, rebuildSectionOptions);
    try {
      assert.deepEqual(reopened.document.sections.map(s => s.name), ["", "", ""]);
      const next = await reopened.prepareSave({ mode: "rebuild" });
      assert.equal(next.status, "ready");
      assert.deepEqual(next.plan.report.losses, []);
      assert.deepEqual(next.plan.report.diagnostics.filter(d => d.code !== "rebuild-source-observation").map(d => d.code), Array(3).fill("rebuild-section-name-empty"));
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

const legacySectionFile = name => readFile(new URL(`../../../tests/fixtures/legacy-section-rebuild/${name}.pptx`, import.meta.url));

test("legacy section repair verifies the exact two missing attributes and requires per-section consent", async () => {
  const source = await legacySectionFile("legacy"), expected = await legacySectionFile("repaired");
  const main = "ppt/presentation.xml", before = readGeneratedZip(source), after = readGeneratedZip(expected);
  assert.deepEqual([...before.keys()], [...after.keys()]);
  for (const [key, bytes] of before) {
    if (key !== main) assert.deepEqual(after.get(key), bytes);
    else assert.equal(after.get(key).toString(), bytes.toString().replaceAll(/(<p14:section id="[^"]+")>/g, '$1 name="">'));
  }
  const comparison = await compareOpcPackages(source, expected, { profile: "opc-xml-v1" });
  assert.deepEqual(comparison.differences.map(d => [d.part, d.code]), [["/" + main, "xml-changed"]]);
  const legacy = await inspectPptx(source);
  const session = await importPptx(source, rebuildSectionOptions);
  try {
    const noop = await session.prepareSave({ mode: "no-op" });
    assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), source);
    noop.plan.dispose();
    const prepared = await session.prepareSave({ mode: "rebuild" });
    assert.equal(prepared.status, "ready", JSON.stringify(prepared.report?.diagnostics.at(-1)));
    const { losses } = prepared.plan.report;
    assert.deepEqual(losses.map(l => l.feature), ["rebuild.section-name-materialized", "rebuild.section-name-materialized", "rebuild.package-serialization"]);
    assert.deepEqual(losses.slice(0, 2).map(l => [l.source, l.documentPath]),
      session.report.sectionSources.slice(0, 2).map(({ source }, index) => [source, `sections.${index}.name`]));
    assert.deepEqual(losses.slice(0, 2).map(l => l.source.sourceObjectId), legacy.sectionList.sections.slice(0, 2).map(s => s.id));
    await assert.rejects(session.save(prepared.plan, { acceptLossIds: losses.slice(1).map(l => l.id) }), { code: "save-loss-consent-mismatch" });
    const saved = await session.save(prepared.plan, { acceptLossIds: losses.map(l => l.id) });
    assert.deepEqual(Buffer.from(saved.bytes), expected);
    assert.deepEqual(session.document.sections.map(s => s.name), [undefined, undefined, "Repeated"]);
    const reopened = await importPptx(saved.bytes, rebuildSectionOptions);
    try {
      const repeat = await reopened.prepareSave({ mode: "rebuild" });
      assert.equal(repeat.status, "ready");
      assert.deepEqual(repeat.plan.report.losses, []);
      assert.deepEqual((await reopened.save(repeat.plan)).bytes, saved.bytes);
    } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});

test("legacy section repair keeps the original GUID binding after reordering and explicit renaming", async () => {
  const session = await importPptx(await legacySectionFile("legacy"), rebuildSectionOptions);
  try {
    const [first, empty, last] = session.document.sections;
    const initial = await session.prepareSave({ mode: "rebuild" });
    const originalKey = initial.plan.report.losses[1].key;
    initial.plan.dispose();
    session.document.setSections([empty, { ...first, name: "Opening" }, last]);
    const edit = await session.prepareSave({ mode: "rebuild" });
    assert.equal(edit.status, "ready", JSON.stringify(edit.report?.diagnostics.at(-1)));
    const { losses } = edit.plan.report;
    assert.deepEqual(losses.map(l => l.feature), ["rebuild.section-name-materialized", "rebuild.package-serialization"]);
    assert.deepEqual(losses[0].source, session.report.sectionSources[1].source);
    assert.equal(losses[0].key, originalKey);
    assert.equal(losses[0].documentPath, "sections.0.name");
    const saved = await session.save(edit.plan, { acceptLossIds: losses.map(l => l.id) });
    const inspected = await inspectPptx(saved.bytes);
    assert.deepEqual(inspected.sectionList.sections.map(s => s.name), ["", "Opening", "Repeated"]);
    assert.deepEqual(inspected.sectionList.sections.map(s => s.id), [1, 0, 2].map(i => session.report.sectionSources[i].source.sourceObjectId));
    session.document.setSections([{ ...empty, name: "Empty" }, { ...first, name: "Opening" }, last]);
    await assert.rejects(session.save(edit.plan, { acceptLossIds: losses.map(l => l.id) }), { code: "save-snapshot-stale" });
    const named = await session.prepareSave({ mode: "rebuild" });
    assert.equal(named.status, "ready");
    assert.deepEqual(named.plan.report.losses.map(l => l.feature), ["rebuild.package-serialization"]);
  } finally { session.dispose(); }
});

test("legacy section repair never masks extra XML, unbound identities or incompatible projection", async () => {
  const source = await legacySectionFile("legacy");
  const parts = readGeneratedZip(source), main = "ppt/presentation.xml", types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  const xml = parts.get(main).toString();
  for (const [input, options] of [
    [xml, { projection: "content", sectionProjection: "collection-v1" }],
    [xml, { projection: "content" }],
    [xml.replace(/<p14:section id="[^"]+">/, "<p14:section>"), rebuildSectionOptions],
    [xml.replace("</p14:section>", '<p14:extLst><p:ext uri="urn:extra"><x:state xmlns:x="urn:x" name=""/></p:ext></p14:extLst></p14:section>'), rebuildSectionOptions],
    [xml.replace("</p14:sectionLst>", "<!--unmodeled--></p14:sectionLst>"), rebuildSectionOptions],
    [xml.replace("</p:extLst>", '<p:ext uri="urn:extra"><x:state xmlns:x="urn:x"/></p:ext></p:extLst>'), rebuildSectionOptions],
    [xml.replace('<p14:sldId id="257"/><p14:sldId id="258"/>', '<p14:sldId id="258"/><p14:sldId id="257"/>'), rebuildSectionOptions],
  ]) {
    if (options === rebuildSectionOptions) assert.notEqual(input, xml);
    const bytes = pack({ ...Object.fromEntries(parts), [main]: input }, types);
    const session = await importPptx(bytes, options);
    try {
      const blocked = await session.prepareSave({ mode: "rebuild" });
      assert.equal(blocked.status, "blocked");
      assert.deepEqual(blocked.report.losses, []);
      const noop = await session.prepareSave({ mode: "no-op" });
      assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), Buffer.from(bytes));
    } finally { session.dispose(); }
  }
});

test("legacy section repair distinguishes existing empty names and retains package guards", async () => {
  const parts = readGeneratedZip(await legacySectionFile("legacy"));
  const types = parts.get("[Content_Types].xml"), main = "ppt/presentation.xml";
  parts.delete("[Content_Types].xml");
  const xml = parts.get(main).toString().replace(/(<p14:section id="[^"]+")>/, '$1 name="">');
  const source = pack({ ...Object.fromEntries(parts), [main]: xml }, types);
  const session = await importPptx(source, rebuildSectionOptions);
  try {
    const plan = await session.prepareSave({ mode: "rebuild" });
    assert.equal(plan.status, "ready");
    assert.deepEqual(plan.plan.report.losses.filter(l => l.feature === "rebuild.section-name-materialized").map(l => l.documentPath), ["sections.1.name"]);
    const result = await session.save(plan.plan, { acceptLossIds: plan.plan.report.losses.map(l => l.id) });
    assert.deepEqual(Buffer.from(result.bytes), await legacySectionFile("repaired"));
  } finally { session.dispose(); }

  const foreign = await readFile(new URL("../../../tests/fixtures/section-name-edges/absent-0.pptx", import.meta.url));
  const guarded = await importPptx(foreign, rebuildSectionOptions);
  try {
    const plan = await guarded.prepareSave({ mode: "rebuild" });
    assert.equal(plan.status, "blocked");
    assert.equal(plan.report.diagnostics.at(-1).source.part, "/[Content_Types].xml");
    assert.deepEqual(plan.report.losses, []);
  } finally { guarded.dispose(); }

  const bounded = await importPptx(source, { ...rebuildSectionOptions, sessionLimits: { maxSaveValidationWork: 1, maxLivePlans: 1 } });
  try {
    await assert.rejects(bounded.prepareSave({ mode: "rebuild" }), { code: "save-limit-exceeded" });
    const noop = await bounded.prepareSave({ mode: "no-op" });
    assert.equal(noop.status, "ready");
    assert.deepEqual(Buffer.from((await bounded.save(noop.plan)).bytes), Buffer.from(source));
  } finally { bounded.dispose(); }
});

test('verified rebuild changes structured keyword boundaries even when the aggregate stays equal', async t => {
  const keywordContent = { language: 'zh', segments: [{ kind: 'value', value: '甲' }, { kind: 'value', value: 'B', language: 'en' }] };
  const doc = createPresentation({ metadata: { keywordContent } });
  doc.addSlide();
  const bytes = (await generatePptx(doc)).bytes;
  const plain = await open(bytes);
  try { assert.equal((await plain.prepareSave({ mode: 'rebuild' })).status, 'blocked'); } finally { plain.dispose(); }
  const directory = await mkdtemp(join(tmpdir(), 'pptkit-keywords-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const file = join(directory, 'source.pptx');
  await writeFile(file, bytes);
  const options = { projection: 'content', keywordProjection: 'segments-v1' };
  const pending = importPptxFile(file, options);
  delete options.keywordProjection;
  const { session } = await pending;
  try {
    assert.deepEqual(session.document.metadata.keywordContent, keywordContent);
    const initial = await session.prepareSave({ mode: 'rebuild' });
    assert.equal(initial.status, 'ready', JSON.stringify(initial.report?.diagnostics.at(-1)));
    assert.deepEqual(initial.plan.report.diagnostics.filter(d => d.code.includes('keyword')).map(d => d.code), ['rebuild-keyword-content-compatibility']);
    assert.deepEqual((await session.save(initial.plan)).bytes, bytes);
    const edited = { language: 'zh', segments: [{ kind: 'value', value: '甲B', language: '' }] };
    session.document.setMetadata({ ...session.document.metadata, keywordContent: edited });
    const plan = await session.prepareSave({ mode: 'rebuild' });
    assert.equal(plan.status, 'ready', JSON.stringify(plan.report?.diagnostics.at(-1)));
    assert.deepEqual(plan.plan.report.diagnostics.filter(d => d.code.includes('keyword')).map(d => d.code), ['rebuild-keyword-content-compatibility']);
    assert.deepEqual(plan.plan.report.losses.map(loss => loss.feature), ['rebuild.package-serialization']);
    const saved = await session.save(plan.plan, { acceptLossIds: plan.plan.report.losses.map(loss => loss.id) });
    const reopened = await importPptx(saved.bytes, { projection: 'structure', keywordProjection: 'segments-v1' });
    try { assert.deepEqual(reopened.document.metadata.keywordContent, edited); } finally { reopened.dispose(); }
  } finally { session.dispose(); }
});
