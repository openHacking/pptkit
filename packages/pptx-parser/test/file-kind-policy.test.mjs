import assert from "node:assert/strict";
import test from "node:test";
import { importPptx, inspectPresentationPackage, inspectPptx } from "../dist/index.js";
import { encodeMetadata, metadataFixture } from "./metadata-fixture.mjs";
import { contentTypes, pack } from "./opc-fixture.mjs";

const main = "deck/main.data";
const fileKinds = [
  ["presentation", false, "pptx"],
  ["template", false, "potx"],
  ["slideshow", false, "ppsx"],
  ["presentation", true, "pptm"],
  ["template", true, "potm"],
  ["slideshow", true, "ppsm"],
];
const mime = (kind, macro) => macro
  ? `application/vnd.ms-powerpoint.${kind}.macroEnabled.main+xml`
  : `application/vnd.openxmlformats-officedocument.presentationml.${kind}.main+xml`;
const located = (code, extension) => ({
  code,
  source: { part: "/" + main, relationshipId: "office" },
  message: new RegExp(`\\.${extension} content type is inspection-only`),
});

test("both dialects classify and inspect all file kinds and admit an ordinary presentation to a save session", async () => {
  for (const strict of [false, true]) for (const [kind, macro, extension] of fileKinds) {
    const fixture = metadataFixture(strict);
    fixture.metadataTypes[main] = mime(kind, macro);
    const bytes = encodeMetadata(fixture);
    const expected = [kind, macro, extension, strict ? "strict" : "transitional"];
    for (const inspect of [inspectPresentationPackage, inspectPptx]) {
      const report = await inspect(bytes);
      assert.deepEqual([report.kind, report.macroEnabled, report.suggestedExtension, report.dialect], expected);
    }
    for (const projection of ["structure", "content"]) {
      if (extension !== "pptx") {
        await assert.rejects(importPptx(bytes, { projection }), located("import-unsupported", extension));
        continue;
      }
      const session = await importPptx(bytes, { projection });
      try {
        const prepared = await session.prepareSave({ mode: "no-op" });
        assert.equal(prepared.status, "ready");
        assert.equal(prepared.plan.report.assurance, "original-bytes");
        assert.ok(Buffer.from((await session.save(prepared.plan)).bytes).equals(bytes));
      } finally { session.dispose(); }
    }
  }
});

test("recognized inspection-only main types check the effective root before declining slide semantics", async () => {
  for (const strict of [false, true]) for (const [kind, macro, extension] of fileKinds.slice(1)) {
    const fixture = metadataFixture(strict);
    fixture.metadataTypes[main] = mime(kind, macro);
    fixture.parts[main] = fixture.p("presentation", '<p:sldIdLst><p:sldId id="256" r:id="missing"/></p:sldIdLst>');
    let bytes = encodeMetadata(fixture);
    assert.equal((await inspectPresentationPackage(bytes)).suggestedExtension, extension);
    await assert.rejects(inspectPptx(bytes), { code: "presentation-invalid" });
    await assert.rejects(importPptx(bytes, { projection: "content" }), located("import-unsupported", extension));
    fixture.parts[main] = fixture.p("sld");
    bytes = encodeMetadata(fixture);
    await assert.rejects(inspectPresentationPackage(bytes), { code: "presentation-invalid" });
    await assert.rejects(importPptx(bytes, { projection: "structure" }), { code: "import-invalid-package", source: { part: "/" + main } });
  }
});

test("conflicting main type declarations fail at OPC before a file kind can be selected", async () => {
  const fixture = metadataFixture();
  const conflict = pack(fixture.parts, contentTypes(undefined, [
    { PartName: "/" + main, ContentType: mime("presentation", false) },
    { PartName: "/" + main, ContentType: mime("template", false) },
  ]));
  await assert.rejects(inspectPresentationPackage(conflict), error => {
    assert.match(error.message, /[Dd]uplicate.*override/i);
    return true;
  });
  await assert.rejects(importPptx(conflict, { projection: "content" }), { code: "import-invalid-package" });
});
