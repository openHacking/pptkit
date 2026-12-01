import assert from "node:assert/strict";
import test from "node:test";
import { importPptx, inspectOpcPackage, inspectXmlPart, inspectZipArchive } from "../dist/index.js";
import { basicParts, basicTypes, pack, relationships } from "./opc-fixture.mjs";
import { encodeStructure, structureFixture } from "./structure-fixture.mjs";

const packageBytes = pack(basicParts(), basicTypes());
const xml = Buffer.from("<root><child/></root>");
const presentation = encodeStructure(structureFixture());

test("unknown and misplaced inspection budgets fail before payload processing", async () => {
  const cases = [
    [inspectZipArchive, { limits: { maxEntrys: 1 } }, "ZIP", "maxEntrys"],
    [inspectXmlPart, { limits: { maxDepht: 1 } }, "XML", "maxDepht"],
    [inspectOpcPackage, { limits: { maxXmlPart: 1 } }, "OPC", "maxXmlPart"],
    [inspectOpcPackage, { zipLimits: { maxDepth: 1 } }, "ZIP", "maxDepth"],
    [inspectOpcPackage, { xmlLimits: { maxCompressionRatio: 1.5 } }, "XML", "maxCompressionRatio"],
    [inspectOpcPackage, { limits: { maxExpandedBytes: 1 } }, "OPC", "maxExpandedBytes"],
    [importPptx, { projection: "structure", xmlLimits: { maxXmlNodes: 1 } }, "XML", "maxXmlNodes"],
  ];
  for (const [inspect, options, layer, name] of cases) {
    await assert.rejects(inspect(Uint8Array.of(0), options), { name: "RangeError", message: `Unknown ${layer} limit ${name}` });
  }
  let getterReads = 0;
  const unknown = Object.defineProperty({}, "unknown", { enumerable: true, get() { getterReads++; return 1; } });
  await assert.rejects(inspectZipArchive(packageBytes, { limits: unknown }), RangeError);
  assert.equal(getterReads, 0);
  for (const options of [{ limits: null }, { xmlLimits: [] }, { zipLimits: "invalid" }]) {
    await assert.rejects(inspectOpcPackage(packageBytes, options), TypeError);
  }
});

test("nested budget and signal accessors are captured once with their original values", async () => {
  let limitReads = 0, optionReads = 0, signalReads = 0;
  const controller = new AbortController();
  const zipLimits = { get maxEntries() { return ++limitReads === 1 ? 10 : 1; } };
  const options = {
    get zipLimits() { return ++optionReads === 1 ? zipLimits : { maxEntries: 1 }; },
    get signal() { if (++signalReads > 1) throw new Error("Signal read twice"); return controller.signal; },
  };
  const accepted = await inspectOpcPackage(packageBytes, options);
  assert.equal(accepted.archive.entries.length, 5);
  assert.deepEqual([optionReads, limitReads, signalReads], [1, 1, 1]);

  let reads = 0;
  const aborted = inspectZipArchive(packageBytes, {
    get signal() { return ++reads === 1 ? controller.signal : new AbortController().signal; },
  });
  controller.abort();
  await assert.rejects(aborted, { code: "operation-aborted" });
  assert.equal(reads, 1);

  let partReads = 0;
  await assert.rejects(inspectXmlPart(xml, {
    get partName() { return ++partReads === 1 ? "original.xml" : "later.xml"; },
    limits: { maxDepth: 1 },
  }), { code: "xml-limit-exceeded", entry: "original.xml" });
  assert.equal(partReads, 1);
  assert.ok((await inspectZipArchive(packageBytes, { limits: { maxCompressionRatio: 2.5 } })).entries.length);
});

test("exact ZIP and XML budgets admit the package and truncated budgets allow an isolated retry", async () => {
  const parts = {
    ...basicParts(),
    "data/large.xml": `<root><inner><text>${"long ".repeat(14000)}</text></inner></root>`,
    "_rels/.rels": relationships([
      { Id: "main", Type: "urn:root", Target: "data/large.xml" },
      { Id: "external", Type: "urn:ext", Target: "https://example.invalid/external.xml", TargetMode: "External" },
    ]),
  };
  const bytes = pack(parts, basicTypes()), original = Buffer.from(bytes);
  const baseline = await inspectOpcPackage(bytes);
  const large = baseline.parts.find(part => part.name === "/data/large.xml").xml;
  const budgets = {
    zipLimits: {
      maxInputBytes: bytes.length,
      maxExpandedBytes: baseline.archive.expandedBytes,
      maxEntries: baseline.archive.entries.length,
    },
    xmlLimits: { maxDepth: large.maxDepth, maxTextCharacters: large.textCharacters },
    limits: {
      maxXmlParts: baseline.xmlTotals.parts,
      maxXmlNodes: baseline.xmlTotals.nodes,
      maxRelationships: baseline.relationships.length,
    },
  };
  const paths = Object.entries(budgets).flatMap(([group, values]) => Object.keys(values).map(key => [group, key]));
  const abort = new AbortController();
  const pending = inspectOpcPackage(bytes, { ...budgets, signal: abort.signal });
  const result = await Promise.allSettled([
    ...paths.map(([group, key]) => inspectOpcPackage(bytes, { ...budgets, [group]: { ...budgets[group], [key]: budgets[group][key] - 1 } })),
    pending,
    inspectOpcPackage(bytes, budgets),
    Promise.resolve().then(() => abort.abort()),
  ]);
  const codes = { zipLimits: "archive-limit-exceeded", xmlLimits: "xml-limit-exceeded", limits: "package-limit-exceeded" };
  assert.deepEqual(result.slice(0, paths.length + 1).map(entry => entry.status === "rejected" ? entry.reason.code : entry.status),
    [...paths.map(([group]) => codes[group]), "operation-aborted"]);
  assert.deepEqual(result[paths.length + 1], { status: "fulfilled", value: baseline });
  assert.deepEqual(await inspectOpcPackage(bytes, budgets), baseline);
  assert.ok(bytes.equals(original));
  assert.equal(baseline.relationships.find(reference => reference.id === "external").targetPart, undefined);
});
