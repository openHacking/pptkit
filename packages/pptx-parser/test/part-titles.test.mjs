import assert from "node:assert/strict";
import test from "node:test";
import { readFile } from "node:fs/promises";
import { importPptx, inspectPptx, inspectPptxPartTitles as inspect } from "../dist/index.js";
import { metadataFixture, encodeMetadata, MC } from "./metadata-fixture.mjs";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";

const pairs = '<HeadingPairs><v:vector baseType="variant" size="4"><v:variant><v:lpstr/></v:variant><v:variant><v:i4>0</v:i4></v:variant><v:variant><v:lpwstr> 主题 </v:lpwstr></v:variant><v:variant><v:i4> +02 </v:i4></v:variant></v:vector></HeadingPairs>';
const titles = '<TitlesOfParts><v:vector baseType="lpwstr" size="2"><v:lpwstr/><v:lpwstr>A&amp;<![CDATA[B]]></v:lpwstr></v:vector></TitlesOfParts>';
function input(body, strict = false, attrs = "") {
  const f = metadataFixture(strict);
  if (body !== undefined) f.parts[f.add("extended", body)] = f.properties("extended", body, attrs);
  return encodeMetadata(f);
}

test("PowerPoint labels retain order and duplicate titles without changing ordinary inspection", async () => {
  const bytes = await readFile(new URL("../../../tests/fixtures/authored-native-sections-powerpoint.pptx", import.meta.url));
  const result = await inspect(bytes);
  assert.deepEqual(result, {
    part: "/docProps/app.xml", pairing: "matched",
    headings: { status: "read", items: [{ label: "主题", count: 1 }, { label: "幻灯片标题", count: 2 }] },
    titles: { status: "read", items: ["PPTKit", "PowerPoint 演示文稿", "PowerPoint 演示文稿"] },
  });
  for (const name of ["HeadingPairs", "TitlesOfParts"])
    assert.equal((await inspectPptx(bytes)).metadata.extended.properties.find(p => p.name === name).value.status, "uninterpreted");
});

for (const strict of [false, true]) {
  test(`effective metadata and preservation, strict=${strict}`, async () => {
    const raw = pairs + titles + "<Manager>A</Manager>";
    const bytes = input(raw, strict);
    const result = await inspect(bytes);
    assert.deepEqual(result.headings.items, [{ label: "", count: 0 }, { label: " 主题 ", count: 2 }]);
    assert.deepEqual(result.titles.items, ["", "A&B"]);
    assert.equal(result.pairing, "matched");
    assert.ok([result, result.headings, result.headings.items, result.headings.items[1], result.titles, result.titles.items].every(Object.isFrozen));
    const alternate = `<mc:AlternateContent><mc:Choice Requires="u">${titles.replace("A&amp;", "wrong")}</mc:Choice><mc:Fallback>${raw}</mc:Fallback></mc:AlternateContent>`;
    assert.deepEqual(await inspect(input(alternate, strict, `xmlns:mc="${MC}" xmlns:u="urn:unknown"`)), result);
    const session = await importPptx(bytes, { projection: "content", metadataSaveProfile: "extended-descriptive-v19" });
    try {
      const noop = await session.prepareSave({ mode: "no-op" });
      assert.equal(noop.status, "ready");
      try { assert.deepEqual((await session.save(noop.plan)).bytes, new Uint8Array(bytes)); }
      finally { noop.plan.dispose(); }
      session.document.setMetadata({ ...session.document.metadata, manager: "B" });
      const edit = await session.prepareSave({ mode: "edit" });
      assert.equal(edit.status, "ready");
      try {
        const saved = (await session.save(edit.plan)).bytes;
        assert.ok(readGeneratedZip(saved).get("inventory/extended.data").toString().includes(raw.replace(">A<", ">B<")));
        assert.deepEqual(await inspect(saved), result);
      } finally { edit.plan.dispose(); }
    } finally { session.dispose(); }
  });
}

test("absent, empty, unmatched and unsupported vectors remain distinct", async () => {
  assert.deepEqual(await inspect(input()), { pairing: "unavailable", headings: { status: "absent" }, titles: { status: "absent" } });
  assert.equal((await inspect(input(""))).part, "/inventory/extended.data");
  assert.equal((await inspect(input(titles))).pairing, "unavailable");
  assert.equal((await inspect(input(pairs + titles.replace(/size="2".*<\/v:vector>/, 'size="0"/>')))).pairing, "count-mismatch");
  const odd = pairs.replace('size="4"', 'size="3"').replace("<v:variant><v:i4>0</v:i4></v:variant>", "");
  assert.deepEqual((await inspect(input(odd))).headings, { status: "unsupported", reason: "size" });
  for (const [from, to, reason, index] of [
    ['size="4"', 'size="4294967295"', "size"], ['baseType="variant"', 'baseType="i4"', "shape"],
    [" +02 ", "-1", "count", 3], [" +02 ", "2147483648", "count", 3],
    ["<v:lpstr/>", '<v:lpstr xmlns:v="urn:wrong"/>', "item", 0],
    ["<v:lpstr/>", "<v:lpstr/><v:i4/>", "item", 0],
  ]) {
    const result = await inspect(input(pairs.replace(from, to) + titles));
    assert.deepEqual(result.headings, { status: "unsupported", reason, ...(index === undefined ? {} : { index }) });
    assert.equal(result.pairing, "unavailable");
    assert.deepEqual(result.titles.items, ["", "A&B"]);
  }
  for (const xml of ["<v:lpstr/>", '<v:lpwstr extra="1"/>', "<v:lpwstr>A<v:i4/>B</v:lpwstr>", "<v:lpwstr><!--x--></v:lpwstr>"]) {
    const result = await inspect(input(pairs + titles.replace("<v:lpwstr/>", xml)));
    assert.deepEqual(result.titles, { status: "unsupported", reason: "item", index: 0 });
    assert.equal(result.headings.status, "read");
  }
});

test("part title limits, input snapshot and cancellation", async () => {
  const bytes = input(pairs + titles);
  const pending = inspect(bytes);
  bytes.fill(0);
  assert.equal((await pending).pairing, "matched");
  await assert.rejects(inspect(input(), { signal: AbortSignal.abort() }), { code: "operation-aborted" });
  await assert.rejects(inspect(new Uint8Array(new SharedArrayBuffer(8))), TypeError);
  await assert.rejects(inspect(input(pairs + titles.replace("A&amp;<![CDATA[B]]>", "x".repeat(999999))), { xmlLimits: { maxPendingCharacters: 2000000 } }), { code: "package-limit-exceeded" });
});


test("aggregate vector limit counts actual entries across both properties", async () => {
  const large = '<TitlesOfParts><v:vector baseType="lpstr" size="99997">' + "<v:lpstr/>".repeat(99997) + "</v:vector></TitlesOfParts>";
  await assert.rejects(inspect(input(pairs + large), { xmlLimits: { maxNodes: 110000 } }), { code: "package-limit-exceeded", entry: "/inventory/extended.data" });
});
