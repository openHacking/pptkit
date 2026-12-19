import assert from "node:assert/strict";
import test from "node:test";
import { createPresentation } from "@pptkit/core";
import { generatePptx } from "../dist/index.js";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { segmentedBorderDeck } from "../../../tests/fixtures/table-borders.mjs";

test("wide horizontal/vertical merges emit continuation flags at every original physical column", async () => {
  for (const span of [2, 3, 4, 7]) for (const leading of [0, 1]) {
    const document = createPresentation(), count = leading + span + 1;
    const rows = Array.from({ length: 4 }, (_, row) => ({ height: 20, cells: [
      ...Array.from({ length: leading }, () => ({ content: `Leading ${row}` })),
      ...(row === 0 ? [{ content: "Merged", colSpan: span, rowSpan: 3 }] : row === 3 ? Array.from({ length: span }, (_, column) => ({ content: `Final ${column}` })) : []),
      { content: `Trailing ${row}` },
    ] }));
    document.addSlide().addElement({ type: "table", columns: Array(count).fill(40), box: { x: 0, y: 0, width: count * 40, height: 80 }, rows });
    const xml = readGeneratedZip((await generatePptx(document)).bytes).get("ppt/slides/slide1.xml").toString();
    const physicalRows = [...xml.matchAll(/<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/g)].map(m => [...m[1].matchAll(/<a:tc(\s[^>]*)?>/g)].map(m => m[1] ?? ""));
    assert.equal(physicalRows.length, 4);
    for (let row = 0; row < 4; row++) {
      assert.equal(physicalRows[row].length, count);
      for (let column = 0; column < count; column++) {
        const inside = column >= leading && column < leading + span;
        assert.equal(physicalRows[row][column].includes('vMerge="1"'), inside && row > 0 && row < 3, `${span}/${leading}/${row}/${column}`);
        assert.equal(physicalRows[row][column].includes('hMerge="1"'), inside && column > leading && row < 3, `${span}/${leading}/${row}/${column}`);
        if (inside && row === 0) assert.ok(physicalRows[row][column].includes('rowSpan="3"'));
        if (inside && column === leading && row < 3) assert.ok(physicalRows[row][column].includes(`gridSpan="${span}"`));
      }
    }
  }
});


test("whole merged anchors retain four logical outer borders while physical merge interiors remain hidden", async () => {
  for (const span of [2, 3, 7]) {
    const document = createPresentation();
    const colors = { left: "AA00AA", right: "0000FF", top: "FF0000", bottom: "00AA00" };
    document.addSlide().addElement({ type: "table", box: { x: 0, y: 0, width: span * 40, height: span * 20 }, columns: Array(span).fill(40), rows: Array.from({ length: span }, (_, r) => ({ height: 20, cells: r ? [] : [{ content: "Merged", rowSpan: span, colSpan: span, style: { borders: Object.fromEntries(Object.entries(colors).map(([side, color]) => [side, { paint: { type: "solid", color }, width: 3 }])) } }] })) });
    const result = await generatePptx(document);
    assert.deepEqual(result.warnings, []);
    const xml = readGeneratedZip(result.bytes).get("ppt/slides/slide1.xml").toString();
    const cells = [...xml.matchAll(/<a:tc(?:\s[^>]*)?>([\s\S]*?)<\/a:tc>/g)].map(m => m[1]);
    for (const [side, tag] of [["left", "lnL"], ["right", "lnR"], ["top", "lnT"], ["bottom", "lnB"]]) assert.ok(cells[0].includes(`<a:${tag} w="38100"><a:solidFill><a:srgbClr val="${colors[side]}"`));
    // A non-anchor, non-perimeter slot must not acquire any visible border.
    if (span > 2) {
      const center = cells[span + 1];
      assert.equal((center.match(/<a:noFill\/>/g) ?? []).length, 4);
    }
  }
});

test("merged anchors use the first outer segment even when hidden or narrower than later strokes", async () => {
  const result = await generatePptx(segmentedBorderDeck(createPresentation));
  assert.deepEqual(result.warnings.map(w => [w.code, w.slideId, w.elementId]),
    ["visible-first", "hidden-first"].map(id => ["table-border-segmented-native", id, `${id}-table`]));
  const zip = readGeneratedZip(result.bytes);
  for (const slide of [1, 2]) {
    const xml = zip.get(`ppt/slides/slide${slide}.xml`).toString();
    const cells = xml.match(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/g);
    assert.equal(cells.length, 20);
    const check = (index, side, width, color) => {
      const paint = color ? `<a:solidFill><a:srgbClr val="${color}"` : "<a:noFill/>";
      assert.ok(cells[index].includes(`<a:ln${side} w="${width * 12700}">${paint}`), `slide ${slide}, cell ${index}, side ${side}`);
    };
    check(6, "L", 6, "990099");
    check(6, "T", 2, "CC1199");
    for (const i of [6, 8]) slide === 1 ? check(i, "R", 4, "00AA00") : check(i, "R", 0);
    for (const i of [6, 11]) slide === 1 ? check(i, "B", 3, "FF8800") : check(i, "B", 0);
    check(7, "T", 3, "DD8800");
    check(8, "T", 4, "2288AA");
    check(11, "L", 2, "FF0000");
    check(13, "R", 5, "0000FF");
    check(12, "B", 4, "118844");
    check(13, "B", 2, "CC2222");
    check(12, "T", 0);
  }
});
