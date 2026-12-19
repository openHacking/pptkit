import assert from "node:assert/strict";
import test from "node:test";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { normalizePresentation } from "../../core/dist/index.js";
import { importPptx, compareOpcPackages, DEFAULT_SESSION_LIMITS } from "../dist/index.js";
import { importPptxFile, writePptxFile } from "../dist/node.js";
import { analyzeTextEdits } from "../dist/import/analyze-text-edits.js";
import { table, cell, tableBody, tableRow, tableFixture, tableTransform, uniformMerge, adjacentTable, compactAdjacent } from "./table-fixture.mjs";
import { shape, body } from "./content-fixture.mjs";
import { notesFixture, notesShape } from "./notes-fixture.mjs";
import { encodeStructure } from "./structure-fixture.mjs";
import { relationships } from "./opc-fixture.mjs";
import { zip } from "./zip-fixture.mjs";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";

const profile = { projection: "content", editSaveProfile: "text-runs-v3" };
const code = expected => error => { assert.equal(error.code, expected); return true; };
const digest = bytes => createHash("sha256").update(bytes).digest("hex");
const open = (f = tableFixture(), options = {}) => importPptx(encodeStructure(f), { ...profile, ...options });
const all = elements => elements.flatMap(e => [e, ...(e.type === "group" ? all(e.children) : [])]);
function modify(session, sourceId, mutate) {
  const slide = session.document.slides[0], id = `${slide.id}-object-${sourceId}`;
  const top = slide.elements.find(e => all([e]).some(child => child.id === id)), index = slide.elements.indexOf(top);
  assert.ok(top);
  const copied = structuredClone(top); mutate(all([copied]).find(child => child.id === id));
  slide.removeElement(top.id); slide.insertElement(index, copied);
}
const edit = (session, row, cellIndex, text, sourceId = 2, p = 0, r = 0) => modify(session, sourceId, e => {
  const cell = e.rows[row].cells[cellIndex];
  if (typeof cell.content === "string") cell.content = text;
  else cell.content[p].runs[r].text = text;
});
async function save(session) {
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready", JSON.stringify(plan.report));
  return { ...await session.save(plan.plan), plan: plan.plan };
}
function unchanged(before, after, selected = ["deck/z.xml"]) {
  const a = readGeneratedZip(before), b = readGeneratedZip(after);
  assert.deepEqual([...a.keys()].sort(), [...b.keys()].sort());
  for (const [name, bytes] of a) if (!selected.includes(name)) assert.equal(digest(b.get(name)), digest(bytes), name);
}
const merged = () => table({ columns: [30, 30, 40], rows: [
  tableRow([cell({ text: "Anchor", attributes: 'gridSpan="2" rowSpan="2"' }), cell({ body: "", attributes: 'hMerge="1"' }), cell({ text: "Top right" })]),
  tableRow([cell({ body: "", attributes: 'vMerge="1"' }), cell({ body: "", attributes: 'vMerge="1" hMerge="1"' }), cell({ text: "Bottom right" })], 30),
] });
const group = content => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="8" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="900000" flipH="1"><a:off x="127000" y="254000"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="63500" y="88900"/><a:chExt cx="1270000" cy="635000"/></a:xfrm></p:grpSpPr>${content}</p:grpSp>`;

const marginProfile = { ...profile, tableCellMarginSaveProfile: "direct-v1" };
const sizeProfile = { ...marginProfile, tableGridSizeSaveProfile: "exact-v1" };
const textLayoutProfile = { ...profile, tableCellTextLayoutSaveProfile: "direct-v1" };
const fillProfile = { ...profile, tableCellFillSaveProfile: "solid-rgb-v1" };
const withMargins = strict => tableFixture(group(merged().replace(
  '>Bottom right</a:t></a:r></a:p></a:txBody><a:tcPr/>',
  '>Bottom right</a:t></a:r></a:p></a:txBody><a:tcPr marL="012700" marR=\'25400\' marT="38100" marB="50800" xmlns:q="urn:opaque" q:keep="yes"><!--unchanged--></a:tcPr>',
)), strict);

test("table grid sizes and matching extents save exact XML through three mixed-edit rounds in both dialects", async () => {
  for (const strict of [false, true]) {
    const fixture = withMargins(strict);
    let input = encodeStructure(fixture), expected = fixture.parts["deck/z.xml"];
    let previousWidths = [30, 30, 40], previousHeights = [20, 30];
    const sum = values => values.reduce((a, b) => a + b, 0);
    for (const [widths, heights] of [
      [[24, 36, 40], [22, 28]],
      [[24, 38, 45], [22, 35]],
      [[28, 36, 43], [25, 32]],
    ]) {
      const session = await importPptx(input, sizeProfile);
      try {
        modify(session, 2, table => {
          table.columns = widths;
          table.rows.forEach((row, index) => { row.height = heights[index]; });
          table.box.width = sum(widths);
          table.box.height = sum(heights);
          table.rows[1].cells[0].style.margin.left = 4;
        });
        edit(session, 1, 0, "Size and inset");
        const saved = await save(session);
        let colIndex = 0, rowIndex = 0;
        const sizes = (xml, items, index) => Number(xml) === items[index] * 12700;
        expected = expected.replace(/<a:gridCol w="(\d+)"\/>/g, (_, old) => {
          assert.ok(sizes(old, previousWidths, colIndex));
          return `<a:gridCol w="${widths[colIndex++] * 12700}"/>`;
        }).replace(/<a:tr h="(\d+)">/g, (_, old) => {
          assert.ok(sizes(old, previousHeights, rowIndex));
          return `<a:tr h="${heights[rowIndex++] * 12700}">`;
        }).replace(`<a:ext cx="${sum(previousWidths) * 12700}" cy="${sum(previousHeights) * 12700}"/></p:xfrm>`,
          `<a:ext cx="${sum(widths) * 12700}" cy="${sum(heights) * 12700}"/></p:xfrm>`)
          .replace('marL="012700"', 'marL="50800"').replace(">Bottom right</a:t>", ">Size and inset</a:t>");
        assert.equal(colIndex, 3);
        assert.equal(rowIndex, 2);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), expected);
        unchanged(input, saved.bytes);
        const sizesChanged = saved.report.changes.filter(change => change.tableGridSize);
        assert.ok(sizesChanged.some(change => change.tableGridSize.index !== undefined));
        assert.equal(sizesChanged.filter(change => change.tableGridSize.index === undefined).length, sum(widths) === sum(previousWidths) ? 0 : 2);
        const reopened = await importPptx(saved.bytes, sizeProfile);
        try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
        finally { reopened.dispose(); }
        [previousWidths, previousHeights, input] = [widths, heights, saved.bytes];
      } finally { session.dispose(); }
    }
  }
});

test("table grid size preservation rejects inconsistent axes, inexact dimensions and unsupported topology", async () => {
  const input = withMargins(false);
  for (const mutate of [
    table => { table.columns[0] += 1; },
    table => { table.box.height += 1; },
    table => { table.rows[0].height += 1 / 10_000; table.box.height += 1 / 10_000; },
    table => { table.columns[0] += 1; table.box.width += 1; table.rows[0].cells[0].colSpan = 1; },
    table => { table.columns[0] += 1; table.box.width += 1; table.box.x += 1; },
  ]) {
    const session = await open(input, sizeProfile);
    try {
      modify(session, 2, mutate);
      assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
    } finally { session.dispose(); }
  }
  input.parts["deck/z.xml"] = input.parts["deck/z.xml"].replace('<a:ext cx="1270000" cy="635000"/></p:xfrm>', '<a:ext cx="1270001" cy="635000"/></p:xfrm>');
  const mismatched = await open(input, sizeProfile);
  try {
    modify(mismatched, 2, table => { table.rows[0].height += 1; table.box.height += 1; });
    await save(mismatched);
    modify(mismatched, 2, table => { table.columns[0] += 1; table.box.width = 101; });
    assert.equal((await mismatched.prepareSave({ mode: "edit" })).status, "blocked");
  } finally { mismatched.dispose(); }
});

test("direct table cell margins and adjacent text preserve the lexical source over three rounds in both dialects", async () => {
  for (const strict of [false, true]) {
    const fixture = withMargins(strict);
    let before = encodeStructure(fixture), expected = fixture.parts["deck/z.xml"];
    let left = "012700", right = "25400", top = "38100", bottom = "50800", text = "Bottom right";
    for (const round of [1, 2, 3]) {
      const session = await importPptx(before, marginProfile);
      try {
        const margin = { left: (26000 + round) / 12700, right: 3 + round, top: 4 + round, bottom: 5 + round };
        modify(session, 2, table => { table.rows[1].cells[0].style.margin = margin; });
        edit(session, 1, 0, `edited ${round}`);
        const saved = await save(session);
        const newLeft = String(26000 + round), newRight = String(margin.right * 12700);
        const newTop = String(margin.top * 12700), newBottom = String(margin.bottom * 12700);
        expected = expected.replace(`marL="${left}" marR='${right}' marT="${top}" marB="${bottom}"`,
          `marL="${newLeft}" marR='${newRight}' marT="${newTop}" marB="${newBottom}"`)
          .replace(`>${text}</a:t>`, `>edited ${round}</a:t>`);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), expected);
        unchanged(before, saved.bytes);
        const changes = saved.report.changes.filter(change => change.tableCellMargin);
        assert.equal(changes.length, 4);
        for (const { tableCellMargin, source } of changes) {
          assert.equal(tableCellMargin.after, margin[tableCellMargin.side]);
          assert.match(source.path, /a:graphic\[1\]\/a:graphicData\[1\]\/a:tbl\[1\]\/a:tr\[2\]\/a:tc\[3\]\/a:tcPr\[1\]\/@mar[LRTB]$/);
        }
        const reopened = await importPptx(saved.bytes, marginProfile);
        try { assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); }
        finally { reopened.dispose(); }
        [left, right, top, bottom, text] = [newLeft, newRight, newTop, newBottom, `edited ${round}`];
        before = saved.bytes;
      } finally { session.dispose(); }
    }
  }
});

test("direct margin source writes reject implicit sides, inexact values and unsupported mixed edits", async () => {
  const fixture = withMargins(false), bytes = encodeStructure(fixture);
  for (const options of [profile, marginProfile]) {
    const session = await importPptx(bytes, options);
    try {
      modify(session, 2, table => { table.rows[1].cells[0].style.margin.left = 0.123456789; });
      assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
      modify(session, 2, table => { table.rows[1].cells[0].style.margin.left = 4; table.rows[0].cells[0].style.margin.left = 3; });
      assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
      const fresh = await importPptx(bytes, options);
      try {
        modify(fresh, 2, table => { table.rows[1].cells[0].style.margin.left = 4; });
        assert.equal((await fresh.prepareSave({ mode: "edit" })).status, options === marginProfile ? "ready" : "blocked");
        modify(fresh, 2, table => { table.columns[0] += 1; });
        assert.equal((await fresh.prepareSave({ mode: "edit" })).status, "blocked");
      } finally { fresh.dispose(); }
    } finally { session.dispose(); }
  }
});

test("existing cell alignment and text direction survive three scoped save and reopen rounds in both dialects", async () => {
  for (const strict of [false, true]) {
    const fixture = withMargins(strict);
    fixture.parts["deck/z.xml"] = fixture.parts["deck/z.xml"].replace('marL="012700"', 'anchor=\'t\' vert="horz" marL="012700"');
    let bytes = encodeStructure(fixture), xml = fixture.parts["deck/z.xml"];
    let anchor = "t", direction = "horz", text = "Bottom right";
    for (const [verticalAlign, textDirection, newAnchor, newDirection] of [
      ["bottom", "rotate90", "b", "vert"],
      ["middle", "eastAsianVertical", "ctr", "eaVert"],
      ["top", "horizontal", "t", "horz"],
    ]) {
      const session = await importPptx(bytes, { ...sizeProfile, ...textLayoutProfile });
      try {
        const sources = session.report.tableCellTextLayoutSources;
        assert.ok(Object.isFrozen(sources));
        assert.deepEqual(sources.map(({ field }) => field), [
          { kind: "text-layout", rowIndex: 1, cellIndex: 0, property: "verticalAlign" },
          { kind: "text-layout", rowIndex: 1, cellIndex: 0, property: "textDirection" },
        ]);
        assert.equal(session.report.tableScalarSources.some(item => item.field.kind === "text-layout"), false);
        modify(session, 2, table => Object.assign(table.rows[1].cells[0].style, { verticalAlign, textDirection }));
        edit(session, 1, 0, text + "!");
        const saved = await save(session);
        xml = xml.replace(`anchor='${anchor}' vert="${direction}"`, `anchor='${newAnchor}' vert="${newDirection}"`)
          .replace(`>${text}</a:t>`, `>${text}!</a:t>`);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), xml);
        unchanged(bytes, saved.bytes);
        const changes = saved.report.changes.filter(change => change.tableCellTextLayout);
        assert.equal(changes.length, 2);
        for (const { source, tableCellTextLayout: { before, after, property } } of changes) {
          assert.match(source.path, /a:tr\[2\]\/a:tc\[3\]\/a:tcPr\[1\]\/@(?:anchor|vert)$/);
          assert.equal(before, sources.find(item => item.field.property === property).expected);
          assert.equal(after, { verticalAlign, textDirection }[property]);
        }
        const reopened = await importPptx(saved.bytes, textLayoutProfile);
        try {
          assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document));
          assert.deepEqual(reopened.report.tableCellTextLayoutSources.map(item => item.expected), [verticalAlign, textDirection]);
          assert.equal(reopened.report.tableScalarSources, undefined);
        } finally { reopened.dispose(); }
        [bytes, anchor, direction, text] = [saved.bytes, newAnchor, newDirection, text + "!"];
      } finally { session.dispose(); }
    }
  }
});

test("all supported cell direction tokens bind and replace without adding source attributes", async () => {
  const directions = [["vert270", "rotate270"], ["mongolianVert", "mongolianVertical"],
    ["wordArtVert", "stackedVertical"], ["wordArtVertRtl", "stackedVerticalRtl"]];
  const before = directions.map(([token], i) => cell({ text: String(i), properties: `<a:tcPr vert="${token}"/>` }));
  const fixture = tableFixture(table({ columns: [25, 25, 25, 25], rows: [tableRow(before, 50)] }));
  const session = await open(fixture, textLayoutProfile);
  try {
    assert.deepEqual(session.report.tableCellTextLayoutSources.map(item => item.expected), directions.map(([, value]) => value));
    modify(session, 2, table => table.rows[0].cells.forEach((cell, i) => { cell.style.textDirection = directions.at(i - 1)[1]; }));
    const { bytes } = await save(session);
    const expected = fixture.parts["deck/z.xml"].replace(/vert="([^"]+)"/g, (_, token) => `vert="${directions.at(directions.findIndex(item => item[0] === token) - 1)[0]}"`);
    assert.equal(readGeneratedZip(bytes).get("deck/z.xml").toString(), expected);
  } finally { session.dispose(); }
});

test("merged cell layout targets the existing anchor and preserves competing continuation attributes", async () => {
  const fixture = tableFixture(merged().replace("Anchor</a:t></a:r></a:p></a:txBody><a:tcPr/>",
    'Anchor</a:t></a:r></a:p></a:txBody><a:tcPr anchor="t" vert="horz"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:tcPr>')
    .replace('hMerge="1"><a:tcPr/>', 'hMerge="1"><a:tcPr anchor="b" vert="vert"/>'));
  const session = await open(fixture, { ...textLayoutProfile, ...fillProfile });
  try {
    assert.equal(session.report.tableCellTextLayoutSources.length, 2);
    assert.ok(session.report.tableCellTextLayoutSources.every(item => item.field.cellIndex === 0 && item.field.rowIndex === 0));
    modify(session, 2, table => Object.assign(table.rows[0].cells[0].style,
      { verticalAlign: "middle", textDirection: "rotate270", fill: { type: "solid", color: "445566" } }));
    const { bytes } = await save(session);
    const xml = readGeneratedZip(bytes).get("deck/z.xml").toString();
    assert.match(xml, /hMerge="1"><a:tcPr anchor="b" vert="vert"\/>/);
    assert.equal(xml, fixture.parts["deck/z.xml"].replace('anchor="t" vert="horz"', 'anchor="ctr" vert="vert270"').replace('val="112233"', 'val="445566"'));
  } finally { session.dispose(); }
});

test("unbound or competing cell text layout blocks mixed edits and permits supported retry", async () => {
  const direct = cell({ text: "Direct", properties: '<a:tcPr anchor="t" vert="vert"/>' });
  const competing = cell({ body: tableBody("<a:p><a:r><a:t>Competing</a:t></a:r></a:p>", 'anchor="b" vert="horz"'), properties: '<a:tcPr anchor="t" vert="vert"/>' });
  const fixture = tableFixture(table({ rows: [tableRow([direct, competing]), tableRow([cell({ text: "Implicit" }), cell() ], 30)] }));
  await assert.rejects(open(fixture, { ...textLayoutProfile, editSaveProfile: "text-runs-v2" }), TypeError);
  const ordinary = await open(fixture);
  try {
    assert.equal(ordinary.report.tableCellTextLayoutSources, undefined);
    modify(ordinary, 2, table => { table.rows[0].cells[0].style.verticalAlign = "bottom"; });
    assert.equal((await ordinary.prepareSave({ mode: "edit" })).status, "blocked");
  } finally { ordinary.dispose(); }
  const session = await open(fixture, textLayoutProfile);
  try {
    assert.equal(session.report.tableCellTextLayoutSources.length, 2);
    assert.ok(session.report.tableCellTextLayoutSources.every(item => item.field.cellIndex === 0 && item.field.rowIndex === 0));
    const original = session.document.slides[0].elements[0];
    for (const [row, index, mutate] of [
      [0, 0, style => { delete style.textDirection; }],
      [0, 1, style => { style.textDirection = "rotate270"; }],
      [1, 0, style => { style.verticalAlign = "middle"; }],
    ]) {
      session.document.slides[0].replaceElement(original.id, original);
      edit(session, 0, 0, "Mixed");
      modify(session, 2, table => mutate(table.rows[row].cells[index].style));
      const plan = await session.prepareSave({ mode: "edit" });
      assert.equal(plan.status, "blocked");
      assert.ok(plan.report.diagnostics.some(item => item.code === "save-edit-unsupported"));
    }
    session.document.slides[0].replaceElement(original.id, original);
    modify(session, 2, table => { table.rows[0].cells[0].style.textDirection = "rotate270"; });
    const controller = new AbortController();
    controller.abort();
    await assert.rejects(session.prepareSave({ mode: "edit", signal: controller.signal }), code("operation-aborted"));
    await save(session);
  } finally { session.dispose(); }
});

test("direct RGB fills preserve exact attributes through three mixed saves in both dialects", async () => {
  for (const strict of [false, true]) {
    const fixture = withMargins(strict);
    let color = "a1b2c3", alpha = strict ? "60.000%" : "060000", text = "Bottom right";
    fixture.parts["deck/z.xml"] = fixture.parts["deck/z.xml"].replace('q:keep="yes"><!--unchanged--></a:tcPr>',
      `q:keep="yes"><!--unchanged--><a:solidFill><a:srgbClr val='${color}'><!--inside color--><a:alpha val="${alpha}"/></a:srgbClr></a:solidFill></a:tcPr>`);
    let bytes = encodeStructure(fixture), xml = fixture.parts["deck/z.xml"];
    let opacity = 0.6;
    for (const [replacement, units, percent] of [["1234AB", "0", "0"], ["3299CC", "100000", "100"], ["FF00A1", "43219", "43.219"]]) {
      const session = await importPptx(bytes, { ...sizeProfile, ...fillProfile });
      try {
        const sources = session.report.tableCellFillSources;
        assert.ok(Object.isFrozen(sources));
        assert.deepEqual(sources.map(({ field, expected }) => [field, expected]), [
          [{ kind: "fill", rowIndex: 1, cellIndex: 0, property: "color" }, color.toUpperCase()],
          [{ kind: "fill", rowIndex: 1, cellIndex: 0, property: "opacity" }, opacity],
        ]);
        assert.ok(sources.every(item => item.source.path.includes("/a:tr[2]/a:tc[3]/")));
        assert.ok(session.report.tableScalarSources.every(item => item.field.kind !== "fill"));
        const nextOpacity = strict ? Number(percent) / 100 : Number(units) / 100000;
        modify(session, 2, table => { table.rows[1].cells[0].style.fill = { type: "solid", color: replacement, opacity: nextOpacity }; });
        edit(session, 1, 0, text + "!");
        const saved = await save(session);
        const nextAlpha = strict ? percent + "%" : units;
        xml = xml.replace(`val='${color}'><!--inside color--><a:alpha val="${alpha}"`,
          `val='${replacement}'><!--inside color--><a:alpha val="${nextAlpha}"`).replace(`>${text}</a:t>`, `>${text}!</a:t>`);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), xml);
        unchanged(bytes, saved.bytes);
        const changes = saved.report.changes.filter(change => change.tableCellFill);
        assert.deepEqual(changes.map(change => change.tableCellFill), [
          { property: "color", before: color.toUpperCase(), after: replacement },
          { property: "opacity", before: opacity, after: nextOpacity },
        ]);
        assert.match(changes[0].source.path, /\/a:solidFill\[1\]\/a:srgbClr\[1\]\/@val$/);
        assert.match(changes[1].source.path, /\/a:srgbClr\[1\]\/a:alpha\[1\]\/@val$/);
        const reopened = await importPptx(saved.bytes, fillProfile);
        try {
          assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document));
          assert.deepEqual(reopened.report.tableCellFillSources.map(item => item.expected), [replacement, nextOpacity]);
        } finally { reopened.dispose(); }
        [bytes, color, alpha, opacity, text] = [saved.bytes, replacement, nextAlpha, nextOpacity, text + "!"];
      } finally { session.dispose(); }
    }
  }
});

test("fill preservation rejects implicit alpha, transformed colors and mixed unbound properties", async () => {
  const fills = [
    '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>',
    '<a:solidFill><a:srgbClr val="223344"><a:tint val="10000"/></a:srgbClr></a:solidFill>',
    '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>',
    '<a:solidFill><a:srgbClr val="445566"><a:alpha val="50000"/></a:srgbClr></a:solidFill>',
  ];
  const fixture = tableFixture(table({ columns: [25, 25, 25, 25], rows: [tableRow(fills.map((fill, index) =>
    cell({ text: String(index), properties: `<a:tcPr>${fill}</a:tcPr>` })), 50)] }));
  await assert.rejects(open(fixture, { ...fillProfile, editSaveProfile: "text-runs-v2" }), TypeError);
  const ordinary = await open(fixture);
  try {
    assert.equal(ordinary.report.tableCellFillSources, undefined);
    modify(ordinary, 2, table => { table.rows[0].cells[0].style.fill.color = "000000"; });
    assert.equal((await ordinary.prepareSave({ mode: "edit" })).status, "blocked");
  } finally { ordinary.dispose(); }
  const session = await open(fixture, fillProfile);
  try {
    assert.deepEqual(session.report.tableCellFillSources.map(item => [item.field.cellIndex, item.field.property]), [[0, "color"], [3, "color"], [3, "opacity"]]);
    const slide = session.document.slides[0], original = slide.elements[0];
    for (const [index, fill] of [
      [0, { type: "solid", color: "000000", opacity: 0.8 }],
      [1, { type: "solid", color: "000000" }],
      [2, { type: "solid", color: "000000" }],
      [3, { type: "solid", color: "000000", opacity: 0.123456 }],
      [3, { type: "none" }],
    ]) {
      slide.replaceElement(original.id, original);
      edit(session, 0, 0, "Mixed");
      modify(session, 2, table => { table.rows[0].cells[index].style.fill = fill; });
      const plan = await session.prepareSave({ mode: "edit" });
      assert.equal(plan.status, "blocked");
      assert.ok(plan.report.diagnostics.some(item => item.code === "save-edit-unsupported"));
    }
    slide.replaceElement(original.id, original);
    modify(session, 2, table => { table.rows[0].cells[0].style.fill.color = "000000"; });
    await assert.rejects(session.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
    const saved = await save(session);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), fixture.parts["deck/z.xml"].replace('val="112233"', 'val="000000"'));
  } finally { session.dispose(); }
});

test("Node file entry captures all table attribute profiles and publishes only a current plan", async t => {
  const dir = await mkdtemp(join(tmpdir(), "pptkit-table-margin-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const src = join(dir, "source.pptx"), dest = join(dir, "output.pptx");
  const fixture = withMargins(false);
  fixture.parts["deck/z.xml"] = fixture.parts["deck/z.xml"].replace('marL="012700"', 'anchor="t" marL="012700"')
    .replace('<!--unchanged--></a:tcPr>', '<!--unchanged-->' + line("T", "12700") + '<a:solidFill><a:srgbClr val="AABBCC"/></a:solidFill></a:tcPr>');
  fixture.parts["deck/z.xml"] = fixture.parts["deck/z.xml"].replace("<a:tcPr/>", `<a:tcPr>${uniformLines("12700")}</a:tcPr>`);
  const bytes = encodeStructure(fixture);
  await writeFile(src, bytes);
  const options = { ...sizeProfile, ...textLayoutProfile, ...fillProfile, ...mergedBorderProfile };
  const loading = importPptxFile(src, options);
  delete options.tableCellMarginSaveProfile;
  delete options.tableGridSizeSaveProfile;
  delete options.tableCellTextLayoutSaveProfile;
  delete options.tableCellFillSaveProfile;
  delete options.tableCellBorderWidthSaveProfile;
  const { session } = await loading;
  t.after(() => session.dispose());
  modify(session, 2, table => {
    const style = table.rows[1].cells[0].style;
    style.margin.left = 2; style.verticalAlign = "bottom"; style.fill.color = "123456"; style.borders.top.width = 2;
    table.rows[0].cells[0].style.stroke.width = 3;
    table.rows[0].height += 2; table.box.height += 2;
  });
  const { plan } = await save(session);
  modify(session, 2, table => { table.rows[1].cells[0].style.margin.left = 3; });
  await assert.rejects(writePptxFile(session, plan, dest, { mode: "create" }), code("save-snapshot-stale"));
  await assert.rejects(readFile(dest), { code: "ENOENT" });
  const { plan: current, bytes: expected } = await save(session);
  await writePptxFile(session, current, dest, { mode: "create" });
  assert.equal(Buffer.compare(await readFile(dest), expected), 0);
  assert.equal(Buffer.compare(await readFile(src), bytes), 0);
});

test("margin bindings fail closed for inactive shared slide owners and raw table subtargets", async () => {
  const shared = withMargins(false);
  shared.parts["deck/_rels/main.data.rels"] = shared.parts["deck/_rels/main.data.rels"].replace("</Relationships>",
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:future"><mc:Choice Requires="q"><Relationship Id="alias" Type="${shared.R}/slide" Target="z.xml"/></mc:Choice><mc:Fallback/></mc:AlternateContent></Relationships>`);
  const targeted = withMargins(false);
  targeted.parts["deck/z.xml"] = targeted.parts["deck/z.xml"].replace(' xmlns:q="urn:opaque" q:keep="yes"', "").replace("</p:sld>",
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:future"><mc:Choice Requires="q"><p:timing><p:spTgt spid="2"><p:graphicEl/></p:spTgt></p:timing></mc:Choice><mc:Fallback/></mc:AlternateContent></p:sld>');
  for (const [fixture, reason] of [[shared, "save-source-closure-incomplete"], [targeted, "save-text-range-reference"]]) {
    const session = await open(fixture, marginProfile);
    try {
      modify(session, 2, table => { table.rows[1].cells[0].style.margin.left = 4; });
      const plan = await session.prepareSave({ mode: "edit" });
      assert.equal(plan.status, "blocked");
      assert.ok(plan.report.diagnostics.some(item => item.code === reason), JSON.stringify(plan.report.diagnostics));
    } finally { session.dispose(); }
  }
  const valid = await open(withMargins(false), { ...marginProfile, sessionLimits: { maxLivePlans: 1 } });
  try {
    modify(valid, 2, table => { table.rows[1].cells[0].style.margin.left = 4; });
    await assert.rejects(valid.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
    const saved = await save(valid);
    saved.plan.dispose();
    await save(valid);
  } finally { valid.dispose(); }
});

test("v3 maps compact anchor cells to physical source columns and saves both dialects without touching merge continuations", async () => {
  for (const strict of [false, true]) {
    const f = tableFixture(merged(), strict), input = encodeStructure(f), session = await open(f);
    try {
      assert.deepEqual(session.report.tableTextRuns.map(b => [b.rowIndex, b.cellIndex, b.columnIndex]), [[0, 0, 0], [0, 1, 2], [1, 0, 2]]);
      const run = session.report.tableTextRuns[2];
      assert.ok(Object.isFrozen(run) && Object.isFrozen(run.source));
      assert.equal(run.elementId, session.document.slides[0].elements[0].id);
      assert.match(run.source.path, /a:tr\[2\]\/a:tc\[3\]$/);
      assert.equal("owner" in run, false); assert.equal("baselineText" in run, false);
      edit(session, 0, 0, "Anchor<&🙂\r\n"); edit(session, 1, 0, "é changed");
      const saved = await save(session), expected = f.parts["deck/z.xml"].replace(">Anchor</a:t>", ">Anchor&lt;&amp;🙂&#xD;\n</a:t>").replace(">Bottom right</a:t>", ">é changed</a:t>");
      assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), expected);
      unchanged(input, saved.bytes);
      assert.deepEqual((await compareOpcPackages(input, saved.bytes)).differences.map(d => [d.code, d.part]), [["payload-changed", "/deck/z.xml"]]);
      assert.deepEqual(saved.report.changes.map(c => c.documentPath), ["/slides/0/elements/0/rows/0/cells/0/content/0/runs/0/text", "/slides/0/elements/0/rows/1/cells/0/content/0/runs/0/text"]);
      const reopened = await importPptx(saved.bytes, profile);
      assert.deepEqual(normalizePresentation(reopened.document), normalizePresentation(session.document)); reopened.dispose();
    } finally { session.dispose(); }
  }
});

test("default, v1 and v2 preserve their report shapes and table-edit rejection; v3 requires content mode", async () => {
  for (const editSaveProfile of [undefined, "text-runs-v1", "text-runs-v2"]) {
    const session = await open(tableFixture(), { editSaveProfile });
    assert.equal(session.report.tableTextRuns, undefined);
    edit(session, 0, 0, "outside earlier profile");
    assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked"); session.dispose();
  }
  await assert.rejects(importPptx(encodeStructure(tableFixture()), { projection: "structure", editSaveProfile: "text-runs-v3" }), TypeError);
  const empty = await open(tableFixture(shape({ txBox: true, text: body() })));
  assert.deepEqual(empty.report.tableTextRuns, []); assert.deepEqual(empty.report.notesTextRuns, []);
  assert.equal(empty.report.textRuns[0].owner, "text-box"); empty.dispose();
});

test("multiple tables and nested rotated/flipped tables keep distinct run identities and source geometry", async () => {
  const f = tableFixture(table() + group(table({ id: "3", transform: tableTransform('rot="2700000" flipV="1"') })));
  const session = await open(f);
  edit(session, 0, 0, "only nested", 3);
  const saved = await save(session);
  const xml = f.parts["deck/z.xml"], at = xml.lastIndexOf(">R1C1</a:t>");
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), xml.slice(0, at) + xml.slice(at).replace(">R1C1</a:t>", ">only nested</a:t>"));
  assert.equal(saved.report.changes[0].elementId, session.document.slides[0].elements[1].children[0].id);
  assert.equal(session.report.tableTextRuns.length, 8);
  assert.equal(saved.report.changes[0].documentPath, "/slides/0/elements/1/children/0/rows/0/cells/0/content/0/runs/0/text");
  session.dispose();
});

test("repeated characters inside separate cells edit one raw atom rather than searching source text", async () => {
  const f = tableFixture(table({ rows: [tableRow([cell({ text: "same" }), cell({ text: "same" })], 50)] }));
  f.parts["deck/z.xml"] = f.parts["deck/z.xml"].replace("</a:tbl>", '<a:extLst><a:ext uri="urn:future"><x:value xmlns:x="urn:future">same</x:value></a:ext></a:extLst></a:tbl>');
  const session = await open(f); edit(session, 0, 1, "selected");
  const saved = await save(session), xml = f.parts["deck/z.xml"], at = xml.lastIndexOf(">same</a:t>");
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), xml.slice(0, at) + xml.slice(at).replace(">same</a:t>", ">selected</a:t>"));
  session.dispose();
});

test("empty source atoms are editable but absent bodies and synthetic empty paragraphs stay unbound", async () => {
  const f = tableFixture(table({ columns: [25, 25, 25, 25], rows: [tableRow([
    cell({ body: tableBody("<a:p><a:r><a:t/></a:r></a:p>") }), cell({ body: "" }),
    cell({ body: tableBody("<a:p/>") }), cell({ text: "control" }),
  ], 50)] }));
  const session = await open(f);
  assert.deepEqual(session.report.tableTextRuns.map(b => b.status), ["bound", "unmapped", "unmapped", "bound"]);
  edit(session, 0, 0, "inserted into atom");
  const saved = await save(session);
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), f.parts["deck/z.xml"].replace("<a:t/>", "<a:t>inserted into atom</a:t>"));
  for (const index of [1, 2]) {
    edit(session, 0, index, "no source"); assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
    edit(session, 0, index, "");
  }
  await save(session); session.dispose();
});

test("namespace aliases and inactive duplicate tables retain exact selected raw origins", async () => {
  const f = tableFixture(`<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:future"><mc:Choice Requires="x">${table()}</mc:Choice><mc:Fallback>${table()}</mc:Fallback></mc:AlternateContent>`);
  f.parts["deck/z.xml"] = f.parts["deck/z.xml"].replaceAll("<a:", "<d:").replaceAll("</a:", "</d:").replace('xmlns:a=', 'xmlns:d=');
  const session = await open(f); edit(session, 0, 0, "selected fallback");
  const xml = f.parts["deck/z.xml"], at = xml.lastIndexOf(">R1C1</d:t>");
  assert.equal(readGeneratedZip((await save(session)).bytes).get("deck/z.xml").toString(), xml.slice(0, at) + xml.slice(at).replace(">R1C1</d:t>", ">selected fallback</d:t>"));
  assert.ok(session.report.tableTextRuns.every(b => b.source.elementIndex === b.sourceElementIndex));
  session.dispose();
});

test("known table range/opaque references block the edited owner while whole-shape and other-table references survive", async () => {
  for (const [target, permitted] of [
    ['<p:spTgt spid="2"><p:txEl><p:charRg st="0" end="2"/></p:txEl></p:spTgt>', false],
    ['<p:spTgt spid=" +0002 "><p:graphicEl/></p:spTgt>', false],
    ['<p:spTgt spid="2" future="opaque"/>', false],
    ['<p:spTgt spid="2"/>', true], ['<p:spTgt spid="3"><p:txEl/></p:spTgt>', true],
  ]) {
    const f = tableFixture(table() + table({ id: "3" }));
    f.parts["deck/z.xml"] = f.parts["deck/z.xml"].replace("</p:sld>", `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:future"><mc:Choice Requires="x"><p:timing>${target}</p:timing></mc:Choice><mc:Fallback/></mc:AlternateContent></p:sld>`);
    const session = await open(f); edit(session, 0, 0, "changed");
    const plan = await session.prepareSave({ mode: "edit" });
    assert.equal(plan.status, permitted ? "ready" : "blocked");
    if (permitted) assert.ok(readGeneratedZip((await session.save(plan.plan)).bytes).get("deck/z.xml").toString().includes(target));
    else assert.equal(plan.report.diagnostics[0].code, "save-text-range-reference");
    session.dispose();
  }
});

test("cell hyperlinks, list/run styles, fields and unknown table/cell extensions retain their source bytes", async () => {
  const content = '<a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="4"/></a:pPr><a:r><a:rPr b="1"><a:hlinkClick r:id="url"/></a:rPr><a:t>linked</a:t></a:r><a:fld id="field" type="slidenum"><a:t>1</a:t></a:fld><a:endParaRPr i="1"/></a:p>';
  const props = '<a:tcPr><a:extLst><a:ext uri="urn:future"><x:value xmlns:x="urn:future">linked</x:value></a:ext></a:extLst></a:tcPr>';
  const f = tableFixture(table({ properties: '<a:tblPr firstRow="1"><a:tableStyleId>{style-identity}</a:tableStyleId></a:tblPr>', rows: [tableRow([cell({ body: tableBody(content), properties: props }), cell()], 50)] }));
  f.parts["deck/_rels/z.xml.rels"] = relationships([f.rel("layout", "slideLayout", "layout.xml"), { ...f.rel("url", "hyperlink", "https://example.invalid/?x=1&y=2"), TargetMode: "External" }]);
  const session = await open(f); edit(session, 0, 0, "link edit");
  const saved = await save(session);
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), f.parts["deck/z.xml"].replace(">linked</a:t>", ">link edit</a:t>"));
  unchanged(encodeStructure(f), saved.bytes);
  const reopened = await importPptx(saved.bytes, profile);
  assert.equal(reopened.document.slides[0].elements[0].rows[0].cells[0].content[0].runs[0].action.url, "https://example.invalid/?x=1&y=2");
  reopened.dispose(); session.dispose();
});

test("mixed source atoms and break runs remain uneditable and block otherwise supported table changes atomically", async () => {
  for (const content of [
    "<a:p><a:r><a:t>mixed<!--keep-->text</a:t></a:r></a:p>",
    "<a:p><a:br/></a:p>",
  ]) {
    const f = tableFixture(table({ rows: [tableRow([cell({ body: tableBody(content) }), cell({ text: "control" })], 50)] }));
    const session = await open(f); edit(session, 0, 1, "valid"); edit(session, 0, 0, "blocked");
    assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
    edit(session, 0, 0, content.includes("br/") ? "\n" : "mixedtext"); await save(session); session.dispose();
  }
});

test("styles, grid metrics, spans, row/cell topology and actions cannot hide in a supported table-character plan", async () => {
  const mutations = [
    ["style", e => { e.rows[0].cells[0].content[0].runs[0].style.bold = true; }],
    ["style", e => { e.rows[0].cells[0].style.margin.left = 9; }],
    ["geometry", e => { e.rows[0].height += 1; }], ["geometry", e => { e.columns[0] += 1; }],
    ["geometry", e => { e.box.width += 1; }], ["structure", e => { e.rows[0].cells[0].content[0].runs.push({ text: "new" }); }],
    ["other", e => { e.rows[0].cells[0].content[0].runs[0].action = { type: "url", url: "https://example.invalid/" }; }],
  ];
  for (const [kind, mutate] of mutations) {
    const session = await open(); edit(session, 1, 1, "valid"); modify(session, 2, mutate);
    const blocked = await session.prepareSave({ mode: "edit" });
    assert.equal(blocked.status, "blocked"); assert.ok(blocked.report.diagnostics.some(d => d.code === "save-edit-unsupported"));
    assert.ok(blocked.report.changes.some(c => c.kind === kind), JSON.stringify(blocked.report.changes));
    assert.ok(blocked.report.changes.some(c => c.kind === "text")); session.dispose();
  }
  const session = await open(), original = structuredClone(session.document.slides[0].elements[0]);
  modify(session, 2, e => { e.rows[0].cells = [{ ...e.rows[0].cells[0], colSpan: 2 }]; });
  assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  modify(session, 2, e => Object.assign(e, original)); edit(session, 0, 0, "restored"); await save(session); session.dispose();
});

test("unsupported sparse/zero/continuation-text tables acquire no bindings while unrelated text remains editable", async () => {
  for (const markup of [
    table({ columns: [0, 100] }), table({ rows: [tableRow([cell()])] }),
    table({ rows: [tableRow([cell({ attributes: 'gridSpan="2"' }), cell({ attributes: 'hMerge="1"', text: "hidden" })], 50)] }),
  ]) {
    const session = await open(tableFixture(markup + shape({ id: "3", txBox: true, text: body() })));
    assert.deepEqual(session.report.tableTextRuns, []);
    modify(session, 3, e => { e.content[0].runs[0].text = "safe text"; }); await save(session); session.dispose();
  }
});

test("exact undo restores original-byte no-op and table changes invalidate prepared plans without advancing baseline", async () => {
  const f = tableFixture(), input = encodeStructure(f), session = await open(f), original = structuredClone(session.document.slides[0].elements[0]);
  const noop = await session.prepareSave({ mode: "no-op" }); assert.equal(noop.status, "ready");
  edit(session, 0, 0, "edited"); const saved = await save(session);
  assert.equal((await session.prepareSave({ mode: "no-op" })).status, "blocked");
  edit(session, 1, 1, "stale"); await assert.rejects(session.save(saved.plan), code("save-snapshot-stale"));
  modify(session, 2, e => Object.assign(e, original));
  assert.equal(digest((await session.save(noop.plan)).bytes), digest(input)); session.dispose();
});

test("table provenance and complete change reports obey shared limits; failures permit valid retries", async () => {
  const many = tableFixture(table({ columns: [100], rows: [tableRow([cell({ body: tableBody(`<a:p>${"<a:r><a:t>x</a:t></a:r>".repeat(600)}</a:p>`) })], 50)] }));
  await assert.rejects(open(many, { sessionLimits: { maxReportFindings: 500 } }), code("import-limit-exceeded"));
  const repeated = `<a:p>${"<a:r><a:t>x</a:t></a:r>".repeat(260)}</a:p>`;
  const combined = notesFixture(notesShape({ text: body(repeated) }));
  combined.parts["deck/z.xml"] = combined.parts["deck/z.xml"].replace(shape({ txBox: true, text: body() }), table({ columns: [100], rows: [tableRow([cell({ body: tableBody(repeated) })], 50)] }));
  await assert.rejects(open(combined, { sessionLimits: { maxReportFindings: 500 } }), error => {
    assert.equal(error.code, "import-limit-exceeded"); assert.match(error.message, /Text run source bindings/); return true;
  });
  const session = await open(tableFixture(), { sessionLimits: { maxSaveChanges: 1, maxLivePlans: 1 } });
  edit(session, 0, 0, "one"); edit(session, 0, 1, "two");
  await assert.rejects(session.prepareSave({ mode: "edit" }), code("save-limit-exceeded"));
  edit(session, 0, 1, "R1C2"); edit(session, 0, 0, "invalid\u0001");
  const invalid = await session.prepareSave({ mode: "edit" }); assert.equal(invalid.status, "blocked");
  assert.equal(invalid.report.diagnostics[0].code, "save-text-candidate-unsupported");
  edit(session, 0, 0, "valid"); const saved = await save(session); saved.plan.dispose();
  const abort = new AbortController(); abort.abort();
  await assert.rejects(session.prepareSave({ mode: "edit", signal: abort.signal }), code("operation-aborted"));
  await save(session); session.dispose();
});

test("private alias reconciliation includes row/cell identity and blocks conflicting views of one raw atom", async () => {
  const session = await open(), baseline = normalizePresentation(session.document), candidate = structuredClone(baseline), first = session.report.tableTextRuns[0];
  baseline.slides[0].elements[0].rows[0].cells[1].content = structuredClone(baseline.slides[0].elements[0].rows[0].cells[0].content);
  candidate.slides[0].elements[0].rows[0].cells[1].content = structuredClone(baseline.slides[0].elements[0].rows[0].cells[0].content);
  const binding = { ...first, owner: "table-cell", baselineText: "R1C1", namespaceUri: tableFixture().A };
  const bindings = [binding, { ...binding, cellIndex: 1, columnIndex: 1 }];
  candidate.slides[0].elements[0].rows[0].cells[0].content[0].runs[0].text = "agreed";
  const conflict = await analyzeTextEdits(baseline, candidate, bindings, [], DEFAULT_SESSION_LIMITS, async () => {});
  assert.equal(conflict.diagnostics[0].code, "save-source-shared-conflict");
  candidate.slides[0].elements[0].rows[0].cells[1].content[0].runs[0].text = "agreed";
  const agreed = await analyzeTextEdits(baseline, candidate, bindings, [], DEFAULT_SESSION_LIMITS, async () => {});
  assert.deepEqual(agreed.diagnostics, []); assert.equal(agreed.parts.get("/deck/z.xml").length, 1);
  session.dispose();
});

test("UTF-16LE/BE table source edits preserve encoding and every byte outside approved character regions", async () => {
  for (const bigEndian of [false, true]) {
    const f = tableFixture(), parts = readGeneratedZip(encodeStructure(f)), xml = f.parts["deck/z.xml"].replace(/encoding="UTF-8"/i, 'encoding="UTF-16"'), bytes = Buffer.from(xml, "utf16le");
    parts.set("deck/z.xml", Buffer.concat([Buffer.from(bigEndian ? [254, 255] : [255, 254]), bigEndian ? bytes.swap16() : bytes]));
    const input = zip([...parts].map(([name, body]) => ({ name, body }))).bytes;
    const session = await importPptx(input, profile); edit(session, 0, 0, "编码🙂\r<&");
    const saved = await save(session), output = readGeneratedZip(saved.bytes).get("deck/z.xml");
    assert.deepEqual([...output.subarray(0, 2)], bigEndian ? [254, 255] : [255, 254]);
    const decoded = (bigEndian ? Buffer.from(output.subarray(2)).swap16() : output.subarray(2)).toString("utf16le");
    assert.equal(decoded, xml.replace(">R1C1</a:t>", ">编码🙂&#xD;&lt;&amp;</a:t>")); unchanged(input, saved.bytes); session.dispose();
  }
});

test("24 independently partitioned grids save every anchor at its physical column without continuation drift", async () => {
  let seed = 8367;
  const random = max => { seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % max; };
  for (let sample = 0; sample < 24; sample++) {
    const height = 1 + random(4), width = 1 + random(5), rectangles = [{ x: 0, y: 0, width, height }];
    for (let split = 0; split < 7; split++) {
      const at = random(rectangles.length), rect = rectangles[at];
      if (rect.width > 1 && (rect.height === 1 || random(2))) {
        const n = 1 + random(rect.width - 1); rectangles.splice(at, 1, { ...rect, width: n }, { ...rect, x: rect.x + n, width: rect.width - n });
      } else if (rect.height > 1) {
        const n = 1 + random(rect.height - 1); rectangles.splice(at, 1, { ...rect, height: n }, { ...rect, y: rect.y + n, height: rect.height - n });
      }
    }
    const rows = [], expected = [];
    for (let y = 0; y < height; y++) {
      const cells = []; let coreCell = 0;
      for (let x = 0; x < width; x++) {
        const rect = rectangles.find(r => x >= r.x && x < r.x + r.width && y >= r.y && y < r.y + r.height);
        if (rect.x === x && rect.y === y) {
          cells.push(cell({ text: `cell-${y}-${x}`, attributes: `gridSpan="${rect.width}" rowSpan="${rect.height}"` }));
          expected.push([y, coreCell++, x]);
        } else cells.push(cell({ body: "", attributes: `${x > rect.x ? 'hMerge="1"' : ""} ${y > rect.y ? 'vMerge="1"' : ""}` }));
      }
      rows.push(tableRow(cells, 10));
    }
    const f = tableFixture(table({ columns: Array(width).fill(20), rows, transform: tableTransform("", width * 20, height * 10) })), session = await open(f);
    assert.deepEqual(session.report.tableTextRuns.map(b => [b.rowIndex, b.cellIndex, b.columnIndex]), expected);
    for (const [row, cellIndex, column] of expected) edit(session, row, cellIndex, `edit-${row}-${column}`);
    const saved = await save(session);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), f.parts["deck/z.xml"].replaceAll(/>cell-(\d+)-(\d+)<\/a:t>/g, ">edit-$1-$2</a:t>"));
    session.dispose();
  }
});

test("three save/reimport rounds retain stable merge identities, unknown source content and output size", async () => {
  for (const strict of [false, true]) {
    const f = tableFixture(merged(), strict);
    f.parts["orphan.xml"] = '<future xmlns="urn:future">keep</future>';
    let input = encodeStructure(f), previousSize, identities;
    for (let round = 1; round <= 3; round++) {
      const session = await importPptx(input, profile), current = session.report.tableTextRuns.map(b => [b.elementId, b.rowIndex, b.cellIndex, b.columnIndex, b.sourceElementIndex]);
      if (identities) assert.deepEqual(current, identities); identities = current;
      edit(session, 1, 0, `Round ${round}`); const saved = await save(session);
      unchanged(input, saved.bytes);
      if (previousSize) assert.equal(saved.bytes.length, previousSize);
      previousSize = saved.bytes.length; input = saved.bytes; session.dispose();
    }
  }
});

const borderProfile = { ...profile, tableCellBorderWidthSaveProfile: "direct-v1" };
const line = (side, units) => `<a:ln${side}${units === undefined ? "" : " w='" + units + "'"}><!--keep--><a:solidFill><a:srgbClr val="456789"/></a:solidFill></a:ln${side}>`;
const uniformLines = units => [..."LRTB"].map(side => line(side, units)).join("");

test("per-side and uniform border widths patch only their physical lines over three saves in both dialects", async () => {
  for (const strict of [false, true]) {
    const fixture = withMargins(strict);
    let single = "012700", uniform = "25400", text = "Bottom right";
    let xml = fixture.parts["deck/z.xml"] = fixture.parts["deck/z.xml"]
      .replace('Top right</a:t></a:r></a:p></a:txBody><a:tcPr/>', `Top right</a:t></a:r></a:p></a:txBody><a:tcPr>${uniformLines(uniform)}</a:tcPr>`)
      .replace("<!--unchanged-->", "<!--unchanged-->" + line("R", single));
    let bytes = encodeStructure(fixture);
    for (const [nextSingle, nextUniform] of [["1", "38100"], ["0", "12701"], ["20116800", "6350"]]) {
      const session = await importPptx(bytes, borderProfile);
      try {
        const sources = session.report.tableCellBorderWidthSources;
        assert.ok(Object.isFrozen(sources));
        assert.deepEqual(sources.map(({ field, expectedEmu }) => [field.rowIndex, field.cellIndex, field.side, field.uniform, expectedEmu]),
          [...["left", "right", "top", "bottom"].map(side => [0, 1, side, true, Number(uniform)]), [1, 0, "right", false, Number(single)]]);
        assert.match(sources[4].source.path, /a:tr\[2\]\/a:tc\[3\]\/a:tcPr\[1\]\/a:lnR\[1\]\/@w$/);
        modify(session, 2, table => {
          table.rows[0].cells[1].style.stroke.width = Number(nextUniform) / 12700;
          table.rows[1].cells[0].style.borders.right.width = Number(nextSingle) / 12700;
        });
        edit(session, 1, 0, text + "!");
        const saved = await save(session);
        assert.deepEqual(saved.report.changes.flatMap(item => item.tableCellBorderWidth?.sides ?? []), ["left", "right", "top", "bottom", "right"]);
        xml = xml.replace(uniformLines(uniform), uniformLines(nextUniform)).replace("<!--unchanged-->" + line("R", single), "<!--unchanged-->" + line("R", nextSingle)).replace(">" + text + "</a:t>", ">" + text + "!</a:t>");
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), xml);
        unchanged(bytes, saved.bytes);
        bytes = saved.bytes; uniform = nextUniform; single = nextSingle; text += "!";
      } finally { session.dispose(); }
    }
  }
});

test("implicit, merged, incomplete uniform and inexact widths cannot leak into mixed saves", async t => {
  const fixture = tableFixture(merged().replaceAll("<a:tcPr/>", "<a:tcPr>" + uniformLines("12700") + "</a:tcPr>")
    .replace("Top right</a:t></a:r></a:p></a:txBody><a:tcPr>" + line("L", "12700"), "Top right</a:t></a:r></a:p></a:txBody><a:tcPr>" + line("L")));
  await assert.rejects(open(fixture, { ...borderProfile, editSaveProfile: "text-runs-v2" }), TypeError);
  const ordinary = await open(fixture), session = await open(fixture, borderProfile);
  t.after(() => { ordinary.dispose(); session.dispose(); });
  assert.equal(ordinary.report.tableCellBorderWidthSources, undefined);
  assert.deepEqual(session.report.tableCellBorderWidthSources.map(item => item.field.rowIndex), [1, 1, 1, 1]);
  const slide = session.document.slides[0], original = slide.elements[0];
  for (const [row, col, width] of [[0, 0, 2], [0, 1, 2], [1, 0, 1.000001], [1, 0, 1585]]) {
    slide.replaceElement(original.id, original);
    edit(session, 1, 0, "mixed");
    modify(session, 2, table => { table.rows[row].cells[col].style.stroke.width = width; });
    assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  }
  slide.replaceElement(original.id, original);
  modify(session, 2, table => { table.rows[1].cells[0].style.stroke.width = 2; });
  await assert.rejects(session.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  await save(session);
});

test("border edits refuse a change of source identity from per-side to uniform and can retry", async t => {
  const lines = uniformLines("12700").replace(line("L", "12700"), line("L", "25400"));
  const session = await open(tableFixture(table({ rows: [tableRow([cell({ properties: `<a:tcPr>${lines}</a:tcPr>` }), cell()], 50)] })), borderProfile);
  t.after(() => session.dispose());
  const resize = width => modify(session, 2, table => { table.rows[0].cells[0].style.borders.left.width = width; });
  resize(1);
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "blocked");
  assert.ok(plan.report.diagnostics.some(item => item.code === "save-edit-unsupported" && item.message.includes("uniform stroke")));
  resize(3);
  await save(session);
});

const mergedBorderProfile = { ...profile, tableCellBorderWidthSaveProfile: "merged-v2" };
function perimeterTable(widths, text = "Anchor") {
  const [left, right, top, bottom] = widths;
  const properties = lines => `<a:tcPr>${lines}</a:tcPr>`;
  return group(table({ columns: [30, 30, 40], rows: [
    tableRow([
      cell({ attributes: 'gridSpan="2" rowSpan="2"', text, properties: properties(line("L", left) + line("T", top)) }),
      cell({ attributes: 'hMerge="1"', body: "", properties: properties(line("R", right) + line("T", top) + line("B", "8888")) }),
      cell({ text: "Neighbor", properties: properties(line("L", "12700")) }),
    ]),
    tableRow([
      cell({ attributes: 'vMerge="1"', body: "", properties: properties(line("L", left) + line("B", bottom) + line("R", "7777")) }),
      cell({ attributes: 'vMerge="1" hMerge="1"', body: "", properties: properties(line("R", right) + line("B", bottom)) }),
      cell({ text: "Control" }),
    ], 30),
  ] }));
}

test("merged perimeter edits preserve internal lines, neighbors and merge flags over three mixed saves in both dialects", async () => {
  for (const strict of [false, true]) for (const uniform of [true, false]) {
    const widths = units => uniform ? Array(4).fill(units) : ["12700", units, "25400", units];
    let units = "012700", text = "Anchor";
    let bytes = encodeStructure(tableFixture(perimeterTable(widths(units), text), strict));
    for (const next of ["19050", "1", "38100"]) {
      const session = await importPptx(bytes, mergedBorderProfile);
      try {
        const sources = session.report.tableCellBorderWidthSources.filter(item => item.field.segmentIndex !== undefined);
        assert.deepEqual(sources.map(({ field }) => [field.side, field.segmentIndex, field.uniform]),
          ["left", "right", "top", "bottom"].flatMap(side => [[side, 0, uniform], [side, 1, uniform]]));
        assert.deepEqual(sources.map(item => item.expectedEmu), widths(units).flatMap(value => [Number(value), Number(value)]));
        assert.equal(new Set(sources.map(item => item.source.elementIndex)).size, 8);
        assert.match(sources[7].source.path, /a:tr\[2\]\/a:tc\[2\]\/a:tcPr\[1\]\/a:lnB\[1\]\/@w$/);
        modify(session, 2, table => {
          const style = table.rows[0].cells[0].style, width = Number(next) / 12700;
          if (uniform) style.stroke.width = width;
          else { style.borders.right.width = width; style.borders.bottom.width = width; }
        });
        edit(session, 0, 0, text + "!");
        const saved = await save(session);
        assert.deepEqual(saved.report.changes.flatMap(item => item.tableCellBorderWidth?.sides ?? []),
          uniform ? ["left", "right", "top", "bottom"] : ["bottom", "right"]);
        const expected = tableFixture(perimeterTable(widths(next), text + "!"), strict);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), expected.parts["deck/z.xml"]);
        unchanged(bytes, saved.bytes);
        bytes = saved.bytes; text += "!"; units = next;
      } finally { session.dispose(); }
    }
  }
});

test("merged border admission requires complete explicit matching outer segments and a separate opt-in", async t => {
  const markup = perimeterTable(Array(4).fill("12700"));
  const legacy = await open(tableFixture(markup), borderProfile);
  t.after(() => legacy.dispose());
  assert.deepEqual(legacy.report.tableCellBorderWidthSources.map(source => source.field.cellIndex), [1]);
  await assert.rejects(open(tableFixture(markup), { ...mergedBorderProfile, editSaveProfile: "text-runs-v2" }), TypeError);
  const incomplete = markup.replace(line("B", "12700"), line("B"));
  const session = await open(tableFixture(incomplete), mergedBorderProfile);
  t.after(() => session.dispose());
  assert.deepEqual(session.report.tableCellBorderWidthSources.map(source => source.field.cellIndex), [1]);
  edit(session, 0, 0, "Mixed");
  modify(session, 2, table => { table.rows[0].cells[0].style.stroke.width = 2; });
  assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  const unequal = await open(tableFixture(markup.replace(line("B", "12700"), line("B", "25400"))), mergedBorderProfile);
  t.after(() => unequal.dispose());
  assert.deepEqual(unequal.report.tableCellBorderWidthSources.filter(item => item.field.cellIndex === 0).map(item => item.field.side),
    ["left", "left", "right", "right", "top", "top"]);
  modify(unequal, 2, table => { table.rows[0].cells[0].style.borders.top.width = 3; });
  await assert.rejects(unequal.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const saved = await save(unequal);
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(),
    tableFixture(markup.replace(line("B", "12700"), line("B", "25400")).replaceAll(line("T", "12700"), line("T", "38100"))).parts["deck/z.xml"]);
});

test("merged anchor hints must agree with the outer edge and incomplete uniform owners remain blocked", async t => {
  const markup = perimeterTable(Array(4).fill("12700"));
  for (const hint of [line("R", "25400"), line("R"), line("R", "12700").replace("456789", "654321")]) {
    const fixture = tableFixture(markup.replace(line("L", "12700"), line("L", "12700") + hint));
    const session = await open(fixture, mergedBorderProfile);
    t.after(() => session.dispose());
    assert.deepEqual(session.report.tableCellBorderWidthSources.map(item => item.field.cellIndex), [1]);
    modify(session, 2, table => { table.rows[0].cells[0].style.stroke.width = 4; });
    assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  }
});

test("merged line inventory charges each retained physical segment against the import limit", async () => {
  const count = 260;
  const cells = Array.from({ length: count }, (_, i) => cell({
    attributes: i ? 'hMerge="1"' : `gridSpan="${count}"`,
    properties: `<a:tcPr>${line("T", "12700")}${line("B", "25400")}</a:tcPr>`,
  }));
  const fixture = tableFixture(table({ columns: Array(count).fill(1), rows: [tableRow(cells, 50)], transform: tableTransform("", count, 50) }));
  await assert.rejects(open(fixture, { ...mergedBorderProfile, sessionLimits: { maxReportFindings: 500 } }),
    error => error.code === "import-limit-exceeded" && error.message.includes("Merged perimeter"));
  const session = await open(fixture, mergedBorderProfile);
  try {
    assert.equal(session.report.tableCellBorderWidthSources.length, 520);
    modify(session, 2, table => { table.rows[0].cells[0].style.borders.top.width = 3; });
    const saved = await save(session);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), fixture.parts["deck/z.xml"].replaceAll(line("T", "12700"), line("T", "38100")));
  } finally { session.dispose(); }
});

test("straight cell borders admit one empty round join without relaxing cap, arrow or compound guards", async () => {
  const variants = [
    ["<a:round/>", ""],
    ["<a:round> <!--retain--> </a:round>", 'cap="flat" cmpd="sng" algn="ctr"'],
    ["<a:round/><a:miter/>", "", "0"],
    ["<a:round/><a:round/>", ""],
    ['<a:round lim="1"/>', ""],
    ["<a:round><a:extLst/></a:round>", ""],
    ["<a:round>bad</a:round>", ""],
    ['<a:round xmlns:a="urn:other"/>', ""],
    ["<a:round/>", 'cap="rnd"'],
    ["<a:round/>", 'cmpd="dbl"'],
    ['<a:round/><a:headEnd type="triangle"/>', ""],
  ];
  for (const strict of [false, true]) {
    const cells = variants.map(([join, attrs, width = "28575"], i) => cell({ text: String(i),
      properties: `<a:tcPr><a:lnL w="${width}" ${attrs}><a:solidFill><a:srgbClr val="123456"/></a:solidFill>${join}</a:lnL></a:tcPr>` }));
    const fixture = tableFixture(table({ columns: cells.map(() => 10), rows: [tableRow(cells, 50)], transform: tableTransform("", cells.length * 10, 50) }), strict);
    const session = await open(fixture, borderProfile);
    try {
      assert.deepEqual(session.report.tableCellBorderWidthSources.map(item => [item.field.cellIndex, item.expectedEmu]), [[0, 28575], [1, 28575]]);
      const styles = session.document.slides[0].elements[0].rows[0].cells.map(item => item.style.borders.left);
      assert.deepEqual(styles.slice(0, 2).map(item => [item.width, item.paint.color]), [[2.25, "123456"], [2.25, "123456"]]);
      assert.ok(styles.slice(2).every(item => item.paint.type === "none" && item.width === 0));
      modify(session, 2, table => { table.rows[0].cells[1].style.borders.left.width = 3; });
      const saved = await save(session);
      unchanged(encodeStructure(fixture), saved.bytes);
      assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(),
        fixture.parts["deck/z.xml"].replace('w="28575" cap="flat"', 'w="38100" cap="flat"'));
    } finally { session.dispose(); }
  }
});

test("matching zero-width continuations bind only when both strokes are supported", async t => {
  const zero = '<a:lnB w="0"><a:noFill/></a:lnB>';
  const invalid = '<a:lnB w="0"><a:noFill/><a:round/><a:miter/></a:lnB>';
  const markup = perimeterTable(["12700", "25400", "38100", "0"]).replaceAll(line("B", "0"), zero);
  for (const [xml, expected] of [[markup, 2], [markup.replaceAll(zero, invalid), 0]]) {
    const session = await open(tableFixture(xml), mergedBorderProfile);
    t.after(() => session.dispose());
    assert.equal(session.report.tableCellBorderWidthSources.filter(item => item.field.side === "bottom").length, expected);
    modify(session, 2, table => { table.rows[0].cells[0].style.borders.bottom.width = 2; });
    if (expected) await save(session);
    else assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  }
});

function conflictingBorders(lastTop = line("T", "12700"), lastLeft = line("L", "12700")) {
  const slot = (attributes, lines, text) => cell({ attributes, properties: `<a:tcPr>${lines}</a:tcPr>`, ...(text ? { text } : { body: "" }) });
  const oldRight = line("R", "63500"), oldBottom = line("B", "63500");
  return table({ columns: [30, 30, 40], rows: [
    tableRow([slot('gridSpan="2" rowSpan="2"', line("R", "12700") + line("B", "12700"), "Anchor"),
      slot('hMerge="1"', oldRight), slot("", line("L", "12700"), "A")]),
    tableRow([slot('vMerge="1"', oldBottom), slot('hMerge="1" vMerge="1"', oldRight + oldBottom), slot("", lastLeft, "B")]),
    tableRow([slot("", line("T", "12700"), "C"), slot("", lastTop, "D"), slot("", line("R", "25400"), "Control")], 10),
  ] });
}

test("merged preview uses corroborated direct anchor lines and protects both owners through text saves", async t => {
  for (const strict of [false, true]) {
    const fixture = tableFixture(conflictingBorders(), strict);
    const session = await open(fixture, mergedBorderProfile);
    t.after(() => session.dispose());
    const widths = s => {
      const borders = s.document.slides[0].elements[0].rows[0].cells[0].style.borders;
      return [borders.right.width, borders.bottom.width];
    };
    assert.deepEqual(widths(session), [1, 1]);
    const conflicts = session.report.findings.filter(f => f.operation === "import" && f.reason.includes("confirmed by all adjacent cells"));
    assert.equal(conflicts.length, 2);
    for (const conflict of conflicts) assert.match(conflict.source.path, /tr\[1\]\/a:tc\[1\]\/a:tcPr\[1\]\/a:ln[RB]\[1\]$/);
    assert.deepEqual(session.report.tableCellBorderWidthSources.map(({ field }) => [field.rowIndex, field.cellIndex, field.side]), [[2, 2, "right"]]);
    edit(session, 0, 0, "Updated");
    const saved = await save(session);
    unchanged(encodeStructure(fixture), saved.bytes);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), fixture.parts["deck/z.xml"].replace("Anchor", "Updated"));
    const reopened = await importPptx(saved.bytes, mergedBorderProfile);
    t.after(() => reopened.dispose());
    assert.deepEqual(widths(reopened), [1, 1]);
    modify(reopened, 2, table => {
      table.rows[2].cells[2].style.borders.right.width = 3;
      table.rows[2].cells[1].style.borders.top.width = 2;
    });
    assert.equal((await reopened.prepareSave({ mode: "edit" })).status, "blocked");
  }
});

test("missing, implicit or disagreeing neighbors keep the perimeter and do not lock partial matches", async t => {
  for (const mismatch of ["", line("T"), line("T", "25400"), line("T", "12700").replace("456789", "ABCDEF")]) {
    const session = await open(tableFixture(conflictingBorders(mismatch, "")), mergedBorderProfile);
    t.after(() => session.dispose());
    const borders = session.document.slides[0].elements[0].rows[0].cells[0].style.borders;
    assert.deepEqual([borders.bottom.width, borders.right.width], [5, 5]);
    assert.ok(session.report.tableCellBorderWidthSources.some(({ field }) => field.rowIndex === 2 && field.cellIndex === 0 && field.side === "top"));
    assert.ok(session.report.tableCellBorderWidthSources.some(({ field }) => field.rowIndex === 0 && field.cellIndex === 1 && field.side === "left"));
  }
});

const sharedBorderProfile = { ...profile, tableCellBorderWidthSaveProfile: "shared-v3" };
function changeSharedWidths(session, [anchor, first, second], both = false) {
  modify(session, 2, table => {
    const [a, b, c] = table.rows.map(row => row.cells);
    a[0].style.borders.bottom.width = anchor;
    c[0].style.borders.top.width = first;
    c[1].style.borders.top.width = second;
    if (both) {
      a[0].style.borders.right.width = anchor;
      a[1].style.borders.left.width = first;
      b[0].style.borders.left.width = second;
    }
  });
}

test("shared-v3 writes two complete shared edges with text over three rounds in both dialects", async () => {
  for (const strict of [false, true]) {
    let markup = conflictingBorders(), before = encodeStructure(tableFixture(markup, strict));
    let previous = "12700", perimeter = "63500", text = "Anchor";
    for (const next of ["63500", "25401", "12700"]) {
      const session = await importPptx(before, sharedBorderProfile);
      try {
        const sources = session.report.tableCellBorderWidthSources;
        for (const side of ["bottom", "right"]) {
          const lines = sources.filter(({ field }) => field.sharedEdge?.side === side);
          assert.equal(lines.length, 5);
          for (const { field } of lines) assert.deepEqual(field.sharedEdge, { rowIndex: 0, cellIndex: 0, side, span: 2 });
          assert.deepEqual(lines.map(item => item.expectedEmu), [perimeter, perimeter, previous, previous, previous].map(Number));
        }
        changeSharedWidths(session, Array(3).fill(Number(next) / 12700), true);
        edit(session, 0, 0, text + "!");
        const saved = await save(session);
        assert.equal(saved.report.changes.filter(c => c.tableCellBorderWidth).length, 6);
        unchanged(before, saved.bytes);
        text += "!";
        markup = conflictingBorders().replaceAll("w='12700'", "w='" + next + "'").replaceAll("w='63500'", "w='" + next + "'").replace("Anchor", text);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(markup, strict).parts["deck/z.xml"]);
        previous = perimeter = next;
        before = saved.bytes;
      } finally { session.dispose(); }
    }
  }
});

test("shared-v3 rejects partial, divergent and invisible edits atomically and allows a corrected retry", async t => {
  const fixture = tableFixture(conflictingBorders());
  await assert.rejects(open(fixture, { ...sharedBorderProfile, editSaveProfile: "text-runs-v2" }), TypeError);
  const session = await open(fixture, sharedBorderProfile);
  t.after(() => session.dispose());
  edit(session, 0, 0, "Mixed");
  for (const values of [[2, 1, 1], [1, 2, 2], [2, 2, 1], [2, 2, 3], [0, 0, 0]]) {
    changeSharedWidths(session, values);
    const plan = await session.prepareSave({ mode: "edit" });
    assert.equal(plan.status, "blocked");
    assert.ok(plan.report.diagnostics.some(d => d.code === "save-edit-unsupported" && d.message.includes("shared table edge")));
  }
  changeSharedWidths(session, [2, 2, 2]);
  const saved = await save(session);
  const xml = readGeneratedZip(saved.bytes).get("deck/z.xml").toString();
  assert.equal(xml, fixture.parts["deck/z.xml"].replace("Anchor", "Mixed").replace(/<a:ln[BT] w='\d+'/g, tag => tag.replace(/\d+/, "25400")));
});

test("shared-v3 withholds the entire group when one physical source is implicit or one facing stroke is uniform", async t => {
  const missing = conflictingBorders().replaceAll(line("B", "63500"), line("B"));
  const uniform = conflictingBorders().replace(line("T", "12700"), uniformLines("12700"));
  for (const markup of [missing, uniform]) {
    const session = await open(tableFixture(markup), sharedBorderProfile);
    t.after(() => session.dispose());
    const sources = session.report.tableCellBorderWidthSources;
    assert.equal(sources.filter(item => item.field.sharedEdge?.side === "right").length, 5);
    assert.equal(sources.some(({ field }) => field.side === "bottom" || field.side === "top"), false);
  }
});

test("shared-v3 charges every logical change and rejects cancelled and stale saves", async t => {
  const fixture = tableFixture(conflictingBorders());
  const limited = await open(fixture, { ...sharedBorderProfile, sessionLimits: { maxSaveChanges: 2 } });
  t.after(() => limited.dispose());
  changeSharedWidths(limited, [2, 2, 2]);
  await assert.rejects(limited.prepareSave({ mode: "edit" }), code("save-limit-exceeded"));
  const session = await open(fixture, sharedBorderProfile);
  t.after(() => session.dispose());
  changeSharedWidths(session, [2, 2, 2]);
  await assert.rejects(session.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  changeSharedWidths(session, [3, 3, 3]);
  await assert.rejects(session.save(plan.plan), code("save-snapshot-stale"));
  const saved = await save(session);
  assert.equal(saved.report.changes.length, 3);
});

test("unequal visible continuations yield to a corroborated anchor on both axes and preserve individual XML baselines", async t => {
  const markup = conflictingBorders().replace(line("B", "63500"), line("B", "50800").replace("456789", "112233"))
    .replace(line("R", "63500"), line("R", "38100"));
  for (const strict of [false, true]) {
    const fixture = tableFixture(markup, strict);
    for (const options of [borderProfile, mergedBorderProfile, sharedBorderProfile]) {
      const session = await open(fixture, options);
      t.after(() => session.dispose());
      const edges = session.document.slides[0].elements[0].rows[0].cells[0].style.borders;
      assert.deepEqual([edges.right.width, edges.bottom.width, edges.bottom.paint.color], [1, 1, "456789"]);
      const findings = session.report.findings.filter(f => f.operation === "import");
      assert.equal(findings.filter(f => f.reason.includes("confirmed by all adjacent cells")).length, 2);
      assert.ok(!findings.some(f => /Unequal or partially missing/.test(f.reason)));
      const sources = session.report.tableCellBorderWidthSources;
      if (options !== sharedBorderProfile) {
        assert.deepEqual(sources.map(({ field }) => [field.rowIndex, field.cellIndex, field.side]), [[2, 2, "right"]]);
        modify(session, 2, table => { table.rows[1].cells[0].style.borders.left.width = 3; });
        assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
        continue;
      }
      const widths = side => sources.filter(s => s.field.sharedEdge?.side === side).map(s => s.expectedEmu);
      assert.deepEqual(widths("bottom"), [50800, 63500, 12700, 12700, 12700]);
      assert.deepEqual(widths("right"), [38100, 63500, 12700, 12700, 12700]);
      const noop = await session.prepareSave({ mode: "no-op" });
      assert.equal(noop.status, "ready");
      assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), Buffer.from(encodeStructure(fixture)));
      changeSharedWidths(session, [3, 3, 3], true);
      const saved = await save(session);
      const xml = readGeneratedZip(saved.bytes).get("deck/z.xml").toString();
      assert.equal(xml, fixture.parts["deck/z.xml"].replace(/w='(12700|50800|63500)'/g, "w='38100'"));
      const reopened = await importPptx(saved.bytes, sharedBorderProfile);
      t.after(() => reopened.dispose());
      assert.equal(reopened.report.tableCellBorderWidthSources.filter(s => s.field.sharedEdge && s.expectedEmu === 38100).length, 10);
    }
  }
});

test("missing, hidden, unsupported or unconfirmed segments never authorize a merged width", async t => {
  const old = line("B", "63500"), varied = line("B", "50800");
  for (const markup of [
    ...["", line("B", "0"), '<a:lnB w="12700"><a:noFill/></a:lnB>', varied.replace("<a:lnB", '<a:lnB cmpd="dbl"')].map(part => conflictingBorders().replace(old, part)),
    conflictingBorders(line("T", "38100")).replace(old, varied),
    conflictingBorders().replace(old, varied).replace(line("B", "12700"), line("B")),
  ]) {
    const session = await open(tableFixture(markup), sharedBorderProfile);
    t.after(() => session.dispose());
    assert.ok(!session.report.tableCellBorderWidthSources.some(s => s.field.side === "bottom" || s.field.sharedEdge?.side === "bottom"));
    assert.ok(session.report.findings.some(f => /physical bottom border segments/.test(f.reason)));
    assert.equal(session.report.tableCellBorderWidthSources.filter(s => s.field.sharedEdge?.side === "right").length, 5);
  }
});

const segmentProfile = { ...profile, tableCellBorderWidthSaveProfile: "segments-v4" };
function segmentedWidths(first = "12700", second = "25400") {
  return conflictingBorders(line("T", second), line("L", second))
    .replace(line("R", "63500"), line("R", first)).replace(line("R", "63500"), line("R", second))
    .replace(line("B", "63500"), line("B", first)).replace(line("B", "63500"), line("B", second))
    .replaceAll("w='12700'", "w='" + first + "'");
}

test("segments-v4 links individual widths to exact slots and only the first anchor hint in both dialects", async () => {
  for (const strict of [false, true]) {
    let first = "12700", second = "25400", bytes = encodeStructure(tableFixture(segmentedWidths(), strict));
    for (const [index, next] of [[0, "63501"], [1, "38100"], [0, "12700"]]) {
      const session = await importPptx(bytes, segmentProfile);
      try {
        const links = session.report.tableCellBorderWidthSources.filter(s => s.field.segmentOf);
        assert.equal(links.length, 10);
        for (const side of ["right", "bottom"]) {
          const group = links.filter(s => s.field.segmentOf.side === side && s.field.segmentOf.index === index);
          assert.deepEqual(group.map(s => s.field.segmentOf.role), index ? ["facing", "perimeter"] : ["facing", "perimeter", "anchor"]);
          assert.ok(group.every(s => s.expectedEmu === Number(index ? second : first)));
        }
        const noop = await session.prepareSave({ mode: "no-op" });
        assert.equal(digest((await session.save(noop.plan)).bytes), digest(bytes));
        modify(session, 2, table => {
          table.rows[index].cells[index ? 0 : 1].style.borders.left.width = Number(next) / 12700;
          table.rows[2].cells[index].style.borders.top.width = Number(next) / 12700;
        });
        const saved = await save(session);
        assert.equal(saved.report.changes.length, 2);
        unchanged(bytes, saved.bytes);
        if (index) second = next; else first = next;
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(segmentedWidths(first, second), strict).parts["deck/z.xml"]);
        bytes = saved.bytes;
      } finally { session.dispose(); }
    }
  }
});

test("segments-v4 withholds disputed facing lines, rejects zero and keeps whole-edge precedence", async t => {
  const markup = segmentedWidths("38100");
  const legacy = await open(tableFixture(markup), sharedBorderProfile);
  t.after(() => legacy.dispose());
  assert.ok(!legacy.report.tableCellBorderWidthSources.some(s => s.field.segmentOf));
  for (const replacement of ["", line("R"), line("R", "25400").replace("456789", "EEEEEE")]) {
    const partial = await open(tableFixture(markup.replace(line("R", "25400"), replacement)), segmentProfile);
    t.after(() => partial.dispose());
    assert.ok(!partial.report.tableCellBorderWidthSources.some(({ field: f }) => f.rowIndex === 1 && f.cellIndex === 0 && f.side === "left"), replacement);
    modify(partial, 2, table => { table.rows[1].cells[0].style.borders.left.width = 4; });
    edit(partial, 0, 0, "Do not save");
    assert.equal((await partial.prepareSave({ mode: "edit" })).status, "blocked");
  }
  const whole = await open(tableFixture(conflictingBorders().replace(line("R", "63500"), line("R", "50800"))), segmentProfile);
  t.after(() => whole.dispose());
  assert.equal(whole.report.tableCellBorderWidthSources.filter(s => s.field.sharedEdge).length, 10);
  assert.ok(!whole.report.tableCellBorderWidthSources.some(s => s.field.segmentOf));
  const session = await open(tableFixture(markup), segmentProfile);
  t.after(() => session.dispose());
  const set = width => modify(session, 2, table => { table.rows[0].cells[1].style.borders.left.width = width; });
  set(0);
  assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  set(2);
  await save(session);
  set(4);
  await save(session);
});

test("segments-v4 writes single-row and single-column starts once without aliasing the anchor", async t => {
  const slot = (attributes, lines, text) => cell({ attributes, properties: `<a:tcPr>${lines}</a:tcPr>`, ...(text ? { text } : { body: "" }) });
  for (const horizontal of [false, true]) {
    const make = width => table({ columns: [50, 50], rows: horizontal ? [
      tableRow([slot('gridSpan="2"', line("B", width), "Merged"), slot('hMerge="1"', line("B", "25400"))]),
      tableRow([slot("", line("T", width), "One"), slot("", line("T", "25400"), "Two")], 30),
    ] : [
      tableRow([slot('rowSpan="2"', line("R", width), "Merged"), slot("", line("L", width), "One")]),
      tableRow([slot('vMerge="1"', line("R", "25400")), slot("", line("L", "25400"), "Two")], 30),
    ] });
    const s = await open(tableFixture(make("12700")), segmentProfile);
    t.after(() => s.dispose());
    assert.deepEqual(s.report.tableCellBorderWidthSources.map(item => item.field.segmentOf.role), ["facing", "perimeter", "facing", "perimeter"]);
    modify(s, 2, table => {
      const facing = horizontal ? table.rows[1].cells[0] : table.rows[0].cells[1];
      facing.style.borders[horizontal ? "top" : "left"].width = 3;
    });
    const saved = await save(s);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(make("38100")).parts["deck/z.xml"]);
    modify(s, 2, table => {
      const facing = horizontal ? table.rows[1].cells[0] : table.rows[0].cells[1];
      facing.style.borders[horizontal ? "top" : "left"].width = 2;
    });
    const uniform = await save(s);
    assert.equal(readGeneratedZip(uniform.bytes).get("deck/z.xml").toString(), tableFixture(make("25400")).parts["deck/z.xml"]);
  }
});

test("equalized bottom and right segments rebind as shared edges, retain text and accept a subsequent shared save", async t => {
  for (const strict of [false, true]) {
    const before = encodeStructure(tableFixture(segmentedWidths(), strict));
    const s = await importPptx(before, segmentProfile);
    t.after(() => s.dispose());
    modify(s, 2, table => {
      table.rows[1].cells[0].style.borders.left.width = 1;
      table.rows[2].cells[1].style.borders.top.width = 1;
    });
    edit(s, 0, 0, "Joined");
    const requested = normalizePresentation(s.document);
    const saved = await save(s);
    assert.deepEqual(normalizePresentation(s.document), requested);
    assert.equal(saved.report.changes.length, 3);
    unchanged(before, saved.bytes);
    const expected = width => tableFixture(segmentedWidths(width, width).replace("Anchor", "Joined"), strict).parts["deck/z.xml"];
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), expected("12700"));
    const next = await importPptx(saved.bytes, segmentProfile);
    t.after(() => next.dispose());
    const widths = next.report.tableCellBorderWidthSources;
    assert.ok(!widths.some(s => s.field.segmentOf));
    assert.equal(widths.filter(s => s.field.sharedEdge).length, 10);
    changeSharedWidths(next, [3, 3, 3], true);
    const updated = await save(next);
    assert.equal(readGeneratedZip(updated.bytes).get("deck/z.xml").toString(), expected("38100"));
  }
});

test("uniform conversion requires unchanged neighbors too and keeps plan freshness tied to the requested state", async t => {
  const markup = segmentedWidths();
  const set = (s, width) => modify(s, 2, table => { table.rows[0].cells[1].style.borders.left.width = width; });
  for (const mismatch of ["", line("L", "25400").replace("456789", "FF8800")]) {
    const s = await open(tableFixture(markup.replace(line("L", "25400"), mismatch)), segmentProfile);
    t.after(() => s.dispose());
    set(s, 2);
    edit(s, 0, 0, "Do not publish");
    await assert.rejects(s.prepareSave({ mode: "edit" }), code("save-candidate-invalid"));
    set(s, 3);
    await save(s);
  }
  const s = await open(tableFixture(markup), segmentProfile);
  t.after(() => s.dispose());
  set(s, 2);
  const plan = await s.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  set(s, 4);
  await assert.rejects(s.save(plan.plan), code("save-snapshot-stale"));
});

test("a facing cell may become uniform without authorizing an independent uniform width on a shared edge", async t => {
  const markup = segmentedWidths().replace(line("L", "12700"),
    line("L", "12700") + ["R", "T", "B"].map(side => line(side, "25400")).join(""));
  const s = await open(tableFixture(markup), segmentProfile);
  t.after(() => s.dispose());
  modify(s, 2, table => { table.rows[0].cells[1].style.borders.left.width = 2; });
  const saved = await save(s);
  const reopened = await importPptx(saved.bytes, segmentProfile);
  t.after(() => reopened.dispose());
  const facing = reopened.document.slides[0].elements[0].rows[0].cells[1];
  assert.equal(facing.style.borders, undefined);
  assert.equal(facing.style.stroke.width, 2);
  assert.ok(!reopened.report.tableCellBorderWidthSources.some(({ field }) => field.rowIndex === 0 && field.cellIndex === 1));
  modify(reopened, 2, table => { table.rows[0].cells[1].style.stroke.width = 3; });
  assert.equal((await reopened.prepareSave({ mode: "edit" })).status, "blocked");
});

const segmentRgb = { ...segmentProfile, tableCellBorderColorSaveProfile: "segments-rgb-v1" };
function rgbSegments(first = "aabbcc", second = "119955", width = "12700", lastWidth = "25400") {
  const paint = (side, units, rgb) => line(side, units).replace('val="456789"/>',
    `val="${rgb}"><a:alpha val="65000"/></a:srgbClr>`).replace("</a:solidFill>", '</a:solidFill><a:prstDash val="dash"/>');
  const slot = (attributes, lines, text) => cell({ attributes, properties: `<a:tcPr>${lines}</a:tcPr>`, ...(text ? { text } : { body: "" }) });
  return table({ columns: [30, 30, 40], rows: [
    tableRow([slot('gridSpan="2" rowSpan="2"', paint("R", width, first), "Anchor"),
      slot('hMerge="1"', paint("R", width, first)), slot("", paint("L", width, first), "One")]),
    tableRow([slot('vMerge="1"', ""), slot('hMerge="1" vMerge="1"', paint("R", lastWidth, second)),
      slot("", paint("L", lastWidth, second), "Two")], 30),
  ] });
}

test("segment RGB and width changes preserve alpha, dash, XML spelling and all unrelated parts for three rounds", async () => {
  for (const strict of [false, true]) {
    let first = "aabbcc", last = "119955", width = "12700", text = "Anchor";
    let bytes = encodeStructure(tableFixture(rgbSegments(), strict));
    for (const [index, rgb, units] of [[0, "3300EE", "31750"], [1, "CC3344"], [0, "0099AA"]]) {
      const s = await importPptx(bytes, segmentRgb);
      try {
        const sources = s.report.tableCellBorderColorSources;
        assert.equal(sources.length, 5);
        assert.deepEqual(sources.map(t => t.expected), [first, first, first, last, last].map(c => c.toUpperCase()));
        assert.deepEqual(sources.map(t => t.field.segmentOf.role), ["facing", "perimeter", "anchor", "facing", "perimeter"]);
        assert.ok(sources.every(t => t.source.path.endsWith("/a:solidFill[1]/a:srgbClr[1]/@val")));
        const noop = await s.prepareSave({ mode: "no-op" });
        assert.equal(digest((await s.save(noop.plan)).bytes), digest(bytes));
        modify(s, 2, table => {
          const stroke = table.rows[index].cells[index ? 0 : 1].style.borders.left;
          stroke.paint.color = rgb;
          if (units) stroke.width = Number(units) / 12700;
        });
        text += "!";
        edit(s, 0, 0, text);
        const saved = await save(s);
        assert.deepEqual(saved.report.changes.filter(c => c.tableCellBorderColor).map(c => c.tableCellBorderColor),
          [{ side: "left", before: (index ? last : first).toUpperCase(), after: rgb }]);
        unchanged(bytes, saved.bytes);
        if (index) last = rgb; else first = rgb;
        width = units ?? width;
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(rgbSegments(first, last, width).replace("Anchor", text), strict).parts["deck/z.xml"]);
        bytes = saved.bytes;
      } finally { s.dispose(); }
    }
  }
});

test("color alone or combined with width can join segments without exposing a stale color owner", async t => {
  for (const width of ["12700", "25400"]) {
    const s = await open(tableFixture(rgbSegments("112233", "119955", width)), segmentRgb);
    t.after(() => s.dispose());
    modify(s, 2, table => {
      const edge = table.rows[0].cells[1].style.borders.left;
      edge.paint.color = "119955";
      edge.width = 2;
    });
    const saved = await save(s);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(rgbSegments("119955", "119955", "25400")).parts["deck/z.xml"]);
    const next = await importPptx(saved.bytes, segmentRgb);
    t.after(() => next.dispose());
    assert.deepEqual(next.report.tableCellBorderColorSources, []);
    assert.equal(next.report.tableCellBorderWidthSources.filter(s => s.field.sharedEdge).length, 5);
  }
});

test("segment color edits require every direct color source and explicit opt-in", async t => {
  const markup = rgbSegments();
  await assert.rejects(open(tableFixture(markup.replaceAll("65000", "100001")), segmentRgb), code("import-invalid-package"));
  for (const options of [{ ...profile, tableCellBorderColorSaveProfile: "segments-rgb-v1" }, { ...segmentProfile, tableCellBorderColorSaveProfile: "other" }]) {
    await assert.rejects(open(tableFixture(markup), options), TypeError);
  }
  for (const [xml, options] of [
    [markup, segmentProfile],
    [markup.replace('val="aabbcc"', 'val="aabbcc" extra="ignored"'), segmentRgb],
    [markup.replace('<a:alpha val="65000"/>', '<a:alpha val="65000"/><a:tint val="25000"/>'), segmentRgb],
    [markup.replace("aabbcc", "123456"), segmentRgb],
    [markup.replaceAll('<a:srgbClr val="aabbcc"><a:alpha val="65000"/></a:srgbClr>', '<a:schemeClr val="accent1"><a:alpha val="65000"/></a:schemeClr>'), segmentRgb],
  ]) {
    const s = await open(tableFixture(xml), options);
    t.after(() => s.dispose());
    assert.ok(!s.report.tableCellBorderColorSources?.some(t => t.field.segmentOf.index === 0));
    if (options === segmentProfile) assert.equal(s.report.tableCellBorderColorSources, undefined);
    edit(s, 0, 0, "Also blocked");
    modify(s, 2, table => { table.rows[0].cells[1].style.borders.left.paint = { type: "solid", color: "FFFF00" }; });
    assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
  }
});

test("Node captures segment colors before file I/O and rejects a stale combined plan", async t => {
  const dir = await mkdtemp(join(tmpdir(), "pptkit-table-rgb-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const src = join(dir, "source.pptx"), dest = join(dir, "output.pptx");
  const bytes = encodeStructure(tableFixture(rgbSegments()));
  await writeFile(src, bytes);
  const options = { ...segmentRgb };
  const loading = importPptxFile(src, options);
  delete options.tableCellBorderColorSaveProfile;
  const { session } = await loading;
  t.after(() => session.dispose());
  const change = values => modify(session, 2, table => Object.assign(table.rows[0].cells[1].style.borders.left.paint, values));
  change({ color: "221133", opacity: 0.3 });
  assert.equal((await session.prepareSave({ mode: "edit" })).status, "blocked");
  change({ opacity: 0.65 });
  await assert.rejects(session.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const { plan } = await save(session);
  change({ color: "112233" });
  await assert.rejects(writePptxFile(session, plan, dest, { mode: "create" }), code("save-snapshot-stale"));
  await assert.rejects(readFile(dest), { code: "ENOENT" });
  await writePptxFile(session, (await save(session)).plan, dest, { mode: "create" });
  assert.equal(readGeneratedZip(await readFile(dest)).get("deck/z.xml").toString(), tableFixture(rgbSegments("112233")).parts["deck/z.xml"]);
  assert.equal(Buffer.compare(await readFile(src), bytes), 0);
});

const edgeRgb = { ...segmentProfile, tableCellBorderColorSaveProfile: "edges-rgb-v2" };
const changeEdge = (session, side, rgb) => modify(session, 2, table => {
  for (const { field } of session.report.tableCellEdgeColorSources) {
    if (field.edge.side !== side || field.role === "perimeter") continue;
    table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side].paint.color = rgb;
  }
});

test("whole edge RGB replaces superseded perimeter colors alongside shared widths and text", async () => {
  for (const strict of [false, true]) {
    let xml = conflictingBorders().replaceAll(/w='63500'([^>]*>.*?<a:srgbClr val=")456789/g, "w='63500'$1aabbcc");
    let bytes = encodeStructure(tableFixture(xml, strict));
    for (const rgb of ["1234AA", "2255CC", "456789"]) {
      const session = await importPptx(bytes, edgeRgb);
      try {
        const sources = session.report.tableCellEdgeColorSources;
        assert.equal(sources.length, 10);
        assert.equal(sources.filter(s => s.field.role === "merged").length, 2);
        if (rgb === "1234AA") {
          assert.deepEqual(sources.filter(s => s.sourceRgb === "AABBCC").map(s => s.field.role), Array(4).fill("perimeter"));
          assert.ok(sources.every(s => s.expected === "456789"));
          const noop = await session.prepareSave({ mode: "no-op" });
          assert.equal(digest((await session.save(noop.plan)).bytes), digest(bytes));
          changeSharedWidths(session, [3, 3, 3], true);
          xml = xml.replaceAll(/w='(12700|63500)'/g, "w='38100'");
          edit(session, 0, 0, "Updated");
          xml = xml.replace("Anchor", "Updated");
        }
        for (const side of ["right", "bottom"]) changeEdge(session, side, rgb);
        const saved = await save(session);
        assert.equal(saved.report.changes.filter(c => c.tableCellBorderColor).length, 6);
        unchanged(bytes, saved.bytes);
        xml = xml.replaceAll(/w='38100'([^>]*>.*?<a:srgbClr val=")[a-fA-F0-9]{6}/g, "w='38100'$1" + rgb);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(xml, strict).parts["deck/z.xml"]);
        bytes = saved.bytes;
      } finally { session.dispose(); }
    }
  }
});

test("whole edge RGB requires every owner and retries without publishing partial changes", async t => {
  const xml = rgbSegments("112233", "112233", "25400");
  const session = await open(tableFixture(xml), edgeRgb);
  t.after(() => session.dispose());
  assert.equal(session.report.tableCellEdgeColorSources.length, 5);
  edit(session, 0, 0, "Updated");
  for (const color of ["112233", "552266"]) {
    changeEdge(session, "right", "445566");
    modify(session, 2, table => { table.rows[1].cells[0].style.borders.left.paint.color = color; });
    const plan = await session.prepareSave({ mode: "edit" });
    assert.equal(plan.status, "blocked");
    assert.ok(plan.report.diagnostics.some(d => d.message.includes("same RGB color")));
  }
  changeEdge(session, "right", "445566");
  const saved = await save(session);
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(xml.replaceAll("112233", "445566").replace("Anchor", "Updated")).parts["deck/z.xml"]);
  for (const bad of [xml.replace('val="112233"', 'val="112233" x="1"'), xml.replace("112233", "445566"), xml.replace('<a:alpha val="65000"/>', '<a:tint val="10000"/>')]) {
    const unbound = await open(tableFixture(bad), edgeRgb);
    t.after(() => unbound.dispose());
    assert.deepEqual(unbound.report.tableCellEdgeColorSources, []);
  }
});

test("outer edge colors need no neighbor and retain single-axis perimeter copies", async t => {
  const slot = (attributes, text) => cell({ attributes, ...(text ? { text } : { body: "" }),
    properties: "<a:tcPr>" + line("T", "12700") + line("B", "25400") + "</a:tcPr>" });
  const xml = table({ columns: [50, 50], rows: [tableRow([slot('gridSpan="2"', "Anchor"), slot('hMerge="1"')], 50)] });
  const session = await open(tableFixture(xml), edgeRgb);
  t.after(() => session.dispose());
  assert.deepEqual(session.report.tableCellEdgeColorSources.map(t => t.field.role), ["merged", "perimeter", "merged", "perimeter"]);
  changeEdge(session, "top", "33CC88");
  const saved = await save(session);
  const top = line("T", "12700");
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(xml.replaceAll(top, top.replace("456789", "33CC88"))).parts["deck/z.xml"]);
});

test("edge RGB isolates missing owners, charges change limits and rechecks stale plans", async t => {
  const markup = conflictingBorders().replace(line("T", "12700"), uniformLines("12700"));
  const fixture = tableFixture(markup);
  const limited = await open(fixture, { ...edgeRgb, sessionLimits: { maxSaveChanges: 2 } });
  t.after(() => limited.dispose());
  assert.deepEqual(limited.report.tableCellEdgeColorSources.map(s => s.field.edge.side), Array(5).fill("right"));
  changeEdge(limited, "right", "117733");
  await assert.rejects(limited.prepareSave({ mode: "edit" }), code("save-limit-exceeded"));
  const session = await open(fixture, edgeRgb);
  t.after(() => session.dispose());
  changeEdge(session, "right", "117733");
  await assert.rejects(session.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const plan = await session.prepareSave({ mode: "edit" });
  assert.equal(plan.status, "ready");
  changeEdge(session, "right", "227755");
  await assert.rejects(session.save(plan.plan), code("save-snapshot-stale"));
  assert.equal((await save(session)).report.changes.length, 3);
});

const perimeterRgb = { ...segmentProfile, tableCellBorderColorSaveProfile: "perimeter-rgb-v3" };
function recolorPerimeter(session, rgb) {
  modify(session, 2, table => {
    table.rows[0].cells[0].style.stroke.paint.color = rgb;
    for (const { field } of session.report.tableCellEdgeColorSources) {
      if (field.uniformPerimeter && field.role === "facing") {
        table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side].paint.color = rgb;
      }
    }
  });
}

test("uniform perimeter RGB coordinates 14 physical lines over three rounds without granting shared widths", async () => {
  for (const strict of [false, true]) {
    let text = "Anchor", prior = "AABBCC";
    let bytes = encodeStructure(tableFixture(uniformMerge("aabbcc", "992200"), strict));
    for (const color of ["551133", "1122BB", "AABBCC"]) {
      const session = await importPptx(bytes, perimeterRgb);
      const previous = await importPptx(bytes, edgeRgb);
      try {
        assert.deepEqual(previous.report.tableCellEdgeColorSources, []);
        assert.deepEqual(session.report.tableCellBorderWidthSources, previous.report.tableCellBorderWidthSources);
        const targets = session.report.tableCellEdgeColorSources;
        assert.equal(targets.length, 14);
        assert.ok(targets.every(t => t.field.uniformPerimeter && t.expected === prior));
        assert.equal(targets.filter(t => t.sourceRgb !== prior).length, text === "Anchor" ? 4 : 0);
        assert.equal(targets.filter(t => t.field.role === "merged").length, 1);
        assert.equal(targets.filter(t => t.field.role === "facing").length, 4);
        const noop = await session.prepareSave({ mode: "no-op" });
        assert.equal(digest((await session.save(noop.plan)).bytes), digest(bytes));
        recolorPerimeter(session, color);
        text += "!";
        edit(session, 0, 0, text);
        const saved = await save(session);
        assert.deepEqual(saved.report.changes.flatMap(c => c.tableCellPerimeterColor ?? []), [{ before: prior, after: color }]);
        assert.equal(saved.report.changes.filter(c => c.tableCellBorderColor).length, 4);
        unchanged(bytes, saved.bytes);
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(uniformMerge(color, color, text), strict).parts["deck/z.xml"]);
        bytes = saved.bytes;
        prior = color;
      } finally { session.dispose(); previous.dispose(); }
    }
  }
});

test("incomplete uniform perimeters cannot expose partial colors or publish partial edits", async t => {
  const xml = uniformMerge();
  for (const invalid of [
    xml.replace('val="aabbcc"', 'val="aabbcc" extra="1"'),
    xml.replace('<a:lnB w=\'025400\'>', '<a:lnB>'),
    xml.replace(/(>A<[^]*?val=")aabbcc/, '$1FFFF00'),
  ]) {
    assert.notEqual(invalid, xml);
    const s = await open(tableFixture(invalid), perimeterRgb);
    t.after(() => s.dispose());
    assert.deepEqual(s.report.tableCellEdgeColorSources, []);
  }
  const s = await open(tableFixture(xml), perimeterRgb);
  t.after(() => s.dispose());
  edit(s, 0, 0, "Must be atomic");
  modify(s, 2, table => { table.rows[0].cells[0].style.stroke.paint.color = "EE9911"; });
  assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
  recolorPerimeter(s, "EE9911");
  modify(s, 2, table => { table.rows[2].cells[1].style.borders.top.paint.color = "EE9922"; });
  assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
  recolorPerimeter(s, "EE9911");
  await assert.rejects(s.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const { plan } = await save(s);
  recolorPerimeter(s, "5511CC");
  await assert.rejects(s.save(plan), code("save-snapshot-stale"));
  assert.equal((await save(s)).report.changes.length, 6);
});

test("exterior perimeter color and existing uniform width share a plan without touching interior lines", async t => {
  const markup = units => table({ rows: [tableRow([
    cell({ attributes: 'gridSpan="2"', text: "Full", properties: `<a:tcPr>${uniformLines(units)}</a:tcPr>` }),
    cell({ attributes: 'hMerge="1"', body: "", properties: `<a:tcPr>${line("L", "7777")}${line("R", units)}${line("T", units)}${line("B", units)}</a:tcPr>` }),
  ], 50)] });
  const fixture = tableFixture(markup("12700"));
  const session = await open(fixture, perimeterRgb);
  t.after(() => session.dispose());
  assert.equal(session.report.tableCellEdgeColorSources.length, 7);
  assert.ok(session.report.tableCellEdgeColorSources.every(s => s.field.uniformPerimeter && s.field.role !== "facing"));
  recolorPerimeter(session, "4499DD");
  modify(session, 2, table => { table.rows[0].cells[0].style.stroke.width = 3; });
  const saved = await save(session);
  assert.equal(saved.report.changes.length, 2);
  const expected = markup("38100").replaceAll("456789", "4499DD").replace(line("L", "7777").replace("456789", "4499DD"), line("L", "7777"));
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(expected).parts["deck/z.xml"]);
});

test("perimeter color opt-in enforces the profile and logical change limits", async t => {
  const fixture = tableFixture(uniformMerge());
  await assert.rejects(open(fixture, { ...perimeterRgb, tableCellBorderWidthSaveProfile: "shared-v3" }), TypeError);
  const session = await open(fixture, { ...perimeterRgb, sessionLimits: { maxSaveChanges: 4 } });
  t.after(() => session.dispose());
  recolorPerimeter(session, "EE8822");
  await assert.rejects(session.prepareSave({ mode: "edit" }), code("save-limit-exceeded"));
});

const adjacentProfile = { ...perimeterRgb, tableCellBorderWidthSaveProfile: "adjacent-v5" };
const adjacentWidths = s => s.report.tableCellBorderWidthSources.filter(t => t.field.sharedEdge?.adjacent);
function changeAdjacent(s, width, color, count = Infinity) {
  modify(s, 2, table => {
    for (const { field } of adjacentWidths(s)) {
      if (field.mergedAnchor || (field.segmentIndex ?? 0) !== 0 || count-- <= 0) continue;
      const line = table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side];
      if (width) line.width = width;
      if (color) line.paint.color = color;
    }
  });
}

test("adjacent merges with staggered endpoints retain both axes, text and all copies over three rounds", async () => {
  for (const vertical of [false, true]) for (const strict of [false, true]) {
    let units = "025400", rgb = "aabbcc", text = "A0";
    let bytes = encodeStructure(tableFixture(adjacentTable(vertical), strict));
    for (const [width, color] of [[3, "BB1177"], [undefined, "2277AA"], [4]]) {
      const s = await importPptx(bytes, adjacentProfile);
      try {
        const widths = adjacentWidths(s), colors = s.report.tableCellEdgeColorSources;
        assert.equal(widths.length, 10);
        assert.equal(colors.length, 10);
        assert.equal(colors.filter(c => c.field.role !== "perimeter").length, 4);
        assert.ok(colors.every(c => c.expected === rgb.toUpperCase()));
        const edge = { rowIndex: 0, cellIndex: 0, side: vertical ? "right" : "bottom", span: 4, sourceCount: 10, adjacent: true };
        for (const item of widths) assert.deepEqual(item.field.sharedEdge, edge);
        for (const item of colors) assert.deepEqual(item.field.edge, edge);
        const noop = await s.prepareSave({ mode: "no-op" });
        assert.equal(digest((await s.save(noop.plan)).bytes), digest(bytes));
        changeAdjacent(s, width, color);
        if (width) units = String(width * 12700);
        if (color) rgb = color;
        text += "!";
        edit(s, 0, 0, text);
        const saved = await save(s);
        assert.equal(saved.report.changes.length, width && color ? 9 : 5);
        unchanged(bytes, saved.bytes);
        const expected = adjacentTable(vertical, units, rgb).replace(">A0<", ">" + text + "<");
        assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(expected, strict).parts["deck/z.xml"]);
        bytes = saved.bytes;
      } finally { s.dispose(); }
    }
  }
});

test("adjacent merges withhold disputed sources and never expose a single owner as a fallback", async t => {
  const xml = adjacentTable(false);
  for (const bad of [xml.replace("025400", "038100"), xml.replace("aabbcc", "11aa22"),
    xml.replace(" w='025400'", ""), xml.replace("75000", "0"), xml.replace('val="dash"', 'val="dot"')]) {
    const s = await open(tableFixture(bad), adjacentProfile);
    t.after(() => s.dispose());
    assert.deepEqual(s.report.tableCellBorderWidthSources, []);
    assert.deepEqual(s.report.tableCellEdgeColorSources, []);
  }
  const missing = await open(tableFixture(xml.replace('val="aabbcc"', 'val="aabbcc" extra="x"')), adjacentProfile);
  t.after(() => missing.dispose());
  assert.deepEqual(missing.report.tableCellEdgeColorSources, []);
  assert.equal(adjacentWidths(missing).length, 10);
  const old = await open(tableFixture(xml), perimeterRgb);
  t.after(() => old.dispose());
  assert.deepEqual(adjacentWidths(old), []);
  const widthOnly = await open(tableFixture(xml), { ...profile, tableCellBorderWidthSaveProfile: "adjacent-v5" });
  t.after(() => widthOnly.dispose());
  assert.equal(widthOnly.report.tableCellEdgeColorSources, undefined);
  changeAdjacent(widthOnly, 3);
  assert.equal((await save(widthOnly)).report.changes.length, 4);
});

test("adjacent groups reject missing, divergent, zero or stale edits and retry atomically", async t => {
  const s = await open(tableFixture(adjacentTable(true)), adjacentProfile);
  t.after(() => s.dispose());
  edit(s, 0, 0, "Pending");
  changeAdjacent(s, 4, "CC4455", 3);
  assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
  for (const [width, color] of [[5, "CC4455"], [0, "CC4455"], [4, "117744"]]) {
    changeAdjacent(s, 4, "CC4455");
    modify(s, 2, table => {
      const line = table.rows[0].cells[1].style.borders.left;
      line.width = width; line.paint.color = color;
    });
    assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
  }
  changeAdjacent(s, 4, "CC4455");
  await assert.rejects(s.prepareSave({ mode: "edit", signal: AbortSignal.abort() }), code("operation-aborted"));
  const { plan } = await save(s);
  changeAdjacent(s, 3);
  await assert.rejects(s.save(plan), code("save-snapshot-stale"));
  assert.equal((await save(s)).report.changes.length, 9);
});

test("adjacent edits stop at the next common endpoint even for identical strokes", async t => {
  for (const vertical of [false, true]) {
    const xml = adjacentTable(vertical, "025400", "aabbcc", true);
    const s = await open(tableFixture(xml), adjacentProfile);
    t.after(() => s.dispose());
    const first = adjacentWidths(s).filter(({ field: { sharedEdge: edge } }) => !edge.rowIndex && !edge.cellIndex);
    assert.equal(first.length, 5);
    modify(s, 2, table => {
      for (const { field } of first) {
        if (field.mergedAnchor || field.segmentIndex) continue;
        const line = table.rows[field.rowIndex].cells[field.cellIndex].style.borders[field.side];
        line.width = 5;
        line.paint.color = "BB1155";
      }
    });
    const saved = await save(s);
    assert.equal(saved.report.changes.length, 4);
    let index = 0;
    const slots = vertical ? [0, 1, 2, 4, 5] : [0, 4, 5, 8, 9];
    const expected = xml.replace(/<a:tc[ >][\s\S]*?<\/a:tc>/g, cell =>
      slots.includes(index++) ? cell.replace("025400", "63500").replace("aabbcc", "BB1155") : cell);
    assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(expected).parts["deck/z.xml"]);
  }
});

test("compacted adjacent borders preserve hidden trailing copies on either side through repeated edits", async t => {
  for (const vertical of [false, true]) for (const strict of [false, true]) for (const hidden of [[1], [5]]) {
    let bytes = encodeStructure(tableFixture(compactAdjacent(vertical, 63500, "BB1155", hidden), strict));
    for (const [width, color] of [[4, "2244CC"], [3, "AA3355"]]) {
      const s = await importPptx(bytes, adjacentProfile);
      t.after(() => s.dispose());
      assert.ok(!s.report.findings.some(f => /Unequal or partially missing/.test(f.reason)));
      assert.equal(adjacentWidths(s).length, 5);
      assert.ok(adjacentWidths(s).every(t => t.expectedEmu > 0 && t.field.sharedEdge.sourceCount === 5));
      assert.equal(s.report.tableCellEdgeColorSources.length, 5);
      changeAdjacent(s, width, color, 3);
      assert.equal((await s.prepareSave({ mode: "edit" })).status, "blocked");
      changeAdjacent(s, width, color);
      const saved = await save(s);
      assert.equal(saved.report.changes.length, 8);
      unchanged(bytes, saved.bytes);
      const expected = compactAdjacent(vertical, width * 12700, color, hidden);
      assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(), tableFixture(expected, strict).parts["deck/z.xml"]);
      bytes = saved.bytes;
    }
  }
});

test("compacted adjacent borders require a complete facing side and exact suppression markup", async t => {
  const xml = compactAdjacent(false);
  const zero = '<a:lnB w="0"><a:noFill/><a:prstDash val="solid"/></a:lnB>';
  for (const bad of [
    compactAdjacent(false, 63500, "BB1155", [1, 5]),
    compactAdjacent(false, 63500, "BB1155", [0]),
    xml.replace(zero, ""), xml.replace("BB1155", "1177DD"), xml.replace('w="0"', 'w="12700"'),
    xml.replace("<a:noFill/>", '<a:solidFill><a:srgbClr val="BB1155"/></a:solidFill>'),
    xml.replace("<a:noFill/>", "<a:noFill/><a:round/>"),
    xml.replace(zero, zero.replace("solid", "dash")),
    xml.replace("<a:noFill/>", "<a:noFill>unexpected</a:noFill>"),
  ]) {
    assert.notEqual(bad, xml);
    const s = await open(tableFixture(bad), adjacentProfile);
    t.after(() => s.dispose());
    assert.deepEqual(s.report.tableCellBorderWidthSources, []);
    assert.deepEqual(s.report.tableCellEdgeColorSources, []);
  }
});

test("adjacent groups distinguish consecutive hidden tails from an internal gap", async t => {
  const suppress = slots => {
    let index = 0;
    return adjacentTable(false).replace(/<a:lnT .*?<\/a:lnT>/g, line =>
      slots.includes(index++) ? '<a:lnT w="0"><a:noFill/></a:lnT>' : line);
  };
  const gap = await open(tableFixture(suppress([2])), adjacentProfile);
  t.after(() => gap.dispose());
  assert.deepEqual(gap.report.tableCellBorderWidthSources, []);
  const xml = suppress([2, 3]);
  const s = await open(tableFixture(xml), { ...profile, tableCellBorderWidthSaveProfile: "adjacent-v5" });
  t.after(() => s.dispose());
  assert.equal(adjacentWidths(s).length, 8);
  changeAdjacent(s, 4);
  const saved = await save(s);
  assert.equal(readGeneratedZip(saved.bytes).get("deck/z.xml").toString(),
    tableFixture(xml.replaceAll("025400", "50800")).parts["deck/z.xml"]);
});
