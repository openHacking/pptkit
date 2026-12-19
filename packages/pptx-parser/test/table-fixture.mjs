// Independent DrawingML fixture: does not call PPTKit's table writer.
import { contentFixture } from "./content-fixture.mjs";
import { encodeStructure } from "./structure-fixture.mjs";

export const tableBody = (paragraphs = "<a:p/>", attributes = "") =>
  `<a:txBody><a:bodyPr ${attributes}/><a:lstStyle/>${paragraphs}</a:txBody>`;
export const cell = ({ attributes = "", text = "", body = tableBody(`<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`), properties = "<a:tcPr/>" } = {}) =>
  `<a:tc ${attributes}>${body}${properties}</a:tc>`;
export const tableRow = (cells, height = 20) => `<a:tr h="${height * 12700}">${cells.join("")}</a:tr>`;
export const tableTransform = (attributes = "", width = 100, height = 50) =>
  `<p:xfrm ${attributes}><a:off x="127000" y="254000"/><a:ext cx="${width * 12700}" cy="${height * 12700}"/></p:xfrm>`;
export function table({
  id = "2", columns = [40, 60],
  rows = [tableRow([cell({ text: "R1C1" }), cell({ text: "R1C2" })]), tableRow([cell({ text: "R2C1" }), cell({ text: "R2C2" })], 30)],
  properties = "<a:tblPr/>", transform = tableTransform(), extra = "",
  uri = "http://schemas.openxmlformats.org/drawingml/2006/table",
} = {}) {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}" descr="Table description"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${transform}<a:graphic><a:graphicData uri="${uri}"><a:tbl>${properties}<a:tblGrid>${columns.map(w => `<a:gridCol w="${w * 12700}"/>`).join("")}</a:tblGrid>${rows.join("")}${extra}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
export const tableFixture = (markup = table(), strict = false) => contentFixture(markup, strict);
export const tableBytes = (markup, strict) => encodeStructure(tableFixture(markup, strict));

// A uniform 2×2 merge at the upper left. Top and left are exterior sides.
// Right and bottom each have an extra anchor hint and two ordinary neighbors.
export function uniformMerge(rgb = "aabbcc", old = rgb, text = "Anchor") {
  const lines = (sides, color) => [...sides].map(side =>
    `<a:ln${side} w='025400'><!--keep--><a:solidFill><a:srgbClr val="${color}"><a:alpha val="75000"/></a:srgbClr></a:solidFill><a:prstDash val="dash"/></a:ln${side}>`).join("");
  const slot = (attributes, stroke, label) => cell({ attributes, properties: `<a:tcPr>${stroke}</a:tcPr>`, ...(label ? { text: label } : { body: "" }) });
  return table({ columns: [30, 30, 40], rows: [
    tableRow([slot('gridSpan="2" rowSpan="2"', lines("LRTB", rgb), text),
      slot('hMerge="1"', lines("T", rgb) + lines("R", old)), slot("", lines("L", rgb), "A")]),
    tableRow([slot('vMerge="1"', lines("L", rgb) + lines("B", old)),
      slot('hMerge="1" vMerge="1"', lines("RB", old)), slot("", lines("L", rgb), "B")]),
    tableRow([slot("", lines("T", rgb), "C"), slot("", lines("T", rgb), "D"), slot("", lines("R", "113355"), "Control")], 10),
  ] });
}

// Two 2×2 merges border an ordinary cell and a three-slot merge. Transpose
// the same physical grid to exercise both axes and compact row indices.
export function adjacentTable(vertical, width = "025400", rgb = "aabbcc", aligned = false) {
  const properties = side => side ? `<a:tcPr><a:ln${side} w='${width}'><!--keep--><a:solidFill><a:srgbClr val="${rgb}"><a:alpha val="75000"/></a:srgbClr></a:solidFill><a:prstDash val="dash"/></a:ln${side}></a:tcPr>` : "<a:tcPr/>";
  const rows = Array.from({ length: vertical ? 4 : 3 }, () => []);
  for (let y = 0; y < 3; y++) for (let x = 0; x < 4; x++) {
    const near = y < 2, split = near || aligned ? 2 : 1;
    const start = x < split ? 0 : split, span = x < split ? split : 4 - split;
    const anchor = y !== 1 && x === start;
    const attrs = [];
    if (anchor && span > 1) attrs.push(`${vertical ? "rowSpan" : "gridSpan"}="${span}"`);
    if (anchor && near) attrs.push(`${vertical ? "gridSpan" : "rowSpan"}="2"`);
    if (x !== start) attrs.push(vertical ? 'vMerge="1"' : 'hMerge="1"');
    if (y === 1) attrs.push(vertical ? 'hMerge="1"' : 'vMerge="1"');
    const side = y === 0 && !anchor ? undefined : near ? (vertical ? "R" : "B") : (vertical ? "L" : "T");
    rows[vertical ? x : y].push(cell({ attributes: attrs.join(" "), properties: properties(side),
      ...(anchor ? { text: (near ? "A" : "B") + start } : { body: "" }) }));
  }
  return table({ columns: vertical ? [30, 30, 40] : [25, 25, 25, 25], rows: rows.map((cells, i) =>
    tableRow(cells, i ? 10 : vertical ? 20 : 30)) });
}

// Native compaction leaves 2 + 1 slots facing 1 + 2. The first merge's
// final slot explicitly suppresses its copy of the shared boundary.
export function compactAdjacent(vertical, width = 63500, color = "BB1155", hidden = [1]) {
  const rows = Array.from({ length: vertical ? 3 : 2 }, () => []);
  for (let i = 0; i < 6; i++) {
    const x = i % 3, y = Math.floor(i / 3);
    const side = vertical ? (y ? "L" : "R") : (y ? "T" : "B");
    const anchor = i === 0 || i === 4, continuation = i === 1 || i === 5;
    const attributes = anchor ? (vertical ? 'rowSpan="2"' : 'gridSpan="2"') : continuation ? (vertical ? 'vMerge="1"' : 'hMerge="1"') : "";
    const line = hidden.includes(i) ? 'w="0"><a:noFill/>' : `w="${width}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
    rows[vertical ? x : y].push(cell({ attributes, ...(continuation ? { body: "" } : { text: "Cell" + i }),
      properties: `<a:tcPr><a:ln${side} ${line}<a:prstDash val="solid"/></a:ln${side}></a:tcPr>` }));
  }
  return table({ columns: vertical ? [60, 40] : [25, 25, 50],
    rows: rows.map((cells, index) => tableRow(cells, vertical ? [15, 15, 20][index] : 25)) });
}
