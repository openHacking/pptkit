const stroke = (color, width = 1, dash = "solid", opacity = 1) => ({ paint: { type: "solid", color, opacity }, width, dash });
const cell = (text, borders, extra = {}) => ({ content: [{ runs: [{ text, style: { fontFamily: "Arial", fontSize: 9 } }] }], style: { margin: 0, stroke: stroke("666666"), borders }, ...extra });
export function tableBorderDeck(createPresentation, { theme = true } = {}) {
  const document = createPresentation({ size: { width: 420, height: 300 }, theme: { colors: { accent2: "3579BD" } } });
  const add = (id, columns, rows, extra = {}) => document.addSlide({ id }).addElement({ id: `${id}-table`, type: "table", box: { x: 40, y: 60, width: columns.reduce((a, b) => a + b, 0), height: rows.reduce((a, b) => a + b.height, 0) }, columns, rows, ...extra });
  add("direct", [100, 100], [
    { height: 50, cells: [cell("Direct A", { left: stroke("AA00AA", 3), top: stroke("FF0000", 4), right: stroke("00AA00", 2), bottom: stroke("0000FF", 2) }), cell("Direct B", { left: stroke("FF8800", 1), top: stroke("00AAAA", 2), right: stroke("333333", 2) })] },
    { height: 50, cells: [cell("Direct C", { top: stroke("777777", 5), bottom: stroke("FF8800", 3) }), cell("Direct D", { left: { paint: { type: "none" } }, bottom: stroke("0000FF", 2) })] },
  ]);
  add("merged", [60, 60, 100], [
    { height: 40, cells: [cell("Merged anchor", { left: stroke("AA00AA", 2), top: stroke("FF0000", 2), right: stroke("FF0000", 2), bottom: stroke("AAAA00", 2) }, { rowSpan: 2, colSpan: 2 }), cell("Upper neighbor", { left: stroke("00AA00", 4) })] },
    { height: 40, cells: [cell("Lower neighbor", { left: stroke("0000FF", 5) })] },
    { height: 40, cells: [cell("Bottom A", {}), cell("Bottom B", {}), cell("Bottom C", {})] },
  ]);
  add("wide", [60, 60, 60], [
    { height: 30, cells: [cell("Wide merged control", { left: stroke("AA00AA", 2), top: stroke("FF0000", 3), right: stroke("0000FF", 4), bottom: stroke("00AA00", 2) }, { rowSpan: 3, colSpan: 3 })] },
    { height: 30, cells: [] }, { height: 30, cells: [] },
  ]);
  if (theme) {
    const borders = { left: stroke({ theme: "accent2" }, 3, "dot", .5), top: stroke("FF0000", 2, "dash"), right: stroke("AA00AA", 2, "dashDot") };
    const alpha = cell("Theme alpha", borders); alpha.style.fill = { type: "solid", color: "112233", opacity: .25 };
    add("theme", [100, 100], [{ height: 60, cells: [alpha, cell("Theme neighbor", { bottom: stroke("00AA00", 3, "dot", .6) })] }], { opacity: .8, transform: { rotation: 10, flipH: true } });
  }
  return document;
}

export function segmentedBorderDeck(createPresentation, { color } = {}) {
  const edge = (rgb, width) => stroke(color ?? rgb, width);
  const document = createPresentation({ size: { width: 420, height: 300 } });
  const none = { paint: { type: "none" }, width: 0 };
  for (const hidden of [false, true]) {
    const id = hidden ? "hidden-first" : "visible-first";
    const band = (side, strokes) => [cell("", {}), ...strokes.map(s => cell("", { [side]: s })), cell("", {})];
    const rows = [
      band("bottom", [edge("CC1199", 2), edge("DD8800", 3), edge("2288AA", 4)]),
      [cell("A", { right: edge("990099", 6) }), cell("Merged", { left: none, right: none, top: none, bottom: none }, { rowSpan: 2, colSpan: 3 }), cell("B", { left: hidden ? none : edge("00AA00", 4) })],
      [cell("C", { right: edge("FF0000", 2) }), cell("D", { left: edge("0000FF", 5) })],
      band("top", [hidden ? none : edge("FF8800", 3), edge("118844", 4), edge("CC2222", 2)]),
    ];
    document.addSlide({ id }).addElement({ id: `${id}-table`, type: "table", box: { x: 40, y: 60, width: 340, height: 180 }, columns: Array(5).fill(68), rows: rows.map(cells => ({ height: 45, cells })) });
  }
  return document;
}

// The two partitions first meet again at the far end of the common edge.
export function adjacentBorderDeck(createPresentation) {
  const document = createPresentation({ size: { width: 420, height: 300 } });
  const edge = stroke("2266CC", 3);
  const block = (text, side, rowSpan, colSpan) => cell(text, { [side]: edge }, { rowSpan, colSpan });
  for (const vertical of [false, true]) {
    const id = vertical ? "vertical" : "horizontal";
    const rows = vertical ? [
      [block("A", "right", 2, 2), block("C", "left", 1, 1)],
      [block("D", "left", 3, 1)],
      [block("B", "right", 2, 2)],
      [],
    ] : [
      [block("A", "bottom", 2, 2), block("B", "bottom", 2, 2)],
      [],
      [block("C", "top", 1, 1), block("D", "top", 1, 3)],
    ];
    document.addSlide({ id }).addElement({ id: id + "-table", type: "table",
      box: { x: 42, y: 54, width: 336, height: 192 }, columns: vertical ? [112, 112, 112] : [84, 84, 84, 84],
      rows: rows.map(cells => ({ height: 192 / rows.length, cells })) });
  }
  return document;
}
