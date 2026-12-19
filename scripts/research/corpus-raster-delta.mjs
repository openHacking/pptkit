// Compare whole RGB triples in both directions so a thin line disappearing
// into a flat background still counts.
const tolerance = 8;
export function comparePages(a, b, observe) {
  const { width, height } = a;
  if (width !== b.width || height !== b.height || width <= 0 || height <= 0 ||
      a.data.length !== width * height * 3 || b.data.length !== a.data.length) {
    throw new Error("Expected equally sized RGB pages");
  }
  function distance(left, right, i, j) {
    return Math.max(Math.abs(left[i] - right[j]), Math.abs(left[i+1] - right[j+1]), Math.abs(left[i+2] - right[j+2]));
  }
  function nearest(left, right, i, x, y, delta) {
    for (let row = Math.max(0, y-1); row <= Math.min(height-1, y+1); row++) {
      for (let col = Math.max(0, x-1); col <= Math.min(width-1, x+1); col++) {
        delta = Math.min(delta, distance(left, right, i, (row * width + col) * 3));
        if (delta === 0) return 0;
      }
    }
    return delta;
  }
  let changed = 0, residual = 0, peak = 0, worst = null;
  const bounds = [width, height, -1, -1];
  for (let i = 0; i < a.data.length; i += 3) {
    const delta = distance(a.data, b.data, i, i);
    if (!delta) continue;
    changed++;
    const x = (i / 3) % width, y = Math.floor(i / 3 / width);
    const diff = Math.max(nearest(a.data, b.data, i, x, y, delta), nearest(b.data, a.data, i, x, y, delta));
    observe?.(x, y, diff);
    if (diff > peak) { peak = diff; worst = [x, y]; }
    if (diff <= tolerance) continue;
    residual++;
    bounds[0] = Math.min(bounds[0], x);
    bounds[1] = Math.min(bounds[1], y);
    bounds[2] = Math.max(bounds[2], x);
    bounds[3] = Math.max(bounds[3], y);
  }
  return { changed, residual, peak, worst, residualBoundsInclusive: residual ? bounds : null };
}

function contains(rect, x, y) {
  return rect && x >= rect[0] && y >= rect[1] && x < rect[2] && y < rect[3];
}

// The native geometry fixture has a single saturated blue triangle below
// the connector. Use its centroid independently of the OOXML offsets.
function centroid({ width, data }, [left, top, right, bottom], threshold) {
  let count = 0, sx = 0, sy = 0;
  for (let y = top; y < bottom; y++) for (let x = left; x < right; x++) {
    const i = (y * width + x) * 3;
    if (data[i + 2] - data[i] <= threshold) continue;
    count++;
    sx += x;
    sy += y;
  }
  if (!count) throw new Error("Missing blue calibration target");
  return [sx / count, sy / count];
}

// The lower left of image-stretch is green over a blue background.
// Sample five rows between the horizontal color transition and the bottom.
function greenEdge({ width, data }, [left, , right], threshold) {
  const samples = [192, 200, 210, 220, 230].map(y => {
    for (let x = left; x < right; x++) {
      const i = (y * width + x) * 3;
      if (data[i + 1] - data[i] > threshold) return x;
    }
    throw new Error("Missing green calibration target");
  });
  return [samples.sort((a, b) => a - b)[2]];
}

// Fixed windows for the column chart only. Measure text separately from
// plotted data so a shifted title cannot masquerade as a value change.
export function chartRows({ width, height, data }) {
  if (width !== 1227 || height !== 690) throw new Error("Unexpected chart viewport");
  function rows(left, right, top, bottom, match) {
    let first, last;
    for (let y = top; y < bottom; y++) for (let x = left; x < right; x++) {
      const i = (y * width + x) * 3;
      if (!match(data[i], data[i + 1], data[i + 2])) continue;
      first ??= y;
      last = y;
      break;
    }
    if (first === undefined) throw new Error("Missing chart feature");
    return [first, last];
  }
  const blue = (r, g, b) => b - r > 100;
  return {
    title: rows(148, 300, 90, 138, (r, g, b) => Math.max(r, g, b) < 160),
    legend: rows(340, 378, 200, 390, blue),
    columns: [[112, 145], [173, 211], [238, 275]].map(([left, right]) => rows(left, right, 155, 452, blue)),
  };
}

export function compareEdit(a, b, { target, cursor, fixture, crossApplication }) {
  for (const rect of [cursor, target]) {
    if (rect === null) continue;
    const [x, y, endX, endY] = rect;
    if (rect.length !== 4 || !rect.every(Number.isInteger) || x < 0 || y < 0 || x >= endX || y >= endY || endX > a.width || endY > a.height) {
      throw new Error("Invalid comparison region");
    }
  }
  if (target && cursor[0] < target[2] && target[0] < cursor[2] && cursor[1] < target[3] && target[1] < cursor[3]) {
    throw new Error("Overlapping comparison regions");
  }
  const region = () => ({ changed: 0, residual: 0 });
  const areas = { target: region(), cursor: region(), outside: region() };
  const full = comparePages(a, b, (x, y, diff) => {
    const area = contains(target, x, y) ? areas.target : contains(cursor, x, y) ? areas.cursor : areas.outside;
    area.changed++;
    if (diff > tolerance) area.residual++;
  });
  if (crossApplication && fixture === "charts") {
    return { full, areas, chart: { powerpoint: chartRows(a), impress: chartRows(b) } };
  }
  const measure = fixture === "geometry" ? centroid : fixture === "images" ? greenEdge : null;
  if (!measure) return { full, areas };
  const motion = [60, 100, 140].map(threshold => {
    const before = measure(a, target, threshold), after = measure(b, target, threshold);
    return { threshold, delta: after.map((v, i) => Number((v - before[i]).toFixed(4))) };
  });
  return { full, areas, motion };
}
