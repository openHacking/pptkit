// 144 dpi gives two pixels per point. Compare whole RGB triples in both
// directions so a thin line disappearing into a flat background still counts.
export function comparePages(a, b) {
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
    if (diff > peak) { peak = diff; worst = [x, y]; }
    if (diff <= 8) continue;
    residual++;
    bounds[0] = Math.min(bounds[0], x);
    bounds[1] = Math.min(bounds[1], y);
    bounds[2] = Math.max(bounds[2], x);
    bounds[3] = Math.max(bounds[3], y);
  }
  return { changed, residual, peak, worst, residualBoundsInclusive: residual ? bounds : null };
}
