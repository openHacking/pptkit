import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { chromium } from "@playwright/test";
import { fixtureCatalog } from "../../tests/fixtures/presentations.mjs";
import { withPageReader } from "./corpus-page-reader.mjs";

const root = new URL("../../", import.meta.url);
const load = path => readFile(new URL(path, root));
const sha = data => createHash("sha256").update(data).digest("hex");
const folder = "tests/fixtures/powerpoint-pages/";
const clip = { x: 314, y: 159, width: 1227, height: 690 };
const cursor = [960, 352, 1024, 416];
// Slide-local, half-open pixels. Include JPEG block margins around the
// authored targets. The blank slide is the unedited negative control.
const edits = {
  text: [32, 32, 1088, 112],
  "theme-layout": [32, 16, 1088, 192],
  geometry: [80, 240, 656, 608],
  images: [32, 80, 304, 272],
  table: [32, 144, 384, 368],
  charts: [16, 80, 432, 160],
  "missing-asset": null,
};

async function evidence(id) {
  const name = ({ "theme-layout": "theme", "missing-asset": "missing" })[id] ?? id;
  const suffix = id === "table" ? "-fresh" : "";
  const bytes = await load(`docs/testing/corpus-${name}-powerpoint${suffix}-evidence.json`);
  const record = JSON.parse(bytes);
  assert.equal(sha(await load("tests/fixtures/powerpoint-inputs/" + id + ".pptx")), record.input.sha256);
  assert.equal(sha(await load(record.output.path)), record.output.sha256);
  const prefix = ["table", "text"].includes(id) ? "fresh-" : "";
  return { record, recordSha256: sha(bytes), prefix, captures: record.captures ?? record.sha256 };
}

// Only the original capture machine needs the full-window JPEGs and AX logs.
async function collect(directory) {
  const browser = await chromium.launch();
  const samples = [];
  try {
    const page = await browser.newPage({ viewport: { width: 1600, height: 900 }, deviceScaleFactor: 1 });
    await mkdir(directory);
    for (const { id } of fixtureCatalog) {
      const { record, recordSha256, prefix, captures } = await evidence(id);
      const sample = { id, recordSha256 };
      for (const step of ["first", "reopen"]) {
        const stem = prefix + step;
        const read = async ext => {
          const name = stem + ext;
          const data = await load(record.artifactDirectory + "/" + name);
          assert.equal(sha(data), captures[name]);
          return data;
        };
        assert.match((await read(".ax.txt")).toString(), /Details: 128%/);
        const jpeg = await read(".png"); // The historical filenames have a PNG suffix.
        assert.equal(jpeg.readUInt16BE(0), 0xffd8);
        await page.setContent('<style>body{margin:0}</style><img src="data:image/jpeg;base64,' + jpeg.toString("base64") + '">');
        const size = await page.evaluate(async () => {
          const img = document.images[0];
          await img.decode();
          return [img.naturalWidth, img.naturalHeight];
        });
        assert.deepEqual(size, [1600, 900]);
        const png = await page.screenshot({ clip });
        await writeFile(join(directory, id + "-" + step + ".png"), png);
        sample[step] = { captureSha256: sha(jpeg), pngSha256: sha(png) };
      }
      samples.push(sample);
    }
    const manifest = { browser: browser.version(), clip, samples };
    await writeFile(join(directory, "manifest.json"), JSON.stringify(manifest, null, 2) + "\n");
  } finally { await browser.close(); }
}

export async function readPowerPointPairs() {
  const raw = await load(folder + "manifest.json");
  const manifest = JSON.parse(raw);
  assert.deepEqual(manifest.clip, clip);
  assert.deepEqual(manifest.samples.map(s => s.id), fixtureCatalog.map(f => f.id));
  const pairs = [];
  for (const sample of manifest.samples) {
    const { id } = sample;
    const { record, recordSha256, prefix, captures } = await evidence(id);
    assert.equal(sample.recordSha256, recordSha256);
    const images = [];
    for (const step of ["first", "reopen"]) {
      assert.equal(sample[step].captureSha256, captures[prefix + step + ".png"]);
      const bytes = await load(folder + id + "-" + step + ".png");
      assert.equal(sha(bytes), sample[step].pngSha256);
      assert.equal(bytes.readUInt32BE(16), clip.width);
      assert.equal(bytes.readUInt32BE(20), clip.height);
      images.push(bytes.toString("base64"));
    }
    pairs.push({ id, record, images, target: edits[id] });
  }
  return { pairs, cursor, manifestSha256: sha(raw) };
}

export async function powerpointAudit() {
  const { pairs, manifestSha256 } = await readPowerPointPairs();
  const results = [];
  await withPageReader(async compare => {
    for (const { id, record, images, target } of pairs) {
      const { difference } = await compare(images, { target, cursor, fixture: id });
      if (difference.motion) {
        const before = id === "geometry" ? record.outerOffsetBeforeEMU : [record.sourceFrameEMU[0]];
        const after = id === "geometry" ? record.outerOffsetAfterEMU : [record.savedFrameEMU[0]];
        const scale = [clip.width / 960, clip.height / 540];
        difference.projected = after.map((v, i) => Number(((v - before[i]) * scale[i] / 12700).toFixed(4)));
      }
      results.push({ id, target, ...difference });
    }
  });
  return { manifestSha256, cursor, results };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  if (process.argv[2] === "--collect") await collect(process.argv[3]);
  else console.log(JSON.stringify(await powerpointAudit(), null, 2));
}
