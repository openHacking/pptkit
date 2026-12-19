import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { chromium } from "@playwright/test";
import { fixtureCatalog } from "../../tests/fixtures/presentations.mjs";

const sha = bytes => createHash("sha256").update(bytes).digest("hex");
const root = new URL("../../", import.meta.url);
const load = path => readFile(new URL(path, root));
const folder = "tests/fixtures/stable-pages/";
const ids = fixtureCatalog.map(f => f.id);

async function decodeAndCompare({ images, moduleUrl }) {
  const { comparePages } = await import(moduleUrl);
  const decoded = [];
  for (const png of images) {
    const image = await createImageBitmap(await (await fetch("data:image/png;base64," + png)).blob(), { colorSpaceConversion: "none" });
    const { width, height } = image;
    const ctx = new OffscreenCanvas(width, height).getContext("2d");
    ctx.drawImage(image, 0, 0);
    image.close();
    const rgba = ctx.getImageData(0, 0, width, height).data;
    const data = new Uint8Array(width * height * 3);
    for (let i = 0, j = 0; i < rgba.length; i += 4) {
      if (rgba[i+3] !== 255) throw new Error("Unexpected transparency");
      data[j++] = rgba[i]; data[j++] = rgba[i+1]; data[j++] = rgba[i+2];
    }
    decoded.push({ data, width, height });
  }
  const hashes = [];
  for (const { data } of decoded) {
    const digest = await crypto.subtle.digest("SHA-256", data);
    hashes.push(Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, "0")).join(""));
  }
  return { hashes, difference: comparePages(...decoded) };
}

export async function stableAudit() {
  const bytes = await load(folder + "manifest.json");
  const { pairs, dpi, pymupdf } = JSON.parse(bytes);
  const platforms = ["macos", "linux"];
  assert.equal(dpi, 144);
  assert.deepEqual(pairs.map(p => [p.platform, p.fixture]), platforms.flatMap(platform => ids.map(id => [platform, id])));
  const corpus = await load("docs/testing/libreoffice-evidence.json");
  const pinned = JSON.parse(corpus).fixtures;
  const moduleUrl = "data:text/javascript;base64," + (await load("scripts/research/corpus-raster-delta.mjs")).toString("base64");
  const browser = await chromium.launch();
  const results = [];
  try {
    const page = await browser.newPage();
    // Local synthetic HTTPS origin for Web Crypto. No network access.
    await page.route("**/*", route => route.fulfill({ contentType: "text/html", body: "<!doctype html>" }));
    await page.goto("https://corpus.invalid/");
    for (const platform of platforms) {
      const raw = await load("docs/testing/libreoffice-stable-" + platform + "-evidence.json");
      const run = JSON.parse(raw);
      assert.equal(run.pinnedCorpusEvidenceSha256, sha(corpus));
      assert.equal(run.pymupdfVersion, pymupdf);
      assert.deepEqual(run.fixtures.map(f => f.fixture), ids);
      for (const pair of pairs.filter(p => p.platform === platform)) {
        const { fixture, source, saved } = pair;
        const entry = run.fixtures.find(f => f.fixture === fixture);
        assert.equal(entry.source.sha256, pinned.find(f => f.fixture === fixture).input.sha256);
        assert.equal(pair.runSha256, sha(raw));
        assert.deepEqual(source.rectPt, saved.rectPt);
        const images = [];
        for (const [info, pdf] of [[source, entry.sourcePdf], [saved, entry.reopenedPdf]]) {
          assert.equal(pdf.pages, 1);
          assert.equal(info.pdfSha256, pdf.sha256);
          assert.ok([platform + "-" + fixture + "-source.png", platform + "-" + fixture + "-saved.png"].includes(info.file));
          const png = await load(folder + info.file);
          assert.equal(sha(png), info.pngSha256);
          assert.equal(png.readUInt32BE(16), Math.ceil(info.rectPt[2] * dpi / 72));
          assert.equal(png.readUInt32BE(20), Math.ceil(info.rectPt[3] * dpi / 72));
          images.push(png.toString("base64"));
        }
        const { hashes, difference } = await page.evaluate(decodeAndCompare, { images, moduleUrl });
        assert.deepEqual(hashes, [source.rgbSha256, saved.rgbSha256]);
        results.push({ platform, fixture, ...difference });
      }
    }
  } finally { await browser.close(); }
  return { manifestSha256: sha(bytes), dpi, results };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  console.log(JSON.stringify(await stableAudit(), null, 2));
}
