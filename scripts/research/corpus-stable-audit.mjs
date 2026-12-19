import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { withPageReader } from "./corpus-page-reader.mjs";
import { fixtureCatalog } from "../../tests/fixtures/presentations.mjs";

const sha = bytes => createHash("sha256").update(bytes).digest("hex");
const root = new URL("../../", import.meta.url);
const load = path => readFile(new URL(path, root));
const folder = "tests/fixtures/stable-pages/";
const ids = fixtureCatalog.map(f => f.id);

export async function stableAudit() {
  const bytes = await load(folder + "manifest.json");
  const { pairs, dpi, pymupdf } = JSON.parse(bytes);
  const platforms = ["macos", "linux"];
  assert.equal(dpi, 144);
  assert.deepEqual(pairs.map(p => [p.platform, p.fixture]), platforms.flatMap(platform => ids.map(id => [platform, id])));
  const corpus = await load("docs/testing/libreoffice-evidence.json");
  const pinned = JSON.parse(corpus).fixtures;
  const results = [];
  await withPageReader(async compare => {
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
        const { hashes, difference } = await compare(images);
        assert.deepEqual(hashes, [source.rgbSha256, saved.rgbSha256]);
        results.push({ platform, fixture, ...difference });
      }
    }
  });
  return { manifestSha256: sha(bytes), dpi, results };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  console.log(JSON.stringify(await stableAudit(), null, 2));
}
