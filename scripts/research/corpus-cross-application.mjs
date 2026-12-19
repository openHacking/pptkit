import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { withPageReader } from "./corpus-page-reader.mjs";
import { readPowerPointPairs } from "./corpus-powerpoint-audit.mjs";

const load = name => readFile(new URL("../../tests/fixtures/cross-application-pages/" + name, import.meta.url));
const sha = bytes => createHash("sha256").update(bytes).digest("hex");

export async function crossApplicationAudit() {
  const { pairs, cursor, manifestSha256 } = await readPowerPointPairs();
  const raw = await load("manifest.json");
  const { pages, application, pymupdf } = JSON.parse(raw);
  const stable = JSON.parse(await readFile(new URL("../../docs/testing/libreoffice-stable-macos-evidence.json", import.meta.url)));
  assert.equal(application, stable.application);
  assert.equal(pymupdf, stable.pymupdfVersion);
  assert.deepEqual(pages.map(p => [p.fixture, p.step]), pairs.flatMap(({ id }) => [[id, "first"], [id, "reopen"]]));
  const results = [];
  await withPageReader(async compare => {
    for (const { id, record, images, target } of pairs) {
      for (const [index, step] of ["first", "reopen"].entries()) {
        const page = pages[results.length];
        assert.equal(page.pptxSha256, (index === 0 ? record.input : record.output).sha256);
        const png = await load(id + "-" + step + ".png");
        assert.equal(sha(png), page.pngSha256);
        const { difference } = await compare([images[index], png.toString("base64")],
          { fixture: id, target, cursor, crossApplication: true });
        const { full, areas, motion, chart } = difference;
        results.push({ id, step, changed: full.changed - areas.cursor.changed,
          residual: full.residual - areas.cursor.residual, pointer: areas.cursor,
          ...(motion ? { displacement: motion } : {}), ...(chart ? { chart } : {}) });
      }
    }
  });
  return { powerpointManifestSha256: manifestSha256, impressManifestSha256: sha(raw), cursor, results };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  console.log(JSON.stringify(await crossApplicationAudit(), null, 2));
}
