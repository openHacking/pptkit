import { readFile } from "node:fs/promises";
import { chromium } from "@playwright/test";

async function decodeAndCompare({ images, moduleUrl, regions }) {
  const { comparePages, compareEdit } = await import(moduleUrl);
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
  return { hashes, difference: regions ? compareEdit(...decoded, regions) : comparePages(...decoded) };
}

export async function withPageReader(run) {
  const source = await readFile(new URL("./corpus-raster-delta.mjs", import.meta.url));
  const moduleUrl = "data:text/javascript;base64," + source.toString("base64");
  const browser = await chromium.launch();
  try {
    const page = await browser.newPage();
    // Local synthetic HTTPS origin for Web Crypto. No network access.
    await page.route("**/*", route => route.fulfill({ contentType: "text/html", body: "<!doctype html>" }));
    await page.goto("https://corpus.invalid/");
    return await run((images, regions) => page.evaluate(decodeAndCompare, { images, moduleUrl, regions }));
  } finally { await browser.close(); }
}
