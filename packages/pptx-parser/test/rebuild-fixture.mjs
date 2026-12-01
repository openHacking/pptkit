import { createPresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { pack } from "./opc-fixture.mjs";
import { png, validGif } from "./image-fixture.mjs";

export async function rebuildFixture() {
  const document = createPresentation();
  document.addSlide({ elements: [{ type: "shape", shape: "rect", box: { x: 0, y: 0, width: 120, height: 80 } }] });
  const candidate = (await generatePptx(document)).bytes;
  const parts = readGeneratedZip(candidate);
  const types = parts.get("[Content_Types].xml");
  parts.delete("[Content_Types].xml");
  parts.set("orphan/vendor.xml", Buffer.from('<vendor xmlns="urn:vendor"><state/></vendor>'));
  const source = pack(Object.fromEntries(parts), types);
  return { source, candidate, parts, types };
}

export async function rebuildShapeEffectFixture() {
  const { candidate, parts, types } = await rebuildFixture();
  const slide = "ppt/slides/slide1.xml";
  const base = parts.get(slide).toString();
  const packWithEffects = (effects, retainedXml = base) => pack(Object.fromEntries(new Map(parts).set(slide,
    retainedXml.replace("</p:spPr>", `<a:effectLst>${effects}</a:effectLst></p:spPr>`))), types);
  const effects = '<a:glow rad="12700"><a:srgbClr val="DC3E61"/></a:glow><a:softEdge rad="25400"/>';
  return { source: packWithEffects(effects), candidate, base, effects, packWithEffects };
}

export async function rebuildAssetFixture() {
  const document = createPresentation();
  const shared = document.registerAsset({ id: "source-image-1", kind: "image", mimeType: "image/png", source: { type: "bytes", value: png } });
  const other = document.registerAsset({ id: "source-image-2", kind: "image", mimeType: "image/gif", source: { type: "bytes", value: validGif } });
  const first = document.addSlide();
  const second = document.addSlide();
  first.addElement({ type: "image", assetId: shared.id, name: "Cover", fit: "stretch", box: { x: 10, y: 20, width: 80, height: 40 } });
  second.addElement({ type: "image", assetId: other.id, name: "Icon", fit: "stretch", box: { x: 10, y: 20, width: 50, height: 50 } });
  second.addElement({ type: "image", assetId: shared.id, name: "Shared", fit: "stretch", box: { x: 80, y: 20, width: 80, height: 40 } });
  return (await generatePptx(document)).bytes;
}
