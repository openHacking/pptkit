import { createPresentation } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { readGeneratedZip } from "../../../tests/support/read-generated-zip.mjs";
import { pack } from "./opc-fixture.mjs";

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
