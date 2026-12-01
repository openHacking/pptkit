import { body, contentFixture, shape } from "./content-fixture.mjs";
import { relationships } from "./opc-fixture.mjs";

export const slidePart = "deck/z.xml";
export const notesPart = "deck/notes.xml";
export const mceNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

export function mceDrawingFixture(strict, selectChoice) {
  const common = `xmlns:mc="${mceNamespace}" xmlns:v="urn:outer" xmlns:unknown="urn:unsupported" mc:Ignorable="v" mc:ProcessContent="v:wrap"`;
  const textbox = (text, id, notes = false, opaque = false) => {
    let properties = notes ? '<p:ph type="body"/>' : "";
    if (opaque) {
      const sourceOnly = shape({ id, text: body('<a:p><a:r><a:t>Opaque sentinel</a:t></a:r></a:p>'), txBox: true });
      properties += `<p:extLst><p:ext uri="urn:opaque"><o:holder xmlns:o="urn:opaque" mc:MustUnderstand="unknown">${sourceOnly}</o:holder></p:ext></p:extLst>`;
    }
    return shape({ id, text: body(`<a:p><a:r><a:t>${text}</a:t></a:r>${notes ? "<a:br/>" : ""}</a:p>`), txBox: true }).replace("<p:nvPr/>", `<p:nvPr>${properties}</p:nvPr>`);
  };
  const alternate = (id, notes) => `<mc:AlternateContent>
    <mc:Choice Requires="${selectChoice ? "p" : "unknown"}"><v:wrap>${textbox("Choice", id, notes, true)}</v:wrap></mc:Choice>
    <mc:Fallback><v:wrap><v:wrap xmlns:v="urn:inner" mc:Ignorable="v" mc:ProcessContent="v:wrap">${textbox("Fallback", id, notes, true)}</v:wrap></v:wrap></mc:Fallback>
  </mc:AlternateContent>`;
  const fixture = contentFixture(alternate("2", false) + `<v:wrap>${textbox("Outer scope restored", "3")}</v:wrap>`, strict);
  fixture.parts[slidePart] = fixture.parts[slidePart].replace("<p:sld ", `<p:sld ${common} `);
  const rootShape = '<p:nvGrpSpPr><p:cNvPr id="1" name="Root"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  fixture.parts[notesPart] = fixture.p("notes", `<p:cSld><p:spTree>${rootShape}${alternate("2", true)}</p:spTree></p:cSld>`, `xmlns:a="${fixture.A}" ${common}`);
  fixture.types[notesPart] = "presentationml.notesSlide";
  fixture.parts["deck/_rels/z.xml.rels"] = relationships([fixture.rel("layout", "slideLayout", "layout.xml"), fixture.rel("notes", "notesSlide", "notes.xml")]);
  fixture.parts["deck/_rels/notes.xml.rels"] = relationships([fixture.rel("owner", "slide", "z.xml")]);
  return fixture;
}
