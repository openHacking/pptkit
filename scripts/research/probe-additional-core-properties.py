"""Compare fresh and source-edited PPTX core or extended properties across three Impress resaves."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import tempfile
from xml.etree import ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[2]
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC = "http://purl.org/dc/elements/1.1/"
REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
FIELDS = ("category", "contentStatus", "identifier", "lastModifiedBy", "version", "lastPrinted")
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
EXTENDED_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
EXTENDED_FIELDS = ("Manager", "Template", "Company")
GENERATE = """
import { writeFile } from "node:fs/promises";
import { createPresentation } from "./packages/core/dist/index.js";
import { generatePptx } from "./packages/pptx-exporter/dist/index.js";
import { importPptx } from "./packages/pptx-parser/dist/index.js";
const extended = process.argv[3] === "extended";
const doc = createPresentation({ metadata: extended ? {
  manager: "Reviewer A", templateName: "Blue & Gold.potx", company: "Studio A"
} : {
  category: "Design & QA", contentStatus: "Draft", identifier: "0007",
  lastModifiedBy: "Reviewer A", version: "01.00", lastPrintedAt: "2024-02-29T10:20:30.123Z"
} });
doc.addSlide();
const source = (await generatePptx(doc)).bytes;
await writeFile(process.argv[1], source);
const session = await importPptx(source, { projection: "content", metadataSaveProfile: extended ? "extended-descriptive-v19" : "core-properties-v18" });
try {
  session.document.setMetadata(extended ? { ...session.document.metadata,
    manager: "Reviewer B", templateName: "Second.potx", company: "Studio B"
  } : { ...session.document.metadata,
    category: "Review <B>", contentStatus: "Approved", identifier: "0008",
    lastModifiedBy: "Reviewer B", version: "02.00", lastPrintedAt: "2025-01-02T03:04:05.456Z"
  });
  const p = await session.prepareSave({ mode: "edit" });
  if (p.status !== "ready" || p.plan.report.changes.length !== (extended ? 3 : 6)) throw Error(JSON.stringify(p.report ?? p.plan.report));
  await writeFile(process.argv[2], (await session.save(p.plan)).bytes);
} finally { session.dispose(); }
"""


def inspect(path, extended=False):
    fields = EXTENDED_FIELDS if extended else FIELDS
    target = "docProps/app.xml" if extended else "docProps/core.xml"
    relation = EXTENDED_REL if extended else REL
    content = ("application/vnd.openxmlformats-officedocument.extended-properties+xml" if extended
               else "application/vnd.openxmlformats-package.core-properties+xml")
    expected_root = f"{{{EP}}}Properties" if extended else f"{{{CP}}}coreProperties"
    with zipfile.ZipFile(path) as package:
        if package.testzip() or len(package.namelist()) != len(set(package.namelist())):
            raise ValueError("Corrupt or duplicate package entry")
        rel, = [r for r in ET.fromstring(package.read("_rels/.rels")) if r.get("Type") == relation]
        part = rel.attrib["Target"].lstrip("/")
        if rel.get("TargetMode", "Internal") != "Internal" or part != target:
            raise ValueError("Unexpected properties relationship")
        declared, = [e for e in ET.fromstring(package.read("[Content_Types].xml"))
                     if e.tag == f"{{{CT}}}Override" and e.get("PartName") == "/" + part]
        if declared.get("ContentType") != content:
            raise ValueError("Unexpected properties content type")
        root = ET.fromstring(package.read(part))
        if root.tag != expected_root:
            raise ValueError("Unexpected properties root")
        values = {}
        for child in root:
            name = child.tag.split("}")[-1]
            if name not in fields:
                continue
            namespace = EP if extended else DC if name == "identifier" else CP
            if name in values or child.tag != f"{{{namespace}}}{name}" or len(child):
                raise ValueError(f"Invalid or duplicate {name}")
            values[name] = child.text or ""
        return {field: values.get(field) for field in fields}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--soffice", default="soffice")
    parser.add_argument("--extended", action="store_true", help="Check Manager, Template and Company in app.xml")
    args = parser.parse_args()
    app = args.soffice
    version = subprocess.run([app, "--version"], check=True, capture_output=True, text=True, timeout=30).stdout.strip()
    base = ROOT / ".tmp" / ("descriptive-properties" if args.extended else "additional-core-properties")
    base.mkdir(parents=True, exist_ok=True)
    run = Path(tempfile.mkdtemp(dir=base))
    inputs = [run / "control.pptx", run / "edited.pptx"]
    subprocess.run(["node", "--input-type=module", "-e", GENERATE, *inputs, "extended" if args.extended else "core"], cwd=ROOT, check=True, timeout=60)
    names = EXTENDED_FIELDS if args.extended else FIELDS
    expected = [
        ["Reviewer A", "Blue & Gold.potx", "Studio A"],
        ["Reviewer B", "Second.potx", "Studio B"],
    ] if args.extended else [
        ["Design & QA", "Draft", "0007", "Reviewer A", "01.00", "2024-02-29T10:20:30.123Z"],
        ["Review <B>", "Approved", "0008", "Reviewer B", "02.00", "2025-01-02T03:04:05.456Z"],
    ]
    records = []
    for source, values in zip(inputs, expected, strict=True):
        for index in range(4):
            if index:
                out = run / source.stem / str(index)
                out.mkdir(parents=True)
                subprocess.run([app, "-env:UserInstallation=" + (out / "profile").as_uri(), "--headless",
                                "--convert-to", "pptx", "--outdir", out, source],
                               capture_output=True, check=True, timeout=90)
                source = out / source.name
            fields = inspect(source, args.extended)
            if index == 0 and fields != dict(zip(names, values, strict=True)):
                raise ValueError(f"Input disagrees with expected fields: {fields}")
            records.append(dict(branch=source.stem, round=index, fields=fields,
                                sha256=hashlib.sha256(source.read_bytes()).hexdigest()))
    print(json.dumps(dict(producer=version, records=records), indent=2))


if __name__ == "__main__":
    main()
