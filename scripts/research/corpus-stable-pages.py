#!/usr/bin/env python3
"""Retain lossless visible pages from the two pinned stable REL-02 runs."""
import hashlib
import importlib.util
import json
import sys
from pathlib import Path

import fitz

ROOT = Path(__file__).resolve().parents[2]
DOCS = ROOT / 'docs/testing'
spec = importlib.util.spec_from_file_location('structure', Path(__file__).with_name('corpus-pdf-structure-audit.py'))
structure = importlib.util.module_from_spec(spec)
spec.loader.exec_module(structure)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def verified(path, expected):
    data = path.read_bytes()
    if digest(data) != expected['sha256'] or len(data) != expected.get('bytes', len(data)):
        raise ValueError(f'Artifact hash or length mismatch: {path}')
    return data


def capture(doc):
    if doc.is_repaired or len(doc) != 1:
        raise ValueError('Expected one visible page and no PDF repair')
    page = doc[0]
    if not (959 < page.rect.width < 961 and 539 < page.rect.height < 541):
        raise ValueError(f'Unexpected corpus page size: {page.rect}')
    pix = page.get_pixmap(dpi=144, colorspace=fitz.csRGB, alpha=False)
    return pix.tobytes('png'), {
        'rectPt': list(page.rect), 'rgbSha256': digest(pix.samples),
        'fonts': sorted({font[3].split('+')[-1] for font in page.get_fonts()}),
    }


def maximum(values):
    value = max(values, default=None)
    return round(value, 6) if value is not None else None


def compare_structure(a, b):
    comparison = structure.compare_pages(a, b)
    text, drawings = comparison['text'], comparison['drawings']
    spans, paths = text.get('ordinalSpans'), drawings.get('ordinalPaths')
    left, right = comparison['sourceImages'], comparison['savedImages']
    def pixels(images):
        return [(i['width'], i['height'], i['components'], i['pixelsSha256']) for i in images]
    def placements(images):
        return [rect for image in images for rect in image['placements']]
    x, y = placements(left), placements(right)
    return {
        'textEqual': text['extractedTextEqual'],
        'spanCounts': [text['spanCountSource'], text['spanCountSaved']],
        'spanTextFontSizeEqual': spans is not None and all(
            s['textEqual'] and s['fontEqual'] and not s['sizeDelta'] for s in spans),
        'maxSpanBoxDeltaPt': maximum(s['bboxMaxDelta'] for s in spans or []),
        'pathCounts': [drawings['countSource'], drawings['countSaved']],
        'maxPathBoxDeltaPt': maximum(p['rectMaxDelta'] for p in paths or []),
        'imageCounts': [len(left), len(right)],
        'decodedImagesEqual': pixels(left) == pixels(right),
        'imagePlacementCounts': [len(x), len(y)],
        'maxImageBoxDeltaPt': maximum(structure.rect_delta(u, v) for u, v in zip(x, y)) if len(x) == len(y) else None,
    }


def collect():
    pin = (DOCS / 'libreoffice-evidence.json').read_bytes()
    sources = {r['fixture']: r['input'] for r in json.loads(pin)['fixtures']}
    records, images = [], {}
    for platform in ('macos', 'linux'):
        data = (DOCS / f'libreoffice-stable-{platform}-evidence.json').read_bytes()
        run = json.loads(data)
        if run['pymupdfVersion'] != fitz.VersionBind or run['pinnedCorpusEvidenceSha256'] != digest(pin):
            raise ValueError('Unexpected rasterizer or corpus revision')
        if [r['fixture'] for r in run['fixtures']] != list(sources):
            raise ValueError('Missing, duplicate or reordered fixture')
        base = ROOT / run['directory']
        for item in run['fixtures']:
            name = item['fixture']
            if item['source']['sha256'] != sources[name]['sha256']:
                raise ValueError(f'Unexpected source for {name}')
            record = {'platform': platform, 'fixture': name, 'runSha256': digest(data)}
            pdfs = []
            for kind, folder, key, pptx in (
                ('source', 'source-pdf', 'sourcePdf', ROOT / '.tmp/fixtures'),
                ('saved', 'reopened-pdf', 'reopenedPdf', base / 'saved'),
            ):
                verified(pptx / f'{name}.pptx', item[kind])
                if item[key]['pages'] != 1 or sum(not s['hidden'] for s in item[kind]['slides']) != 1:
                    raise ValueError(f'Expected one visible slide for {name}')
                pdfs.append(verified(base / folder / f'{name}.pdf', item[key]))
                with fitz.open(stream=pdfs[-1], filetype='pdf') as doc:
                    png, info = capture(doc)
                file = f'{platform}-{name}-{kind}.png'
                if kind == 'saved' and png == images[record['source']['file']]:
                    file = record['source']['file']
                images[file] = png
                record[kind] = dict(info, file=file, pngSha256=digest(png), pdfSha256=item[key]['sha256'])
            if record['source']['rectPt'] != record['saved']['rectPt']:
                raise ValueError(f'Page geometry changed for {name}')
            with fitz.open(stream=pdfs[0], filetype='pdf') as a, fitz.open(stream=pdfs[1], filetype='pdf') as b:
                records.append(dict(record, structure=compare_structure(a[0], b[0])))
    return images, {'dpi': 144, 'pymupdf': fitz.VersionBind, 'pairs': records}


if __name__ == '__main__':
    target = Path(sys.argv[1])
    pages, manifest = collect()
    target.mkdir(parents=True, exist_ok=False)
    for name, content in pages.items():
        (target / name).write_bytes(content)
    (target / 'manifest.json').write_text(json.dumps(manifest, indent=2) + '\n')
