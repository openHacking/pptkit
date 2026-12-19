#!/usr/bin/env python3
"""Render the exact PowerPoint observation inputs and outputs with stable Impress."""
import argparse
import importlib.util
import json
import platform
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import fitz

spec = importlib.util.spec_from_file_location('render', Path(__file__).with_name('corpus-headless-render-audit.py'))
render = importlib.util.module_from_spec(spec)
spec.loader.exec_module(render)
ROOT = render.ROOT
FIXTURES = ROOT / 'tests/fixtures'
DOCS = ROOT / 'docs/testing'


def inputs():
    manifest = json.loads((FIXTURES / 'powerpoint-pages/manifest.json').read_text())
    records = {render.sha(p): p for p in DOCS.glob('corpus-*-powerpoint*-evidence.json')}
    samples = manifest['samples']
    if [s['id'] for s in samples] != [r['fixture'] for r in json.loads((DOCS / 'libreoffice-evidence.json').read_text())['fixtures']]:
        raise ValueError('Unexpected PowerPoint sample set')
    for sample in samples:
        name = sample['id']
        record = json.loads(records[sample['recordSha256']].read_text())
        for step, key in [('first', 'input'), ('reopen', 'output')]:
            path = FIXTURES / 'powerpoint-inputs' / f'{name}.pptx' if step == 'first' else ROOT / record[key]['path']
            if render.sha(path) != record[key]['sha256']:
                raise ValueError(f'PowerPoint package mismatch: {path}')
            slides = render.retained.slides(path)
            if not slides or slides[0]['hidden'] or any(not s['hidden'] for s in slides[1:]):
                raise ValueError(f'Expected only the first slide visible: {path}')
            with zipfile.ZipFile(path) as archive:
                size = ET.fromstring(archive.read('ppt/presentation.xml')).find(render.retained.P + 'sldSz')
                if (size.get('cx'), size.get('cy')) != ('12192000', '6858000'):
                    raise ValueError(f'Unexpected slide dimensions: {path}')
            yield name, step, path


def raster(page):
    rect = page.rect
    if page.rotation or abs(rect.width - 960) > 0.05 or abs(rect.height - 540) > 0.05:
        raise ValueError(f'Unexpected page geometry: {rect}')
    matrix = fitz.Matrix(1227 / rect.width, 690 / rect.height)
    pix = page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)
    if (pix.width, pix.height) != (1227, 690):
        raise ValueError('Unexpected raster dimensions')
    return pix


def collect(executable, target):
    stable = json.loads((DOCS / 'libreoffice-stable-macos-evidence.json').read_text())
    version = subprocess.run([executable, '--version'], check=True, capture_output=True, text=True, timeout=30).stdout.strip()
    if version != stable['application'] or fitz.VersionBind != stable['pymupdfVersion']:
        raise ValueError('Expected pinned stable macOS LibreOffice and PyMuPDF versions')
    cases = list(inputs())
    if target.exists():
        raise FileExistsError(target)
    (ROOT / '.tmp').mkdir(exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix='corpus-cross-', dir=ROOT / '.tmp')).resolve()
    print('PDFs and logs:', work)
    log = render.convert(executable, work / 'profile', work, [p for _, _, p in cases])
    (work / 'log.json').write_text(json.dumps(log, indent=2))
    records = []
    target.mkdir(parents=True, exist_ok=False)
    for fixture, step, path in cases:
        pdf = work / (path.stem + '.pdf')
        png = target / f'{fixture}-{step}.png'
        with fitz.open(pdf) as doc:
            if doc.is_repaired or len(doc) != 1:
                raise ValueError(f'Unexpected page count or PDF repair: {pdf}')
            page = doc[0]
            pix = raster(page)
            png.write_bytes(pix.tobytes('png'))
            records.append({'fixture': fixture, 'step': step, 'pptxSha256': render.sha(path),
                            'pdfSha256': render.sha(pdf), 'pngSha256': render.sha(png),
                            'rectPt': list(page.rect), 'fonts': sorted({f[3].split('+')[-1] for f in page.get_fonts()}),
                            'text': page.get_text().splitlines()})
    result = {'application': version, 'platform': platform.platform(), 'pymupdf': fitz.VersionBind,
              'warnings': sorted(set(log['stderr'].splitlines())), 'pages': records}
    (target / 'manifest.json').write_text(json.dumps(result, ensure_ascii=False, indent=2) + '\n')


def verify_repeat(directory, reference):
    # Conversion timestamps can change the PDF container. Verify each rendered
    # page against both its own manifest and the retained observation.
    def observation(base):
        manifest = json.loads((base / 'manifest.json').read_text())
        for item in manifest['pages']:
            png = base / (item['fixture'] + '-' + item['step'] + '.png')
            if render.sha(png) != item['pngSha256']:
                raise ValueError(f'Render hash mismatch: {png}')
            del item['pdfSha256']
        return manifest

    if observation(directory) != observation(reference):
        raise ValueError('Native run differs from the retained comparison')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('executable')
    parser.add_argument('target', type=Path)
    parser.add_argument('--check', action='store_true', help='Compare regenerated renders with the retained run')
    args = parser.parse_args()
    collect(args.executable, args.target)
    if args.check:
        verify_repeat(args.target, FIXTURES / 'cross-application-pages')
        print('Verified 14 rendered pages and their extracted text and fonts')
