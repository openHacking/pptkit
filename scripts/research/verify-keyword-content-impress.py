"""Verify the retained ZIP/XML evidence or repeat the six three-round Impress runs."""
import argparse
import hashlib
import json
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

FIXTURES = Path(__file__).resolve().parents[2] / 'tests/fixtures/keyword-content-impress'
CP = '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}'
DC = '{http://purl.org/dc/elements/1.1/}'
LANG = '{http://www.w3.org/XML/1998/namespace}lang'
RESAVED = {
    'control': ' end', 'edited': ' end', 'aggregate': '前 设计 R&D 中文 / resetfin end',
    'children': None, 'language': '中文', 'plain': 'alpha beta',
}


def inspect(path):
    with zipfile.ZipFile(path) as archive:
        if archive.testzip() or len(archive.namelist()) != len(set(archive.namelist())):
            raise ValueError(f'Invalid ZIP: {path}')
        core = ET.fromstring(archive.read('docProps/core.xml'))
    if core.tag != CP + 'coreProperties' or len(set(e.tag for e in core)) != len(core):
        raise ValueError(f'Unexpected root or duplicate property: {path}')
    for tag, expected in [(DC + 'title', 'Keyword retention'), (DC + 'creator', 'PPTKit'), (CP + 'revision', '7')]:
        if core.findtext(tag) != expected:
            raise ValueError(f'Changed {tag}: {path}')
    keyword = core.find(CP + 'keywords')
    if keyword is None:
        return None
    values = []
    for child in keyword:
        if child.tag != CP + 'value' or len(child):
            raise ValueError(f'Unexpected keyword child: {path}')
        values.append((child.get(LANG), child.text or '', child.tail or ''))
    return keyword.get(LANG), keyword.text or '', values


def expected_input(name):
    if name == 'aggregate':
        return None, '前:设计, R&D 中文 / resetfin; end', []
    if name == 'plain':
        return None, 'alpha, beta', []
    if name == 'children':
        return None, '', [(None, '甲', ''), ('en', 'two', '')]
    if name == 'language':
        return 'zh', '中文', []
    return 'zh', '前:', [(None, '设计', ', '), ('en', 'design' if name == 'control' else 'R&D 中文', ' / '),
                      ('', 'reset', ''), ('fr', '' if name == 'control' else 'fin', '; end')]


def verify(soffice=None):
    hashes = json.loads((FIXTURES / 'sha256.json').read_text())
    for name in RESAVED:
        for i in range(4):
            path = FIXTURES / f'{name}-{i}.pptx'
            if hashlib.sha256(path.read_bytes()).hexdigest() != hashes[path.name]:
                raise ValueError(f'Hash mismatch: {path}')
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        inputs = {name: FIXTURES / f'{name}-0.pptx' for name in RESAVED}
        for name, path in inputs.items():
            if inspect(path) != expected_input(name):
                raise ValueError(f'Incorrect input: {path}')
        for i in range(1, 4):
            if soffice:
                out = root / str(i)
                out.mkdir()
                subprocess.run([soffice, f'-env:UserInstallation={(root / f"profile-{i}").as_uri()}',
                                '--headless', '--convert-to', 'pptx:Impress Office Open XML', '--outdir', str(out),
                                *map(str, inputs.values())], check=True, timeout=120)
                inputs = {name: out / path.name for name, path in inputs.items()}
            for name, text in RESAVED.items():
                path = inputs[name] if soffice else FIXTURES / f'{name}-{i}.pptx'
                actual = inspect(path)
                if actual != (None if text is None else (None, text, [])):
                    raise ValueError(f'Unexpected round {i} result for {name}: {actual!r}')
    print('Verified six keyword cases over three Impress resaves each.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--soffice', help='Repeat with a local LibreOffice executable in temporary profiles.')
    verify(parser.parse_args().soffice)
