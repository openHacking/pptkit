"""Check three interleaved source splits independently of Parser and Exporter."""
import argparse
import hashlib
import json
import runpy
import subprocess
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1] / 'tests/fixtures/section-splits'
SEED = ROOT.parent / 'section-impress/merge1-0.pptx'
MAIN = 'ppt/presentation.xml'
inspect = runpy.run_path(str(HERE / 'inspect-authored-sections.py'))['inspect']


def outside_sections(path):
    with zipfile.ZipFile(path) as archive:
        if len(archive.namelist()) != len(set(archive.namelist())) or archive.testzip():
            raise ValueError(f'Invalid archive {path}')
        parts = {name: archive.read(name) for name in archive.namelist()}
    root = ET.fromstring(parts[MAIN])
    sections = root.findall('.//{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst')
    if len(sections) != 1:
        raise ValueError(f'Unexpected native section list count in {path}')
    sections[0][:] = []
    parts[MAIN] = ET.tostring(root)
    return parts


def verify(soffice):
    hashes = json.loads((ROOT / "sha256.json").read_text())
    previous = SEED
    with tempfile.TemporaryDirectory() as directory:
        base = Path(directory).resolve()
        for i in range(1, 4):
            edit = ROOT / f'edit-{i}.pptx'
            saved = ROOT / f'office-{i}.pptx'
            plan = json.loads((ROOT / f'plan-{i}.json').read_text())
            if hashlib.sha256(previous.read_bytes()).hexdigest() != plan['sourceSha256']:
                raise ValueError(f'Stale source digest in round {i}')
            for path in (edit, saved):
                if hashlib.sha256(path.read_bytes()).hexdigest() != hashes[path.name]:
                    raise ValueError(f'Unexpected archive digest for {path.name}')
            if outside_sections(previous) != outside_sections(edit):
                raise ValueError(f'Unexpected change outside native sections in round {i}')
            original = inspect(previous)
            changes = {item['sectionGuid']: item for item in plan['edits']}
            retained = []
            for section in original:
                change = changes.pop(section['id'], None)
                if change:
                    if change['expected'] != section['slides']:
                        raise ValueError('Stale member list')
                    if change['replacement'] is None:
                        continue
                    section['slides'] = change['replacement']
                retained.append(section)
            actual = inspect(edit)
            if changes or len(retained) + len(plan['additions']) != len(actual):
                raise ValueError('Invalid section plan')
            for added in sorted(plan['additions'], key=lambda item: item['index']):
                index = added['index']
                guid = actual[index]['id']
                if not guid or guid in {s['id'] for s in original}:
                    raise ValueError('New section has a missing or reused GUID')
                retained.insert(index, dict(id=guid, name=added['name'], slides=added['slideIds']))
            if actual != retained or inspect(saved) != retained:
                raise ValueError(f'Unexpected partition in round {i}')
            if soffice:
                out = base / str(i)
                out.mkdir()
                subprocess.run([soffice, f'-env:UserInstallation={(base / f"profile-{i}").as_uri()}',
                                '--headless', '--convert-to', 'pptx:Impress Office Open XML', '--outdir',
                                str(out), str(edit)], timeout=120, check=True)
                if inspect(out / edit.name) != retained:
                    raise ValueError(f'Unexpected live Impress partition in round {i}')
            previous = saved
    print('Verified all three splits and Impress resaves.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--soffice', help='Also resave each retained edit in a fresh LibreOffice profile.')
    verify(parser.parse_args().soffice)
