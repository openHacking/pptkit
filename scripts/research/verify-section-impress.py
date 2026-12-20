"""Check section partitions and optionally replay three isolated Impress saves."""
import argparse
import hashlib
import json
import runpy
import subprocess
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
FIXTURES = HERE.parents[1] / 'tests/fixtures'
ROOT = FIXTURES / 'section-impress'
SEED = FIXTURES / 'authored-native-sections-powerpoint.pptx'
inspect = runpy.run_path(str(HERE / 'inspect-authored-sections.py'))['inspect']


def verify(soffice=None):
    control = inspect(SEED)
    if [s['slides'] for s in control] != [[256], [], [257]]:
        raise ValueError('Unexpected control partition')
    expected = {'control': control}
    for index, name in enumerate(['first', 'middle', 'last']):
        expected[name] = [dict(section, slides=[256, 257] if i == index else []) for i, section in enumerate(control)]
        expected[f'merge{index}'] = [expected[name][index]]
    hashes = json.loads((ROOT / 'sha256.json').read_text())
    inputs = {}
    for name, sections in expected.items():
        for i in range(4):
            key = f'{name}-{i}.pptx'
            path = SEED if key == 'control-0.pptx' else ROOT / key
            if hashlib.sha256(path.read_bytes()).hexdigest() != hashes.pop(key) or inspect(path) != sections:
                raise ValueError(f'Unexpected package or partition in {path}')
            with zipfile.ZipFile(path) as archive:
                if len(archive.namelist()) != len(set(archive.namelist())):
                    raise ValueError(f'Duplicate ZIP entry in {path}')
            if i == 0:
                inputs[name] = path
    if hashes:
        raise ValueError('Unexpected evidence files')
    if soffice:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            for i in range(1, 4):
                out = root / str(i)
                out.mkdir()
                subprocess.run([soffice, f'-env:UserInstallation={(root / f"profile-{i}").as_uri()}',
                                '--headless', '--convert-to', 'pptx:Impress Office Open XML',
                                '--outdir', str(out), *map(str, inputs.values())], check=True, timeout=120)
                inputs = {key: out / path.name for key, path in inputs.items()}
                for name, path in inputs.items():
                    if inspect(path) != expected[name]:
                        raise ValueError(f'Unexpected partition after round {i} of {name}')
    print('Verified seven section partitions over three Impress resaves each.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--soffice', help='Also repeat conversions with a local LibreOffice executable.')
    verify(parser.parse_args().soffice)
