import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { chromium } from '@playwright/test';
import { importPptx } from '../packages/pptx-parser/dist/index.js';
import { importPptxFile, writePptxFile } from '../packages/pptx-parser/dist/node.js';
import { encodeStructure, structureFixture } from '../packages/pptx-parser/test/structure-fixture.mjs';
import { readGeneratedZip } from '../tests/support/read-generated-zip.mjs';
import { withSections } from '../packages/pptx-parser/test/sections-fixture.mjs';

const options = { projection: 'content', sectionProjection: 'collection-v2', sectionNameSaveProfile: 'attribute-v1' };
const save = async (open, bytes, rounds, options) => {
  const result = [];
  for (const [index, name] of rounds.entries()) {
    const session = await open(new Uint8Array(bytes), options);
    try {
      session.document.setSections(session.document.sections.map((section, index) => index === 1 ? { ...section, name } : section));
      if (options.sectionSaveProfile) {
        const ids = session.document.slides.map(s => s.id);
        const groups = [[[], ids, []], [[ids[0]], [ids[1]], []], [[ids[0]], [], [ids[1]]]][index];
        session.document.setSections(session.document.sections.map((s, i) => ({ ...s, slideIds: groups[i] })));
      }
      if (options.firstSlideNumberSaveProfile) session.document.setFirstSlideNumber([0, 9999, undefined][index]);
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error(JSON.stringify(prepared.report));
      bytes = Array.from((await session.save(prepared.plan)).bytes);
      result.push({ bytes, changes: prepared.plan.report.changes, labels: session.document.slides.map(s => s.section ?? null) });
    } finally { session.dispose(); }
  }
  return result;
};

async function sectionPage(t) {
  const browser = await chromium.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  const modules = Object.fromEntries(await Promise.all(['core', 'pptx-parser'].flatMap(name => ['index.js', 'global.js'].map(async entry => {
    const url = `/${name}/${entry}`;
    return [url, await readFile(`packages/${name}/dist/browser/${entry}`, 'utf8')];
  }))));
  await page.route('https://section.test/**', async route => {
    const pathname = new URL(route.request().url()).pathname;
    if (pathname === '/') return route.fulfill({ contentType: 'text/html', body: '<!doctype html>' });
    if (!Object.hasOwn(modules, pathname)) return route.abort();
    return route.fulfill({ contentType: 'text/javascript', body: modules[pathname] });
  });
  await page.goto('https://section.test/');
  for (const name of ['core', 'pptx-parser']) await page.addScriptTag({ content: modules[`/${name}/global.js`] });
  return page;
}

test('Node, browser ESM and browser global agree across three section name edits and reopens', async t => {
  const page = await sectionPage(t);
  const runner = await page.evaluateHandle(factory => (0, eval)(factory), `(${save})`);
  const mixed = { ...options, sectionNameSaveProfile: 'mixed-v2', firstSlideNumberSaveProfile: 'attribute-v2' };
  const boundaries = { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'boundaries-v1', firstSlideNumberSaveProfile: 'attribute-v2' };
  for (const strict of [false, true]) for (const profile of [options, mixed, boundaries]) {
    const args = { bytes: Array.from(encodeStructure(withSections(structureFixture(strict)))), rounds: ['', undefined, '同名 <&🙂'], options: profile };
    const expected = await save(importPptx, args.bytes, args.rounds, args.options);
    if (profile === boundaries) assert.deepEqual(expected.map(r => r.changes.filter(c => c.sectionMembership).length), [3, 2, 2]);
    for (const global of [false, true]) {
      const actual = await page.evaluate(async ({ args, global, runner }) => {
        const open = global ? PPTKit.importPptx : (await import('/pptx-parser/index.js')).importPptx;
        return await runner(open, args.bytes, args.rounds, args.options);
      }, { args, global, runner });
      assert.deepEqual(actual, expected);
    }
  }
});

test('file adapter captures and publishes a prepared source section edit', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'pptkit-section-name-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = join(directory, 'source.pptx'), target = join(directory, 'target.pptx');
  const bytes = encodeStructure(withSections(structureFixture()));
  await writeFile(source, bytes);
  const { session } = await importPptxFile(source, options);
  t.after(() => session.dispose());
  session.document.setSections(session.document.sections.map((section, index) => index ? section : { ...section, name: 'Published' }));
  const prepared = await session.prepareSave({ mode: 'edit' });
  assert.equal(prepared.status, 'ready');
  await writePptxFile(session, prepared.plan, target, { mode: 'create' });
  const reopened = await importPptx(await readFile(target), options);
  t.after(() => reopened.dispose());
  assert.equal(reopened.document.sections[0].name, 'Published');
  assert.deepEqual(await readFile(source), bytes);
});

test('three native PowerPoint save and reopen rounds keep the section identity and attribute changes', async () => {
  const seed = 'tests/fixtures/authored-native-sections-powerpoint.pptx';
  const paths = [seed];
  for (let i = 1; i <= 3; i++) for (const stage of ['edit', 'office']) paths.push(`tests/fixtures/section-name-save/${stage}-${i}.pptx`);
  const bytes = await Promise.all(paths.map(path => readFile(path)));
  assert.deepEqual(bytes.map(value => createHash('sha256').update(value).digest('hex')), [
    'c9917f74ae175e53bb383442b56536b36d46400d58dd557bba305881cc819189',
    '73efee76ada106e7ae1044c2e7d6082cb3dddb0fad5fcd8fcfbdfa3700621682',
    'a6785dba0ee155cedcf735a6daab6fa30d95234b9218a8051d4b2faf6460d0a4',
    '81bd6479cff694c22dc28119ae79a7eebd5a7e1148776b6ece9782616e7f6b4e',
    '66cc9f509d4f9b868120df7948735d155e27872a7394751bc99f7bd3b548d771',
    '46e9bda6ed7807408b5e020c2c0c89b812f4ffe2460f58f9cdf5255a51cf0099',
    'b3015b0995bfc25749883f5c989b8cb0866fa937ba38519ea1059e512a47efcf',
  ]);
  const script = fileURLToPath(new URL('./research/inspect-authored-sections.py', import.meta.url));
  const inspected = JSON.parse(execFileSync('python3', [script, ...paths], { encoding: 'utf8' }));
  const parts = bytes.map(readGeneratedZip), main = 'ppt/presentation.xml';
  const different = (left, right) => [...new Set([...left.keys(), ...right.keys()])].filter(key => !left.get(key)?.equals(right.get(key) ?? Buffer.alloc(0)) || !right.has(key)).sort();
  const originals = ['Introduction', 'Empty', 'Conclusion'];
  const renamed = ['PPTKit α & one', 'PPTKit 中文 two', 'PPTKit β three'];
  const ids = ['{FAB7F38F-4347-8A71-BA1E-92B419C6FFB6}', '{904FEFB3-D01C-82AE-B51E-1AEA66183C25}', '{C2F00318-F053-800A-9AE1-DFF72F376939}'];
  for (let round = 0; round < 3; round++) {
    const base = round * 2, edit = base + 1, native = base + 2;
    const oldLiteral = `<p14:section name="${originals[round]}" id="${ids[round]}"`;
    const newLiteral = `<p14:section name="${renamed[round].replaceAll('&', '&amp;')}" id="${ids[round]}"`;
    assert.ok(parts[base].get(main).includes(oldLiteral));
    assert.equal(parts[edit].get(main).toString(), parts[base].get(main).toString().replace(oldLiteral, newLiteral));
    assert.deepEqual(different(parts[base], parts[edit]), [main]);
    assert.deepEqual(different(parts[edit], parts[native]), round ? ['docProps/core.xml'] : ['docProps/app.xml', 'docProps/core.xml']);
    const expected = ids.map((id, index) => ({ id, name: index <= round ? renamed[index] : originals[index], slides: [[256], [], [257]][index] }));
    assert.deepEqual(inspected[edit], expected);
    assert.deepEqual(inspected[native], expected);
    const session = await importPptx(bytes[base], options);
    try {
      session.document.setSections(session.document.sections.map((section, index) => index === round ? { ...section, name: renamed[round] } : section));
      const plan = await session.prepareSave({ mode: 'edit' });
      assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
      const generated = readGeneratedZip((await session.save(plan.plan)).bytes);
      assert.deepEqual(different(parts[edit], generated), []);
    } finally { session.dispose(); }
  }
});

test('PowerPoint section name edge cases retain identities and distinguish repair from clean opens', async () => {
  const root = 'tests/fixtures/section-name-edges';
  const hashes = JSON.parse(await readFile(join(root, 'sha256.json'), 'utf8'));
  const script = fileURLToPath(new URL('./research/inspect-authored-sections.py', import.meta.url));
  const seed = await readFile('tests/fixtures/authored-native-sections-powerpoint.pptx');
  const ids = ['{FAB7F38F-4347-8A71-BA1E-92B419C6FFB6}', '{904FEFB3-D01C-82AE-B51E-1AEA66183C25}', '{C2F00318-F053-800A-9AE1-DFF72F376939}'];
  const localized = ['无标题节', '无标题节', 'Conclusion'];
  for (const [kind, initial] of Object.entries({
    duplicate: Array(3).fill('同名 & Test'), empty: ['', '', 'Conclusion'],
    absent: [null, null, 'Conclusion'], fresh: ['', '', 'Conclusion'],
  })) {
    const names = [0, 1, 2, 3].map(i => `${kind}-${i}.pptx`);
    const files = names.map(name => join(root, name));
    const inspected = JSON.parse(execFileSync('python3', [script, ...files], { encoding: 'utf8' }));
    const bytes = await Promise.all(files.map(path => readFile(path)));
    for (const [index, input] of bytes.entries()) {
      assert.equal(createHash('sha256').update(input).digest('hex'), hashes[names[index]]);
      const expected = index === 0 || kind === 'duplicate' ? initial : localized;
      assert.deepEqual(inspected[index], ids.map((id, i) => ({ id, name: expected[i], slides: [[256], [], [257]][i] })));
      const session = await importPptx(input, options);
      try {
        assert.deepEqual(session.document.sections.map(s => s.name ?? null), expected);
        const noop = await session.prepareSave({ mode: 'no-op' });
        assert.equal(noop.status, 'ready');
        assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), input);
      } finally { session.dispose(); }
      if (index === 0 || (kind === 'fresh' && index === 1)) continue;
      const before = readGeneratedZip(bytes[index - 1]), after = readGeneratedZip(input);
      assert.deepEqual([...before.keys()].sort(), [...after.keys()].sort());
      const main = 'ppt/presentation.xml';
      for (const [part, payload] of before) {
        if (part === 'docProps/core.xml') continue;
        if (part === main && index === 1 && kind !== 'duplicate') {
          const old = kind === 'absent' ? '<p14:section  id=' : '<p14:section name="" id=';
          assert.equal(after.get(main).toString(), payload.toString().replaceAll(old, '<p14:section name="无标题节" id='));
        } else assert.deepEqual(after.get(part), payload, part);
      }
    }
    if (kind === 'fresh') {
      const { createPresentation } = await import('../packages/core/dist/index.js');
      const { generatePptx } = await import('../packages/pptx-exporter/dist/index.js');
      const { createFixture } = await import('../tests/fixtures/presentations.mjs');
      const deck = createFixture('text', createPresentation), [a, b] = deck.slides;
      deck.setSections([{ id: 'intro', slideIds: [a.id] }, { id: 'empty', name: '', slideIds: [] }, { id: 'end', name: 'Conclusion', slideIds: [b.id] }]);
      const result = await generatePptx(deck);
      assert.deepEqual(result.warnings.map(w => w.code), ['section-name-materialized', 'section-name-empty']);
      assert.deepEqual(Buffer.from(result.bytes), bytes[0]);
    } else {
      const session = await importPptx(seed, options);
      try {
        session.document.setSections(session.document.sections.map(({ id, slideIds }, i) => ({ id, slideIds, name: initial[i] ?? undefined })));
        const edit = await session.prepareSave({ mode: 'edit' });
        assert.equal(edit.status, 'ready');
        assert.deepEqual(edit.plan.report.diagnostics.map(d => [d.code, d.source.sourceObjectId]),
          kind === 'duplicate' ? [] : ids.slice(0, 2).map(id => [`save-section-name-${kind}`, id]));
        assert.deepEqual(readGeneratedZip((await session.save(edit.plan)).bytes), readGeneratedZip(bytes[0]));
      } finally { session.dispose(); }
    }
  }
});

test('legacy section repair matches CLI output, browser rebuilds and three native reopens', async t => {
  const paths = ['legacy', 'repaired', 'office-1', 'office-2', 'office-3'].map(name => `tests/fixtures/legacy-section-rebuild/${name}.pptx`);
  const bytes = await Promise.all(paths.map(path => readFile(path)));
  assert.deepEqual(bytes.map(input => createHash('sha256').update(input).digest('hex')), [
    '68b44c32e12d1619604ec1f5aa556ad3a79e61d9a7743c922ebc72a6cd2323be',
    '38745c3b1ec684e9ab029193666b9b0810a3176b8e1325f17c327f098c71b215',
    '21115c6f35efd664683b62a1ce2911e42cd22890cbe0eac6cdbd6bf70333a8c6',
    'f3ab89cd1bb12caa3963e99af1ebd5ce80113e6e7711da3df89fa4ccdef6e452',
    'f3a50e47fae20dbc92282bff1a082e81f0a4cbc5007eec94b10391273c8b57af',
  ]);
  const script = fileURLToPath(new URL('./research/inspect-authored-sections.py', import.meta.url));
  const inspected = JSON.parse(execFileSync('python3', [script, ...paths], { encoding: 'utf8' }));
  const ids = ['{11111111-2222-4333-8444-555555555551}', '{11111111-2222-4333-8444-555555555552}', '{11111111-2222-4333-8444-555555555553}'];
  for (const [i, input] of bytes.entries()) {
    const name = i === 0 ? null : i === 1 ? '' : '无标题节';
    assert.deepEqual(inspected[i], ids.map((id, j) => ({ id, name: j === 2 ? 'Repeated' : name, slides: [[256], [], [257, 258]][j] })));
    const session = await importPptx(input, { projection: 'content', sectionProjection: 'collection-v2' });
    try {
      assert.deepEqual(session.document.sections.map(s => s.name ?? null), [name, name, 'Repeated']);
      const noop = await session.prepareSave({ mode: 'no-op' });
      assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), input);
    } finally { session.dispose(); }
  }
  const page = await sectionPage(t);
  for (const global of [false, true]) {
    const result = await page.evaluate(async ({ global, input }) => {
      const api = global ? PPTKit : await import('/pptx-parser/index.js');
      const session = await api.importPptx(new Uint8Array(input), { projection: 'content', sectionProjection: 'collection-v2' });
      try {
        const prepared = await session.prepareSave({ mode: 'rebuild' });
        if (prepared.status !== 'ready') throw Error(JSON.stringify(prepared.report.diagnostics.at(-1)));
        const losses = prepared.plan.report.losses;
        const saved = await session.save(prepared.plan, { acceptLossIds: losses.map(l => l.id) });
        return { bytes: Array.from(saved.bytes), guids: losses.filter(l => l.feature === 'rebuild.section-name-materialized').map(l => l.source.sourceObjectId) };
      } finally { session.dispose(); }
    }, { global, input: Array.from(bytes[0]) });
    assert.deepEqual(result.guids, ids.slice(0, 2));
    assert.deepEqual(Buffer.from(result.bytes), bytes[1]);
  }
});

async function replayMixed(open, { bytes, index, name, number, title, text, hidden }) {
  const session = await open(new Uint8Array(bytes), {
    projection: 'content', sectionProjection: 'collection-v2', sectionNameSaveProfile: 'mixed-v2',
    firstSlideNumberSaveProfile: 'attribute-v2', metadataSaveProfile: 'core-strings-v1',
    slideVisibilitySaveProfile: 'attribute-v1', editSaveProfile: 'text-runs-v3',
  });
  try {
    const doc = session.document, slide = doc.slides[0], element = structuredClone(slide.elements[0]);
    doc.setSections(doc.sections.map((entry, i) => i === index ? { ...entry, name } : entry));
    doc.setFirstSlideNumber(number);
    doc.setMetadata({ ...doc.metadata, title });
    doc.slides[1].setHidden(hidden);
    element.content[0].runs[0].text = text;
    slide.replaceElement(element.id, element);
    const prepared = await session.prepareSave({ mode: 'edit' });
    if (prepared.status !== 'ready') throw new Error(JSON.stringify(prepared.report));
    return Array.from((await session.save(prepared.plan)).bytes);
  } finally { session.dispose(); }
}

test('mixed section edits survive three PowerPoint rewrites with CLI, Node and browser parity', async t => {
  const paths = ['tests/fixtures/authored-native-sections-powerpoint.pptx'];
  for (const n of [1, 2, 3]) for (const stage of ['edit', 'office']) paths.push(`tests/fixtures/section-mixed-save/${stage}-${n}.pptx`);
  const bytes = await Promise.all(paths.map(path => readFile(path)));
  assert.deepEqual(bytes.map(input => createHash('sha256').update(input).digest('hex')), [
    'c9917f74ae175e53bb383442b56536b36d46400d58dd557bba305881cc819189',
    'dd06e205b663bb4dc72f3f4e672cd1712a083a6517179d15503577f334ea2ea4',
    '457a541d0c9efe59533a31885c13d53f0266c7016c3501177eb3a63f120d3e24',
    '64e9c3466ddb2b079a254b2eafc78ad8246db0dee45cc5b85524e0575ad3ad19',
    '096ef1ca517b5238f97b42e9c321eb5f29b5d8f510a3f57174073c756d567de4',
    'bd0e18888d7b7c8d7fd8cd528be06dd77bf6a6dbb67f12359c6d43efa545c2cd',
    '14078193accd44bafa2abcdbb9c3658abdfa7e68812bc61eb9a4d6b769529e61',
  ]);
  const script = fileURLToPath(new URL('./research/inspect-authored-sections.py', import.meta.url));
  const inspected = JSON.parse(execFileSync('python3', [script, '--mixed', ...paths], { encoding: 'utf8' }));
  const page = await sectionPage(t);
  const runner = await page.evaluateHandle(factory => (0, eval)(factory), `(${replayMixed})`);
  const sections = structuredClone(inspected[0].sections);
  assert.deepEqual(sections.map(s => s.slides), [[256], [], [257]]);
  for (const index of [0, 1, 2]) {
    const base = 2 * index, edit = base + 1, office = base + 2;
    const args = { bytes: Array.from(bytes[base]), index, name: ['Start & α', '空节', 'Final β'][index],
      number: [0, 17, undefined][index], title: `Mixed ${index + 1}`, text: `Round ${index + 1} & `, hidden: index === 1 };
    sections[index].name = args.name;
    const expected = { sections, title: args.title, number: args.number === undefined ? null : String(args.number), text: args.text };
    assert.deepEqual(inspected[edit], { ...expected, show: args.hidden ? '0' : '1' });
    assert.deepEqual(inspected[office], { ...expected, show: args.hidden ? '0' : null });
    const reopened = await importPptx(bytes[office], { projection: 'content', sectionProjection: 'collection-v2' });
    try {
      const doc = reopened.document;
      assert.deepEqual(doc.sections.map(s => s.name), sections.map(s => s.name));
      assert.equal(doc.firstSlideNumber, args.number);
      assert.equal(doc.metadata.title, args.title);
      assert.equal(doc.slides[0].elements[0].content[0].runs[0].text, args.text);
      assert.equal(doc.slides[1].hidden, args.hidden);
      const noop = await reopened.prepareSave({ mode: 'no-op' });
      assert.equal(noop.status, 'ready');
      assert.deepEqual(Buffer.from((await reopened.save(noop.plan)).bytes), bytes[office]);
    } finally { reopened.dispose(); }
    const before = readGeneratedZip(bytes[base]), after = readGeneratedZip(bytes[edit]);
    assert.deepEqual([...before.keys()], [...after.keys()]);
    assert.deepEqual([...before.keys()].filter(key => !before.get(key).equals(after.get(key))).sort(),
      ['docProps/core.xml', 'ppt/presentation.xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml']);
    assert.deepEqual(Buffer.from(await replayMixed(importPptx, args)), bytes[edit]);
    for (const global of [false, true]) {
      const result = await page.evaluate(async ({ runner, args, global }) =>
        runner(global ? PPTKit.importPptx : (await import('/pptx-parser/index.js')).importPptx, args), { runner, args, global });
      assert.deepEqual(Buffer.from(result), bytes[edit]);
    }
  }
});

test('boundaries in a PowerPoint-authored package retain native GUIDs and all other parts over three moves', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'pptkit-boundaries-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const paths = ['tests/fixtures/authored-native-sections-powerpoint.pptx'];
  const groups = [[[], [256, 257], []], [[], [256], [257]], [[256], [], [257]]];
  for (const [i, members] of groups.entries()) {
    const config = { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'boundaries-v1' };
    const opening = importPptxFile(paths.at(-1), config);
    delete config.sectionSaveProfile;
    const { session } = await opening;
    try {
      const doc = session.document;
      doc.setSections(doc.sections.map((s, j) => ({ ...s, slideIds: members[j].map(id => 'source-slide-' + id) })));
      const prepared = await session.prepareSave({ mode: 'edit' });
      assert.equal(prepared.status, 'ready', JSON.stringify(prepared.report));
      const target = join(directory, i + '.pptx');
      await writePptxFile(session, prepared.plan, target, { mode: 'create' });
      paths.push(target);
    } finally { session.dispose(); }
  }
  execFileSync('python3', ['-c', `
import json, sys, zipfile, xml.etree.ElementTree as ET
def read(path):
    with zipfile.ZipFile(path) as z:
        assert len(z.namelist()) == len(set(z.namelist())) and z.testzip() is None
        parts = {p: z.read(p) for p in z.namelist()}
    root = ET.fromstring(parts.pop('ppt/presentation.xml'))
    ns = '{http://schemas.microsoft.com/office/powerpoint/2010/main}'
    sections = root.find('.//' + ns + 'sectionLst')
    ids = [[int(ref.attrib['id']) for ref in section.find(ns + 'sldIdLst')] for section in sections]
    for section in sections:
        section.find(ns + 'sldIdLst')[:] = []
    return parts, ET.tostring(root), ids
base, xml, original = read(sys.argv[2])
assert original == [[256], [], [257]]
for path, expected in zip(sys.argv[3:], json.loads(sys.argv[1]), strict=True):
    parts, presentation, members = read(path)
    assert parts == base and presentation == xml and members == expected
`, JSON.stringify(groups), ...paths]);
});

test('native section boundary and merge samples agree across Node, Chromium and seven Impress branches', async t => {
  execFileSync('python3', ['scripts/research/verify-section-impress.py']);
  const bytes = await readFile('tests/fixtures/authored-native-sections-powerpoint.pptx');
  const reproduce = async (open, input) => {
    const results = [];
    for (const merge of [false, true]) for (const keep of [0, 1, 2]) {
      const session = await open(new Uint8Array(input), { projection: 'content', sectionProjection: 'collection-v2',
        sectionSaveProfile: merge ? 'merge-v2' : 'boundaries-v1' });
      try {
        const doc = session.document;
        const sections = doc.sections.map((s, i) => ({ ...s, slideIds: i === keep ? doc.slides.map(slide => slide.id) : [] }));
        doc.setSections(merge ? [sections[keep]] : sections);
        const plan = await session.prepareSave({ mode: 'edit' });
        if (plan.status !== 'ready') throw new Error(JSON.stringify(plan.report));
        results.push({ bytes: [...(await session.save(plan.plan)).bytes], changes: plan.plan.report.changes });
      } finally { session.dispose(); }
    }
    return results;
  };
  const expected = await reproduce(importPptx, bytes);
  const page = await sectionPage(t);
  const runner = await page.evaluateHandle(factory => (0, eval)(factory), `(${reproduce})`);
  for (const global of [false, true]) {
    const actual = await page.evaluate(async ({ runner, input, global }) => {
      const open = global ? PPTKit.importPptx : (await import('/pptx-parser/index.js')).importPptx;
      return runner(open, input);
    }, { runner, input: [...bytes], global });
    assert.deepEqual(actual, expected);
  }
  const root = 'tests/fixtures/section-impress';
  for (const [i, name] of ['first', 'middle', 'last', 'merge0', 'merge1', 'merge2', 'control'].entries()) {
    if (name !== 'control') assert.deepEqual(Buffer.from(expected[i].bytes), await readFile(`${root}/${name}-0.pptx`));
    for (const n of [1, 2, 3]) {
      const saved = await readFile(`${root}/${name}-${n}.pptx`);
      const session = await importPptx(saved, { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'merge-v2' });
      try {
        const sections = session.document.sections;
        assert.equal(sections.length, name.startsWith('merge') ? 1 : 3);
        assert.deepEqual(sections.map(s => s.slideIds.length), name === 'control' ? [1, 0, 1] : sections.map((_, j) => sections.length === 1 || j === i ? 2 : 0));
        const plan = await session.prepareSave({ mode: 'no-op' });
        assert.deepEqual(Buffer.from((await session.save(plan.plan)).bytes), saved);
      } finally { session.dispose(); }
    }
  }
});

test('section splits reproduce three interleaved Impress rounds across Node, browser ESM and global builds', async t => {
  execFileSync('python3', ['scripts/research/verify-section-splits.py']);
  const dir = 'tests/fixtures/section-splits';
  const paths = ['tests/fixtures/section-impress/merge1-0.pptx'];
  const hashes = JSON.parse(await readFile(join(dir, 'sha256.json')));
  for (let i = 1; i <= 3; i++) for (const stage of ['edit', 'office']) {
    const name = `${stage}-${i}.pptx`, path = join(dir, name);
    assert.equal(createHash('sha256').update(await readFile(path)).digest('hex'), hashes[name]);
    paths.push(path);
  }
  const inspected = JSON.parse(execFileSync('python3', ['scripts/research/inspect-authored-sections.py', ...paths], { encoding: 'utf8' }));
  const inputs = await Promise.all(paths.map(p => readFile(p)));
  const replay = async (open, input, round) => {
    const session = await open(new Uint8Array(input), { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'split-v3' });
    try {
      const doc = session.document, [first, second, , last] = doc.sections;
      const [a, b] = doc.slides;
      if (round === 1) doc.setSections([{ ...first, slideIds: [a.id] }, { id: 'closing', name: 'R&D 中文', slideIds: [b.id] }]);
      if (round === 2) doc.setSections([{ id: 'intro', name: 'Opening', slideIds: [] }, first, { id: 'gap', name: 'R&D 中文', slideIds: [] }, second]);
      if (round === 3) doc.setSections([first, { id: 'middle', name: 'Middle', slideIds: [a.id] }, last]);
      const plan = await session.prepareSave({ mode: 'edit' });
      if (plan.status !== 'ready') throw Error(JSON.stringify(plan.report));
      return { bytes: [...(await session.save(plan.plan)).bytes], changes: plan.plan.report.changes };
    } finally { session.dispose(); }
  };
  const page = await sectionPage(t);
  const runner = await page.evaluateHandle(factory => (0, eval)(factory), `(${replay})`);
  const expected = [
    [['Empty', [256]], ['R&D 中文', [257]]],
    [['Opening', []], ['Empty', [256]], ['R&D 中文', []], ['R&D 中文', [257]]],
    [['Opening', []], ['Middle', [256]], ['R&D 中文', [257]]],
  ];
  for (let round = 1; round <= 3; round++) {
    const n = round * 2, input = [...inputs[n - 2]];
    const node = await replay(importPptx, input, round);
    assert.deepEqual(Buffer.from(node.bytes), inputs[n - 1]);
    for (const global of [false, true]) {
      const actual = await page.evaluate(async ({ runner, input, round, global }) => {
        const open = global ? PPTKit.importPptx : (await import('/pptx-parser/index.js')).importPptx;
        return runner(open, input, round);
      }, { runner, input, round, global });
      assert.deepEqual(actual, node);
    }
    assert.deepEqual(inspected[n], inspected[n - 1]);
    assert.deepEqual(inspected[n].map(s => [s.name, s.slides]), expected[round - 1]);
    for (const { sectionAddition: added } of node.changes) if (added) assert.equal(inspected[n][added.index].id, added.guid);
    const reopened = await importPptx(inputs[n], { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'split-v3' });
    try {
      assert.deepEqual(reopened.report.sectionSources.map(s => s.source.sourceObjectId), inspected[n].map(s => s.id));
      const noop = await reopened.prepareSave({ mode: 'no-op' });
      assert.deepEqual(Buffer.from((await reopened.save(noop.plan)).bytes), inputs[n]);
    } finally { reopened.dispose(); }
  }
});
