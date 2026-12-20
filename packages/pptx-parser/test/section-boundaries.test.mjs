import assert from 'node:assert/strict';
import test from 'node:test';
import { importPptx, inspectPptx } from '../dist/index.js';
import { readGeneratedZip } from '../../../tests/support/read-generated-zip.mjs';
import { mixedSectionBytes, section, SECTION_IDS, withSections } from './sections-fixture.mjs';
import { pack } from './opc-fixture.mjs';
import { encodeStructure, structureFixture } from './structure-fixture.mjs';

const options = { projection: 'content', sectionProjection: 'collection-v2', sectionSaveProfile: 'boundaries-v1' };
const part = 'deck/main.data';
const ids = ['source-slide-300', 'source-slide-256'];
const extension = '<s:extLst><t:ext xmlns:t="http://schemas.openxmlformats.org/presentationml/2006/main" uri="urn:test"><q:data xmlns:q="urn:q"/></t:ext></s:extLst>';
const body = groups => groups.map((group, i) =>
  section(group, `id="${SECTION_IDS[i]}" name="Same"`, i === 0 ? extension : '')).join('')
  .replace('id="300"', "id='300'").replace('id="256"/>', 'id="256"></s:sldId>');
const fixture = (strict, groups = [[300], [], [256]]) => withSections(structureFixture(strict), body(groups));
const assign = (doc, groups) => doc.setSections(doc.sections.map((s, i) => ({ ...s, slideIds: groups[i] })));

for (const strict of [false, true]) test(`move exact section references across empty and repeated sections, strict=${strict}`, async () => {
  const f = fixture(strict);
  f.parts[part] = f.parts[part].replace('<s:sldIdLst></s:sldIdLst>', '<s:sldIdLst />');
  let bytes = encodeStructure(f), before = [[ids[0]], [], [ids[1]]];
  for (const groups of [[[], ids, []], [ids, [], []], [[ids[0]], [], [ids[1]]]]) {
    const session = await importPptx(bytes, options);
    try {
      assert.equal(session.report.findings.filter(f => f.feature === 'section.native-membership' && f.tier === 'editable').length, 3);
      assert.deepEqual(session.document.sections.map(s => s.slideIds), before);
      assign(session.document, groups);
      const plan = await session.prepareSave({ mode: 'edit' });
      assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
      const changes = plan.plan.report.changes;
      assert.deepEqual(changes.map(c => [c.source.sourceObjectId, c.documentPath, c.sectionMembership]),
        groups.flatMap((after, i) => after.join() === before[i].join() ? [] : [[SECTION_IDS[i], `/sections/${i}/slideIds`, { before: before[i], after }]]));
      const next = (await session.save(plan.plan)).bytes;
      const parts = readGeneratedZip(next);
      const expected = fixture(strict, groups.map(group => group.map(id => Number(id.split('-').at(-1))))).parts[part]
        .replace(/(<s:section [^>]+><s:sldIdLst)>(.*?)(<\/s:sldIdLst>)/g, (match, open, inner, close) =>
          open.includes(SECTION_IDS[1]) ? open + ' >' + inner + close : match);
      assert.equal(parts.get(part).toString(), expected);
      for (const [name, data] of readGeneratedZip(bytes)) if (name !== part) assert.deepEqual(parts.get(name), data);
      const inspected = await inspectPptx(next);
      assert.deepEqual(inspected.sectionList.sections.map(s => s.id), SECTION_IDS);
      assert.deepEqual(inspected.slides.map(s => s.id), [300, 256]);
      before = groups;
      bytes = next;
    } finally { session.dispose(); }
  }
});

test('boundary source eligibility excludes incomplete partitions, hidden markup, conflicting profiles and missing identities', async () => {
  const bytes = encodeStructure(fixture(false));
  for (const invalid of [{ sectionProjection: 'collection-v1' }, { sectionNameSaveProfile: 'mixed-v2' }, { projection: 'structure' }, { sectionSaveProfile: 'unknown' }])
    await assert.rejects(importPptx(bytes, { ...options, ...invalid }), TypeError);
  for (const f of [fixture(false, [[300], [], []]), fixture(false, [[256], [], [300]]),
    ...[xml => xml.replace(`id="${SECTION_IDS[1]}"`, ''), xml => xml.replace('<s:sldIdLst>', '<s:sldIdLst><!--opaque-->'),
      xml => xml.replace("id='300'", "xmlns:z='urn:extra' id='300'")].map(transform => {
      const input = fixture(false); input.parts[part] = transform(input.parts[part]); return input;
    })]) {
    const original = encodeStructure(f);
    const session = await importPptx(original, options);
    try {
      assert.ok(!session.report.findings.some(f => f.feature === 'section.native-membership' && f.tier === 'editable'));
      const noop = await session.prepareSave({ mode: 'no-op' });
      assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), Buffer.from(original));
      assign(session.document, [[], ids, []]);
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    } finally { session.dispose(); }
  }
});

test('boundary edits reject reordering, incomplete coverage, obsolete plans, and exhausted limits', async () => {
  const bytes = encodeStructure(fixture(false));
  const session = await importPptx(bytes, options);
  try {
    const doc = session.document;
    assign(doc, [[], ids, []]);
    const plan = await session.prepareSave({ mode: 'edit' });
    assert.equal(plan.status, 'ready');
    for (const groups of [[[ids[1]], [], [ids[0]]], [[], [], [ids[1]]], [[], [], []]]) {
      assign(doc, groups);
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
      await assert.rejects(session.save(plan.plan), e => e.code === 'save-snapshot-stale');
    }
    assign(doc, [[], ids, []]);
    doc.setSections(doc.sections.slice(1));
    assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
  } finally { session.dispose(); }
  for (const sessionLimits of [{ maxSaveChanges: 2 }, { maxSaveValidationWork: 100 }]) {
    const limited = await importPptx(bytes, { ...options, sessionLimits });
    try {
      assign(limited.document, [[], ids, []]);
      await assert.rejects(limited.prepareSave({ mode: 'edit' }), e => e.code === 'save-limit-exceeded');
    } finally { limited.dispose(); }
  }
});

for (const encoding of ['utf8', 'utf16le', 'utf16be']) test(`retain BOM, encoding and whitespace while expanding an empty list, ${encoding}`, async () => {
  const f = fixture(false);
  const encode = xml => {
    const data = Buffer.from('\uFEFF' + xml, encoding === 'utf8' ? 'utf8' : 'utf16le');
    return encoding === 'utf16be' ? data.swap16() : data;
  };
  const original = f.parts[part].replace('Same', '🚀研发').replace('<s:sldIdLst></s:sldIdLst>', '<s:sldIdLst/>');
  f.parts[part] = encode(original);
  const session = await importPptx(encodeStructure(f), options);
  try {
    assign(session.document, [[], [ids[0]], [ids[1]]]);
    const plan = await session.prepareSave({ mode: 'edit' });
    assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
    const output = readGeneratedZip((await session.save(plan.plan)).bytes);
    const member = "<s:sldId id='300'/>";
    assert.deepEqual(output.get(part), encode(original.replace(member, '').replace('<s:sldIdLst/>', '<s:sldIdLst>' + member + '</s:sldIdLst>')));
  } finally { session.dispose(); }
});

test('boundary changes compose with name, starting number, title, visibility and bound text', async () => {
  const config = { ...options, firstSlideNumberSaveProfile: 'attribute-v2', metadataSaveProfile: 'extended-descriptive-v19',
    slideVisibilitySaveProfile: 'attribute-v1', editSaveProfile: 'text-runs-v3' };
  for (const strict of [false, true]) {
    const session = await importPptx(mixedSectionBytes(strict), config);
    try {
      const doc = session.document, slide = doc.slides[0], element = structuredClone(slide.elements[0]);
      assign(doc, [[], ids, []]);
      doc.setSections(doc.sections.map((s, i) => i === 1 ? { ...s, name: 'R&D' } : s));
      doc.setFirstSlideNumber(42);
      doc.setMetadata({ ...doc.metadata, title: 'New title' });
      slide.setHidden(false);
      element.content[0].runs[0].text = 'Replaced';
      slide.replaceElement(element.id, element);
      const plan = await session.prepareSave({ mode: 'edit' });
      assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
      assert.equal(plan.plan.report.changes.length, 8);
      const reopened = await importPptx((await session.save(plan.plan)).bytes, config);
      try {
        const result = reopened.document;
        assert.deepEqual(result.sections, doc.sections);
        assert.deepEqual([result.metadata.title, result.firstSlideNumber, result.slides[0].hidden,
          result.slides[0].elements[0].content[0].runs[0].text], ['New title', 42, false, 'Replaced']);
      } finally { reopened.dispose(); }
      assign(doc, [[ids[1]], [], [ids[0]]]);
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    } finally { session.dispose(); }
  }
});

const merge = { ...options, sectionSaveProfile: 'merge-v2' };
for (const strict of [false, true]) test(`three source merges keep the surviving GUIDs, hidden slides and their order, strict=${strict}`, async () => {
  const guids = [...SECTION_IDS, '{F8BE7C52-3414-49C2-9832-75C35FBEA6E8}'];
  const make = (indices, groups) => withSections(structureFixture(strict), indices.map((index, i) =>
    section(groups[i], `id="${guids[index]}" name="Same"`, index === 2 ? extension : '')).join(''));
  let bytes = encodeStructure(make([0, 1, 2, 3], [[300], [], [], [256]]));
  for (const [keep, groups, removed] of [[[1, 2, 3], [[300], [], [256]], 0], [[1, 2], [[300], [256]], 3], [[2], [[300, 256]], 1]]) {
    const session = await importPptx(bytes, merge);
    try {
      const doc = session.document;
      const byGuid = new Map(session.report.sectionSources.map(({ source }, i) => [source.sourceObjectId, doc.sections[i]]));
      const targets = session.report.findings.filter(f => f.feature === 'section.native-removal' && f.tier === 'editable');
      assert.ok(targets.some(f => f.source.sourceObjectId === guids[removed]));
      assert.ok(!targets.some(f => f.source.sourceObjectId === guids[2]));
      doc.setSections(keep.map((index, i) => ({ ...byGuid.get(guids[index]), slideIds: groups[i].map(n => 'source-slide-' + n) })));
      const plan = await session.prepareSave({ mode: 'edit' });
      assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
      const deletion = plan.plan.report.changes.filter(c => c.sectionRemoval);
      assert.equal(deletion.length, 1);
      assert.equal(deletion[0].source.sourceObjectId, guids[removed]);
      assert.deepEqual(deletion[0].sectionRemoval, { name: 'Same', slideIds: byGuid.get(guids[removed]).slideIds });
      const next = (await session.save(plan.plan)).bytes;
      const before = readGeneratedZip(bytes), after = readGeneratedZip(next);
      assert.deepEqual([...after.keys()], [...before.keys()]);
      for (const [name, data] of before) assert.deepEqual(after.get(name), name === part ? Buffer.from(make(keep, groups).parts[part]) : data);
      bytes = next;
    } finally { session.dispose(); }
  }
  const reopened = await importPptx(bytes, merge);
  try {
    assert.deepEqual(reopened.report.sectionSources.map(s => s.source.sourceObjectId), [guids[2]]);
    assert.deepEqual(reopened.document.sections[0].slideIds, ids);
    const noop = await reopened.prepareSave({ mode: 'no-op' });
    assert.deepEqual((await reopened.save(noop.plan)).bytes, bytes);
  } finally { reopened.dispose(); }
});

test('merge refuses unknown markup, dangling section references, non-source identities and empty collections', async () => {
  for (const [transform, code] of [
    [f => { f.parts[part] = f.parts[part].replace('<s:sldIdLst>', '<!--private--><s:sldIdLst>'); }, 'save-section-removal-unsupported'],
    [f => { f.parts[part] = f.parts[part].replace('</s:section>', extension + '</s:section>'); }, 'save-section-removal-unsupported'],
    [f => { f.parts['deck/z.xml'] = f.parts['deck/z.xml'].replace('First', 'abc' + SECTION_IDS[0].slice(1, -1).toLowerCase().replaceAll('-', '')); }, 'save-section-reference-remaining'],
    [f => { f.parts[part] = f.parts[part].replace('</p:extLst>', `<p:ext uri="urn:unknown"><u:ref xmlns:u="urn:x">${SECTION_IDS[0].replace('-', '&#45;')}</u:ref></p:ext></p:extLst>`); }, 'save-section-reference-remaining'],
  ]) {
    const f = withSections(structureFixture());
    transform(f);
    const bytes = encodeStructure(f), session = await importPptx(bytes, merge);
    try {
      const doc = session.document, original = doc.sections;
      doc.setSections([{ ...original[2], slideIds: ids }]);
      const result = await session.prepareSave({ mode: 'edit' });
      assert.equal(result.status, 'blocked');
      assert.ok(result.report.diagnostics.some(d => d.code === code), JSON.stringify(result.report));
      doc.setSections(original);
      const noop = await session.prepareSave({ mode: 'no-op' });
      assert.deepEqual(Buffer.from((await session.save(noop.plan)).bytes), Buffer.from(bytes));
    } finally { session.dispose(); }
  }
  const bytes = encodeStructure(withSections(structureFixture()));
  for (const profile of [options, merge]) {
    const session = await importPptx(bytes, profile);
    try {
      const doc = session.document, [first, middle, last] = doc.sections;
      for (const invalid of [[], [first], [{ ...last, slideIds: ids }, { ...first, slideIds: [] }], [{ id: 'other', slideIds: ids }]]) {
        doc.setSections(invalid);
        assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
      }
      doc.setSections([first, last]);
      const removal = await session.prepareSave({ mode: 'edit' });
      assert.equal(removal.status, profile === merge ? 'ready' : 'blocked');
      if (removal.status === 'ready') {
        assert.deepEqual(removal.plan.report.changes.map(c => c.sectionRemoval), [{ name: middle.name, slideIds: [] }]);
        doc.setSections([first, middle, last]);
        await assert.rejects(session.save(removal.plan), e => e.code === 'save-snapshot-stale');
      }
    } finally { session.dispose(); }
  }
});

test('merge and rename rebind a shifted section, share budgets and retain UTF-16 list references', async () => {
  const f = withSections(structureFixture());
  const original = f.parts[part].replace('<s:sldIdLst></s:sldIdLst>', '<s:sldIdLst/>');
  f.parts[part] = Buffer.from('\uFEFF' + original, 'utf16le');
  const bytes = encodeStructure(f);
  for (const sessionLimits of [{ maxSaveChanges: 3 }, { maxSaveValidationWork: 100 }, {}]) {
    const session = await importPptx(bytes, { ...merge, sessionLimits });
    try {
      const doc = session.document;
      doc.setSections([{ ...doc.sections[1], name: '合并 & 😀', slideIds: ids }]);
      if (Object.keys(sessionLimits).length) {
        await assert.rejects(session.prepareSave({ mode: 'edit' }), e => e.code === 'save-limit-exceeded');
        continue;
      }
      const prepared = await session.prepareSave({ mode: 'edit' });
      assert.equal(prepared.status, 'ready', JSON.stringify(prepared.report));
      const output = (await session.save(prepared.plan)).bytes;
      const expected = withSections(structureFixture(), section([300, 256], `id="${SECTION_IDS[1]}" name="合并 &amp; 😀"`));
      assert.deepEqual(readGeneratedZip(output).get(part), Buffer.from('\uFEFF' + expected.parts[part], 'utf16le'));
    } finally { session.dispose(); }
  }
});

test('opaque binary parts prevent a section removal with unverifiable references', async () => {
  const f = withSections(structureFixture());
  const types = readGeneratedZip(encodeStructure(f)).get('[Content_Types].xml').toString()
    .replace('</Types>', '<Default Extension="bin" ContentType="application/octet-stream"/></Types>');
  const bytes = pack({ ...f.parts, 'deck/data.bin': Buffer.from([1, 2]) }, types);
  const session = await importPptx(bytes, merge);
  try {
    const [first, , last] = session.document.sections;
    session.document.setSections([first, last]);
    const plan = await session.prepareSave({ mode: 'edit' });
    assert.equal(plan.status, 'blocked');
    assert.ok(plan.report.diagnostics.some(d => d.code === 'save-section-reference-unknown'), JSON.stringify(plan.report));
  } finally { session.dispose(); }
});

const split = { ...options, sectionSaveProfile: 'split-v3' };
for (const strict of [false, true]) test(`insert sections at both ends and between original siblings without rewriting their extensions, strict=${strict}`, async () => {
  const f = fixture(strict), original = f.parts[part], input = encodeStructure(f);
  const session = await importPptx(input, split);
  try {
    assert.ok(session.report.findings.some(f => f.feature === 'section.native-addition' && f.tier === 'editable'));
    const doc = session.document, [a, b, c] = doc.sections;
    const name = '同名 😀 & <"\'>\r\n\t';
    doc.setSections([{ id: 'start', name, slideIds: [ids[0]] }, { ...a, slideIds: [] },
      { id: 'gap-a', name: 'Same', slideIds: [] }, { id: 'gap-b', name: 'Same', slideIds: [] },
      b, { ...c, slideIds: [], name: 'Finish' }, { id: 'end', name, slideIds: [ids[1]] }]);
    const prepared = await session.prepareSave({ mode: 'edit' });
    assert.equal(prepared.status, 'ready', JSON.stringify(prepared.report));
    const additions = prepared.plan.report.changes.flatMap(c => c.sectionAddition ?? []);
    assert.deepEqual(additions.map(a => a.index), [0, 2, 3, 6]);
    const bytes = (await session.save(prepared.plan)).bytes;
    const inspected = (await inspectPptx(bytes)).sectionList.sections;
    assert.deepEqual(inspected.map(s => s.id), [additions[0].guid, SECTION_IDS[0], additions[1].guid, additions[2].guid, SECTION_IDS[1], SECTION_IDS[2], additions[3].guid]);
    assert.deepEqual(inspected.map(s => s.name), doc.sections.map(s => s.name));
    const after = readGeneratedZip(bytes);
    const main = after.get(part).toString();
    assert.ok(main.includes(extension));
    assert.ok(main.includes("<s:sldId id='300'/>"));
    assert.ok(main.includes('<s:sldId id="256"></s:sldId>'));
    assert.equal(main.slice(0, main.indexOf('<s:sectionLst>')), original.slice(0, original.indexOf('<s:sectionLst>')));
    for (const [key, value] of readGeneratedZip(input)) if (key !== part) assert.deepEqual(after.get(key), value);
    const reopened = await importPptx(bytes, split);
    try {
      assert.deepEqual(reopened.document.sections.map(s => s.slideIds), doc.sections.map(s => s.slideIds));
      assert.ok(reopened.report.findings.some(f => f.feature === 'section.native-addition'));
    } finally { reopened.dispose(); }
    doc.setSections([a, b, c]);
    await assert.rejects(session.save(prepared.plan), e => e.code === 'save-snapshot-stale');
  } finally { session.dispose(); }
});

test('split sections require a safe partition, stable GUIDs and explicit authority', async () => {
  const added = { id: 'closing', name: 'New', slideIds: [] };
  const guid = '{DD1EA3E6-7628-8984-9C20-80C6C64ECD13}';
  for (const [profile, rewrite, expected] of [
    [merge, xml => xml, 'save-edit-unsupported'],
    [split, xml => xml.replace(SECTION_IDS[0], guid), 'save-edit-unsupported'],
    [split, xml => xml.replace('Opening', guid.toLowerCase()), 'save-section-guid-conflict'],
  ]) {
    const f = withSections(structureFixture());
    f.parts[part] = rewrite(f.parts[part]);
    const session = await importPptx(encodeStructure(f), profile);
    try {
      session.document.setSections([...session.document.sections, added]);
      const result = await session.prepareSave({ mode: 'edit' });
      assert.equal(result.status, 'blocked');
      assert.ok(result.report.diagnostics.some(d => d.code === expected), JSON.stringify(result.report));
    } finally { session.dispose(); }
  }
  const bytes = encodeStructure(withSections(structureFixture()));
  const session = await importPptx(bytes, split);
  try {
    const doc = session.document, [a, b, c] = doc.sections;
    for (const sections of [
      [a, b, c, { ...added, name: undefined }], [a, b, c, { ...added, name: '' }], [a, b, c, { ...added, name: '\u0000' }],
      [{ ...added, slideIds: ids }], [b, a, added, c], [added, b, c], [{ ...a, slideIds: [] }, b, c, { ...added, slideIds: [ids[0]] }],
    ]) {
      doc.setSections(sections);
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    }
  } finally { session.dispose(); }
  const limited = await importPptx(bytes, { ...split, sessionLimits: { maxSaveChanges: 1 } });
  try {
    limited.document.setSections([...limited.document.sections, added, { ...added, id: 'two' }]);
    await assert.rejects(limited.prepareSave({ mode: 'edit' }), e => e.code === 'save-limit-exceeded');
  } finally { limited.dispose(); }
});

test('new section wrappers bind a list-local namespace and retain UTF-16 byte order', async () => {
  const f = withSections(structureFixture());
  const ns = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  const xml = f.parts[part].replaceAll('<s:sldIdLst>', `<m:sldIdLst xmlns:m="${ns}">`).replaceAll('</s:sldIdLst>', '</m:sldIdLst>').replaceAll('<s:sldId ', '<m:sldId ');
  f.parts[part] = Buffer.from('\uFEFF' + xml, 'utf16le').swap16();
  const session = await importPptx(encodeStructure(f), split);
  try {
    const doc = session.document, [a, b, c] = doc.sections;
    doc.setSections([a, { id: 'new', name: '🍀', slideIds: c.slideIds }, b, { ...c, slideIds: [] }]);
    const prepared = await session.prepareSave({ mode: 'edit' });
    assert.equal(prepared.status, 'ready', JSON.stringify(prepared.report));
    const bytes = (await session.save(prepared.plan)).bytes;
    const main = readGeneratedZip(bytes).get(part).swap16().toString('utf16le');
    assert.ok(main.startsWith('\uFEFF'));
    assert.ok(main.includes(`<m:section xmlns:m="${ns}"`));
    assert.deepEqual((await inspectPptx(bytes)).sectionList.sections[1].slides.map(s => s.id), [256]);
  } finally { session.dispose(); }
});
