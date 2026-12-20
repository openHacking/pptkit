import assert from 'node:assert/strict';
import test from 'node:test';
import { importPptx, inspectPptx } from '../dist/index.js';
import { readGeneratedZip } from '../../../tests/support/read-generated-zip.mjs';
import { mixedSectionBytes, section, SECTION_IDS, withSections } from './sections-fixture.mjs';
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
