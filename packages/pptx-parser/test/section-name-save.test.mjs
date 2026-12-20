import assert from 'node:assert/strict';
import test from 'node:test';
import { importPptx, inspectPptx } from '../dist/index.js';
import { readGeneratedZip } from '../../../tests/support/read-generated-zip.mjs';
import { contentFixture } from './content-fixture.mjs';
import { mixedSectionBytes, section, SECTION_IDS, withSections } from './sections-fixture.mjs';
import { encodeStructure, structureFixture } from './structure-fixture.mjs';

const options = { projection: 'content', sectionProjection: 'collection-v2', sectionNameSaveProfile: 'attribute-v1' };
const rename = (document, names) => document.setSections(document.sections.map(({ id, slideIds }, index) => ({ id, slideIds, name: names[index] })));
const payload = 'deck/main.data';
const source = strict => withSections(structureFixture(strict),
  section([300], `id="${SECTION_IDS[0]}" name='Old &amp; Name'`, '<s:extLst><t:ext xmlns:t="http://schemas.openxmlformats.org/presentationml/2006/main" uri="urn:private"><x:a xmlns:x="urn:private">raw</x:a></t:ext></s:extLst>') +
  section([], `id="${SECTION_IDS[1]}"`) + section([256], `id="${SECTION_IDS[2]}" name=""`),
  '<p:ext uri="urn:other"><v:data xmlns:v="urn:private" name="ignored"/></p:ext>');

for (const strict of [false, true]) test(`section names retain every other payload and rebind over three rounds (strict=${strict})`, async () => {
  const fixture = source(strict);
  let xml = fixture.parts[payload], bytes = encodeStructure(fixture);
  let prior = ['Old & Name', undefined, ''];
  const same = '同名 & <"\'>\t\r\n🙂', escaped = '同名 &amp; &lt;&quot;&apos;&gt;&#x9;&#xD;&#xA;🙂';
  const identities = (await inspectPptx(bytes)).sectionList.sections.map(({ name, ...rest }) => rest);
  for (const [index, names] of [[same, same, undefined], [undefined, '', 'Restored'], ['', undefined, 'Restored']].entries()) {
    const session = await importPptx(bytes, options);
    try {
      assert.deepEqual(session.document.slides.map(s => s.section), [undefined, undefined]);
      assert.deepEqual(session.document.sections.map(s => s.name), prior);
      assert.equal(session.report.findings.filter(f => f.feature === 'section.native-name' && f.operation === 'edit-save' && f.tier === 'editable').length, 3);
      rename(session.document, names);
      const prepared = await session.prepareSave({ mode: 'edit' });
      assert.equal(prepared.status, 'ready', JSON.stringify(prepared.report));
      assert.deepEqual(prepared.plan.report.changes.map(c => [c.documentPath, c.source.sourceObjectId, c.sectionName]), names.flatMap((after, i) => prior[i] === after ? [] : [[`/sections/${i}/name`, SECTION_IDS[i], { ...(prior[i] === undefined ? {} : { before: prior[i] }), ...(after === undefined ? {} : { after }) }]]));
      const next = (await session.save(prepared.plan)).bytes;
      if (index === 0) xml = xml.replace('Old &amp; Name', escaped).replace(`${SECTION_IDS[1]}">`, `${SECTION_IDS[1]}" name="${escaped}">`).replace(`${SECTION_IDS[2]}" name=""`, `${SECTION_IDS[2]}" `);
      else if (index === 1) xml = xml.replace(`name='${escaped}'`, '').replace(`name="${escaped}"`, 'name=""').replace(`${SECTION_IDS[2]}" >`, `${SECTION_IDS[2]}"  name="Restored">`);
      else xml = xml.replace(`${SECTION_IDS[0]}" >`, `${SECTION_IDS[0]}"  name="">`).replace(`${SECTION_IDS[1]}" name=""`, `${SECTION_IDS[1]}" `);
      const previousParts = readGeneratedZip(bytes), newParts = readGeneratedZip(next);
      assert.deepEqual([...newParts.keys()], [...previousParts.keys()]);
      for (const [part, value] of previousParts) assert.deepEqual(newParts.get(part), part === payload ? Buffer.from(xml) : value, part);
      const inspected = (await inspectPptx(next)).sectionList.sections;
      assert.deepEqual(inspected.map(s => s.name), names);
      assert.deepEqual(inspected.map(({ name, ...rest }) => rest), identities);
      bytes = next; prior = names;
    } finally { session.dispose(); }
  }
});

test('section edits reject overreach, invalid XML, stale plans and exhausted limits', async () => {
  const bytes = encodeStructure(source(false));
  for (const incompatible of [{ projection: 'structure' }, { sectionProjection: 'collection-v1' }, { firstSlideNumberSaveProfile: 'attribute-v2' }]) await assert.rejects(importPptx(bytes, { ...options, ...incompatible }), TypeError);
  const session = await importPptx(bytes, options);
  try {
    rename(session.document, ['new', undefined, '']);
    const plan = await session.prepareSave({ mode: 'edit' }); assert.equal(plan.status, 'ready');
    const originals = session.document.sections;
    session.document.setSections([originals[1], originals[0], originals[2]]);
    await assert.rejects(session.save(plan.plan), err => err.code === 'save-snapshot-stale');
    assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    session.document.setSections(originals.map((entry, index) => ({ ...entry, slideIds: index === 0 ? [] : entry.slideIds })));
    assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    session.document.setSections(originals);
    rename(session.document, ['bad\u0000name', undefined, '']);
    const invalid = await session.prepareSave({ mode: 'edit' });
    assert.equal(invalid.status, 'blocked'); assert.equal(invalid.report.diagnostics[0].code, 'save-section-name-candidate-unsupported');
    session.document.setSections(originals);
    await session.save(plan.plan);
    const cancelled = AbortSignal.abort();
    await assert.rejects(session.prepareSave({ mode: 'edit', signal: cancelled }), err => err.code === 'operation-aborted');
  } finally { session.dispose(); }
  const limited = await importPptx(bytes, { ...options, sessionLimits: { maxSaveChanges: 1 } });
  try {
    rename(limited.document, ['a', 'b', '']);
    await assert.rejects(limited.prepareSave({ mode: 'edit' }), error => error.code === 'save-limit-exceeded');
  } finally { limited.dispose(); }
});

test('renaming source-only GUID-less or wrapped sections is refused while no-op stays exact', async () => {
  const noGuid = withSections(structureFixture(), section([300], 'name="Unbound"'));
  const wrapped = source(false);
  const branch = 'urn:unsupported';
  wrapped.parts[payload] = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="${branch}"><mc:Choice Requires="x">${wrapped.parts[payload]}</mc:Choice><mc:Fallback>${wrapped.parts[payload]}</mc:Fallback></mc:AlternateContent>`;
  for (const fixture of [noGuid, wrapped]) {
    const bytes = encodeStructure(fixture), session = await importPptx(bytes, options);
    try {
      const plan = await session.prepareSave({ mode: 'no-op' }); assert.equal(plan.status, 'ready');
      assert.ok(Buffer.from((await session.save(plan.plan)).bytes).equals(bytes));
      const names = session.document.sections.map(s => s.name);
      rename(session.document, ['unsupported', ...names.slice(1)]);
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
      assert.ok(session.report.findings.some(f => f.feature === 'section.native-name' && f.tier === 'unsupported'));
    } finally { session.dispose(); }
  }
});

test('name and bound slide text can use one atomic save', async () => {
  const bytes = encodeStructure(withSections(contentFixture()));
  const session = await importPptx(bytes, { ...options, editSaveProfile: 'text-runs-v1' });
  try {
    rename(session.document, ['changed section', 'Empty', 'Closing']);
    const slide = session.document.slides[0], element = structuredClone(slide.elements[0]);
    element.content[0].runs[0].text = 'changed text';
    slide.replaceElement(element.id, element);
    const plan = await session.prepareSave({ mode: 'edit' }); assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
    assert.deepEqual(plan.plan.report.changes.map(change => change.source.part), ['/deck/main.data', '/deck/z.xml']);
    const result = await session.save(plan.plan);
    const before = readGeneratedZip(bytes), after = readGeneratedZip(result.bytes);
    assert.deepEqual([...before.keys()].filter(part => !before.get(part).equals(after.get(part))), ['deck/main.data', 'deck/z.xml']);
  } finally { session.dispose(); }
});

test('section profile is opt-in and applies the package guard before changing bytes', async () => {
  const fixture = source(false);
  fixture.parts['deck/_rels/z.xml.rels'] = fixture.parts['deck/_rels/z.xml.rels']
    .replace('<Relationships ', '<Relationships xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:future" mc:Ignorable="x" ')
    .replace('</Relationships>', '<mc:AlternateContent><mc:Choice Requires="x"><Relationship Id="hidden" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature" Target="missing.bin"/></mc:Choice><mc:Fallback/></mc:AlternateContent></Relationships>');
  const original = ['Old & Name', undefined, ''];
  for (const [bytes, config, code] of [
    [encodeStructure(source(false)), { projection: 'content', sectionProjection: 'collection-v2', editSaveProfile: 'text-runs-v1' }, 'save-edit-unsupported'],
    [encodeStructure(fixture), options, 'save-text-package-policy'],
  ]) {
    const session = await importPptx(bytes, config);
    try {
      rename(session.document, ['try', undefined, '']);
      const blocked = await session.prepareSave({ mode: 'edit' });
      assert.equal(blocked.status, 'blocked');
      assert.ok(blocked.report.diagnostics.some(d => d.code === code));
      rename(session.document, original);
      const plan = await session.prepareSave({ mode: 'no-op' }); assert.equal(plan.status, 'ready');
      assert.ok(Buffer.from((await session.save(plan.plan)).bytes).equals(bytes));
    } finally { session.dispose(); }
  }
});

const mixed = { ...options, sectionNameSaveProfile: 'mixed-v2', firstSlideNumberSaveProfile: 'attribute-v2',
  metadataSaveProfile: 'extended-descriptive-v19', slideVisibilitySaveProfile: 'attribute-v1', editSaveProfile: 'text-runs-v3' };

for (const strict of [false, true]) test(`mixed section edits share the main XML and preserve unrelated bytes (strict=${strict})`, async () => {
  let bytes = mixedSectionBytes(strict);
  for (const [round, number] of [0, 9999, undefined].entries()) {
    const session = await importPptx(bytes, mixed);
    const name = `R&${round}`, title = `Title ${round}`, manager = `Manager ${round}`, hidden = round === 1;
    try {
      const doc = session.document, slide = doc.slides[0], element = structuredClone(slide.elements[0]);
      const prior = doc.sections[0].name;
      rename(doc, [name, 'Empty', 'Closing']);
      doc.setFirstSlideNumber(number);
      doc.setMetadata({ ...doc.metadata, title, manager });
      slide.setHidden(hidden);
      element.content[0].runs[0].text = title;
      slide.replaceElement(element.id, element);
      const plan = await session.prepareSave({ mode: 'edit' });
      assert.equal(plan.status, 'ready', JSON.stringify(plan.report));
      assert.equal(plan.plan.report.changes.length, 6);
      const before = readGeneratedZip(bytes);
      bytes = Buffer.from((await session.save(plan.plan)).bytes);
      const after = readGeneratedZip(bytes);
      assert.deepEqual([...after.keys()], [...before.keys()]);
      assert.deepEqual([...before.keys()].filter(k => !before.get(k).equals(after.get(k))).sort(),
        [payload, 'deck/z.xml', 'inventory/core.data', 'inventory/extended.data']);
      const renamed = before.get(payload).toString().replace(prior.replace('&', '&amp;'), name.replace('&', '&amp;'));
      const expected = round === 0 ? renamed.replace('>', ' firstSlideNum="0">') :
        renamed.replace(/firstSlideNum="\d+"/, number === undefined ? '' : `firstSlideNum="${number}"`);
      assert.equal(after.get(payload).toString(), expected);
    } finally { session.dispose(); }
    const reopened = await importPptx(bytes, mixed);
    try {
      const doc = reopened.document;
      assert.deepEqual([doc.sections[0].name, doc.firstSlideNumber, doc.metadata.title, doc.metadata.manager,
        doc.slides[0].hidden, doc.slides[0].elements[0].content[0].runs[0].text], [name, number, title, manager, hidden, title]);
      const noop = await reopened.prepareSave({ mode: 'no-op' });
      assert.deepEqual(Buffer.from((await reopened.save(noop.plan)).bytes), bytes);
    } finally { reopened.dispose(); }
  }
});

test('mixed section saves share limits and reject stale or unsupported edits atomically', async () => {
  const bytes = mixedSectionBytes();
  for (const other of [{ firstSlideNumberSaveProfile: 'existing-v1' }, { tableCellFillSaveProfile: 'solid-rgb-v1' }, { customPropertySaveProfile: 'scalar-v1' }])
    await assert.rejects(importPptx(bytes, { ...mixed, ...other }), TypeError);
  for (const maxSaveChanges of [1, 2]) {
    const session = await importPptx(bytes, { ...mixed, sessionLimits: { maxSaveChanges } });
    try {
      rename(session.document, ['New', 'Empty', 'Closing']);
      session.document.setFirstSlideNumber(4);
      if (maxSaveChanges === 1) {
        await assert.rejects(session.prepareSave({ mode: 'edit' }), e => e.code === 'save-limit-exceeded');
        continue;
      }
      const prepared = await session.prepareSave({ mode: 'edit' });
      assert.equal(prepared.status, 'ready');
      session.document.setFirstSlideNumber(10000);
      await assert.rejects(session.save(prepared.plan), e => e.code === 'save-snapshot-stale');
      assert.equal((await session.prepareSave({ mode: 'edit' })).status, 'blocked');
    } finally { session.dispose(); }
  }
});
