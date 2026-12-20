import test from 'node:test';
import assert from 'node:assert/strict';
import { createPresentation, normalizePresentation } from '../dist/index.js';

test('metadata replacement is validated, detached, immutable and atomic', () => {
  const deck = createPresentation({ metadata: { title: 'Old', author: 'A', revision: 7, keywords: ['one'] } }), input = { title: 'New', author: 'A', revision: 7, keywords: ['one', 'two'] };
  deck.setMetadata(input); input.title = 'Mutated'; input.keywords.push('three'); assert.equal(deck.metadata.title, 'New'); assert.deepEqual(deck.metadata.keywords, ['one', 'two']); assert.ok(Object.isFrozen(deck.metadata)); assert.ok(Object.isFrozen(deck.metadata.keywords)); assert.equal(normalizePresentation(deck).metadata.revision, 7);
  for (const bad of [null, [], new Date(), { title: 2 }, { author: false }, { keywords: [1] }, { keywords: new Array(1) }, { revision: -1 }, { revision: 1.2 }, { unknown: 'value' }]) { assert.throws(() => deck.setMetadata(bad), TypeError); assert.equal(deck.metadata.title, 'New'); assert.equal(deck.metadata.revision, 7); }
  deck.setMetadata({ title: '' }); assert.equal(deck.metadata.title, ''); assert.equal(deck.metadata.author, undefined);
});


test("custom properties validate types, identity and atomic snapshots", () => {
  const properties = [
    { name: "Text", type: "string", value: "中文" }, { name: "Flag", type: "boolean", value: false },
    { name: "Count", type: "integer", value: -2147483648 }, { name: "Ratio", type: "real", value: 1.25 },
    { name: "When", type: "date", value: "2020-01-02T03:04:05.000Z" },
  ];
  const deck = createPresentation({ metadata: { customProperties: properties } });
  properties[0].value = "changed";
  assert.equal(deck.metadata.customProperties[0].value, "中文");
  assert.ok(Object.isFrozen(deck.metadata.customProperties[0]));
  assert.deepEqual(normalizePresentation(deck).metadata.customProperties, deck.metadata.customProperties);
  const invalid = [new Array(1), [{ name: "", type: "string", value: "" }], [{ name: "a", type: "string", value: "" }, { name: "a", type: "boolean", value: true }], [{ name: "a", type: "integer", value: 2147483648 }], [{ name: "a", type: "real", value: Infinity }], [{ name: "a", type: "date", value: "2020-02-30T00:00:00.000Z" }], [{ name: "a", type: "date", value: "2020-01-01T00:00:00Z" }], [{ name: "a", type: "string", value: "x", extra: 1 }]];
  for (const customProperties of invalid) {
    assert.throws(() => deck.setMetadata({ customProperties }), TypeError);
    assert.equal(deck.metadata.customProperties[0].value, "中文");
    assert.throws(() => createPresentation({ metadata: { customProperties } }), TypeError);
  }
  deck.setMetadata({ customProperties: [] });
  assert.deepEqual(deck.metadata.customProperties, []);
});


test("custom property snapshots are validated after stateful input access", () => {
  let reads = 0;
  const metadata = { get customProperties() {
    return ++reads <= 2 ? [{ name: "ok", type: "integer", value: 1 }] : [{ name: "bad", type: "integer", value: 1.5 }];
  } };
  assert.throws(() => createPresentation({ metadata }), TypeError);
  const document = createPresentation({ metadata: { title: "unchanged" } });
  reads = 0;
  assert.throws(() => document.setMetadata(metadata), TypeError);
  assert.deepEqual(document.metadata, { title: "unchanged" });
});


test('core date fields are canonical, detached and never inferred',()=>{
 const dates={createdAt:'2020-02-29T23:59:59.123Z',modifiedAt:'2024-01-02T03:04:05.000Z'}, deck=createPresentation({metadata:dates});dates.createdAt='changed';
 assert.equal(deck.metadata.createdAt,'2020-02-29T23:59:59.123Z');assert.equal(normalizePresentation(deck).metadata.modifiedAt,'2024-01-02T03:04:05.000Z');
 for(const value of ['2021-02-29T00:00:00.000Z','2020-01-01T00:00:00Z','2020-01-01T00:00:00.000+00:00','bad',null,123]) {assert.throws(()=>deck.setMetadata({...deck.metadata,createdAt:value}),TypeError);assert.throws(()=>createPresentation({metadata:{createdAt:value}}),TypeError);assert.equal(deck.metadata.createdAt,'2020-02-29T23:59:59.123Z');}
 deck.setMetadata({});assert.equal(normalizePresentation(deck).metadata.createdAt,undefined);assert.equal(normalizePresentation(deck).metadata.modifiedAt,undefined);
});

test('exact decimal custom properties are canonical, bounded and atomic',()=>{
 const values=['0','0.1','-0.1','9007199254740993.0001','-12345678901234567890.123456789'];
 const doc=createPresentation({metadata:{customProperties:values.map((value,i)=>({name:`D${i}`,type:'decimal',value}))}});
 assert.deepEqual(normalizePresentation(doc).metadata.customProperties.map(p=>p.value),values);
 for(const value of ['-0','01','1.0','1.','+1','.1','1e3','-0.0','0\n','0\u2028','0'.repeat(10001),12]){assert.throws(()=>doc.setMetadata({customProperties:[{name:'D',type:'decimal',value}]}),TypeError);assert.deepEqual(doc.metadata.customProperties.map(p=>p.value),values);}
});

test("document property strings preserve absence, empty text and exact versions", () => {
  const printed = "2024-02-29T00:00:00.000Z";
  assert.throws(() => createPresentation({ metadata: { lastPrintedAt: "2024-02-29" } }), TypeError);
  const input = { manager: "Lee", templateName: "QA.potx", lastPrintedAt: printed, identifier: "009", category: "", contentStatus: "Draft", lastModifiedBy: "李", version: "1.00" };
  const deck = createPresentation({ metadata: input });
  for (const [key, value] of Object.entries(input)) {
    assert.equal(normalizePresentation(deck).metadata[key], value);
    assert.throws(() => createPresentation({ metadata: { [key]: 1 } }), TypeError);
    assert.throws(() => deck.setMetadata({ [key]: null }), TypeError);
    assert.equal(deck.metadata[key], value);
  }
  deck.setMetadata({});
  for (const key of Object.keys(input)) assert.equal(Object.hasOwn(normalizePresentation(deck).metadata, key), false);
});

test('keyword content keeps the aggregate consistent and detaches nested language overrides', () => {
  const content = { language: 'zh', segments: [
    { kind: 'text', value: '前' }, { kind: 'text', value: '缀' }, { kind: 'value', value: '一', language: 'zh' },
    { kind: 'value', value: '', language: '' }, { kind: 'value', value: 'two', language: 'en' },
  ] };
  const doc = createPresentation({ metadata: { keywordContent: content } });
  content.segments[0].value = 'mutated';
  assert.deepEqual(doc.metadata.keywords, ['前缀一two']);
  const expected = { language: 'zh', segments: [
    { kind: 'text', value: '前缀' }, { kind: 'value', value: '一' },
    { kind: 'value', value: '', language: '' }, { kind: 'value', value: 'two', language: 'en' },
  ] };
  assert.deepEqual(doc.metadata.keywordContent, expected);
  assert.ok(Object.isFrozen(doc.metadata.keywordContent.segments[0]));
  const normalized = normalizePresentation(doc).metadata;
  assert.deepEqual(normalized.keywordContent, expected);
  assert.notEqual(normalized.keywordContent.segments, doc.metadata.keywordContent.segments);
  const original = doc.metadata;
  for (const bad of [null, [], {}, { language: 1, segments: [] }, { segments: new Array(1) },
    ...[{}, null, { kind: 'text', value: 'x', language: 'fr' }, { kind: 'other', value: 'x' },
      { kind: 'value', value: 1 }, { kind: 'value', value: 'x', language: false }, { kind: 'value', value: 'x', xml: 'raw' }].map(segment => ({ segments: [segment] }))]) {
    assert.throws(() => createPresentation({ metadata: { keywordContent: bad } }), TypeError);
    assert.throws(() => doc.setMetadata({ keywordContent: bad }), TypeError);
    assert.equal(doc.metadata, original);
  }
  assert.throws(() => doc.setMetadata({ ...doc.metadata, keywords: ['changed'] }), TypeError);
  doc.setMetadata({ keywordContent: { segments: [{ kind: 'text', value: 'plain' }] } });
  assert.deepEqual(doc.metadata, { keywords: ['plain'] });
  doc.setMetadata({ keywordContent: { language: '', segments: [] } });
  assert.deepEqual(doc.metadata, { keywords: [''], keywordContent: { language: '', segments: [] } });
});
