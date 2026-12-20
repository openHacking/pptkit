import { execFileSync } from 'node:child_process';
import { readGeneratedZip } from '../tests/support/read-generated-zip.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { chromium } from '@playwright/test';
import { createPresentation } from '../packages/core/dist/index.js';
import { generatePptx } from '../packages/pptx-exporter/dist/index.js';
import { assessPptxCurrencyText, assessPptxCurrencyNumber, importPptx, inspectPptxPartTitles, inspectPptxOpaqueCustomProperties } from '../packages/pptx-parser/dist/index.js';
import { metadataFixture, encodeMetadata, custom } from '../packages/pptx-parser/test/metadata-fixture.mjs';
import { shape, body } from '../packages/pptx-parser/test/content-fixture.mjs';

async function exercise(api) {
  const customProperties = [
    { name: 'text\tname', type: 'string', value: '中文\r & 😀' },
    { name: 'flag', type: 'boolean', value: false },
    { name: 'count', type: 'integer', value: -2147483648 },
    { name: 'real', type: 'real', value: -0 },
    { name: 'date', type: 'date', value: '2020-01-02T03:04:05.000Z' },
  ];
  const doc = api.createPresentation({ metadata: { title: 'before', customProperties } });
  const generated = await api.generatePptx(doc);
  const session = await api.importPptx(generated.bytes, { projection: 'content', customPropertySaveProfile: 'append-and-remove-v4', metadataSaveProfile: 'core-strings-v1' });
  try {
    const prepare = await session.prepareSave({ mode: 'no-op' });
    if (prepare.status !== 'ready') throw new Error('no-op save blocked');
    const saved = await session.save(prepare.plan);
    const metadata = session.document.metadata;
    const removed = session.report.customPropertySources.find(item => item.projectedIndex === 2).source.sourceObjectId;
    const remaining = metadata.customProperties.filter((_, index) => index !== 2).map(p => p.name === 'text\tname' ? { ...p, name: 'renamed & _x0041_', value: 'changed & _x0041_' } : p);
    session.document.setMetadata({ ...metadata, title: 'after', customProperties: [...remaining, { name: 'added', type: 'integer', value: 42 }] });
    const edit = await session.prepareSave({ mode: 'edit', customPropertyRemovals: [removed], customPropertyAdditions: [remaining.length] });
    if (edit.status !== 'ready') throw new Error('custom edit blocked: ' + JSON.stringify(edit.report));
    const changed = await session.save(edit.plan);
    return { bytes: [...generated.bytes], saved: [...saved.bytes], changed: [...changed.bytes], metadata, sources: session.report.customPropertySources, findings: session.report.findings.filter(f => f.feature === 'metadata.custom-property') };
  } finally { session.dispose(); }
}

async function exerciseCombinedExact(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const [currency, decimal] of [[0.5, '9007199254740993.0001'], [0.0625, '-0.0001'], [2, '0.2']]) {
    const session = await api.importPptx(bytes, { projection: 'content', customCurrencyProjection: 'exact-save-v3', customDecimalProjection: 'exact-save-v3', customPropertySaveProfile: 'append-and-remove-v4' });
    try { session.document.setMetadata({ ...session.document.metadata, customProperties: session.document.metadata.customProperties.map(p => p.name === 'Currency' ? { ...p, value: currency } : p.name === 'Decimal' ? { ...p, value: decimal } : p) }); const ready = await session.prepareSave({ mode: 'edit' }); if (ready.status !== 'ready') throw new Error(JSON.stringify(ready.report)); bytes = (await session.save(ready.plan)).bytes; rounds.push([...bytes]); } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseExactDecimalStructural(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', customDecimalProjection: 'exact-save-v3', customPropertySaveProfile: 'create-and-append-v5' });
    try { const properties = session.document.metadata.customProperties ?? []; session.document.setMetadata({ ...session.document.metadata, customProperties: [...properties, { name: `Decimal ${round}`, type: 'decimal', value: round === 0 ? '0.1' : `${round}.25` }] }); const ready = await session.prepareSave({ mode: 'edit', customPropertyAdditions: [properties.length] }); if (ready.status !== 'ready') throw new Error(JSON.stringify(ready.report)); bytes = (await session.save(ready.plan)).bytes; rounds.push([...bytes]); } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseExactDecimalSave(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const value of ['0.1', '9007199254740993.0001', '-0.0000000000000000001']) {
    const session = await api.importPptx(bytes, { projection: 'content', customDecimalProjection: 'exact-save-v2', customPropertySaveProfile: 'scalar-v1' });
    try { session.document.setMetadata({ ...session.document.metadata, customProperties: session.document.metadata.customProperties.map(p => p.name === 'Decimal' ? { ...p, value } : p) }); const ready = await session.prepareSave({ mode: 'edit' }); if (ready.status !== 'ready') throw new Error(JSON.stringify(ready.report)); bytes = (await session.save(ready.plan)).bytes; rounds.push({ bytes: [...bytes], sources: session.report.customPropertySources }); } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseExactDecimal(api) {
  const customProperties = [{ name: 'Exact', type: 'decimal', value: '0.1' }, { name: 'Wide', type: 'decimal', value: '9007199254740993.0001' }, { name: 'Negative', type: 'decimal', value: '-0.0001' }];
  const generated = await api.generatePptx(api.createPresentation({ metadata: { customProperties } }));
  const session = await api.importPptx(generated.bytes, { projection: 'content', customDecimalProjection: 'exact-v1' });
  try { const prepared = await session.prepareSave({ mode: 'no-op' }); if (prepared.status !== 'ready') throw new Error('no-op blocked'); return { bytes: [...generated.bytes], saved: [...(await session.save(prepared.plan)).bytes], properties: session.document.metadata.customProperties }; } finally { session.dispose(); }
}

async function exerciseMixedCurrency(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const [index, value] of [0.5, 0.0625, 2].entries()) {
    const session = await api.importPptx(bytes, { projection: 'content', customCurrencyProjection: 'exact-save-v2', customPropertySaveProfile: 'scalar-v1', metadataSaveProfile: 'core-strings-v1', slideVisibilitySaveProfile: 'attribute-v1', editSaveProfile: 'text-runs-v3' });
    try {
      const slide = session.document.slides[0], original = slide.elements[0], changed = structuredClone(original);
      changed.content[0].runs[0].text += '!'; slide.replaceElement(original.id, changed); slide.setHidden(!slide.hidden);
      session.document.setMetadata({ ...session.document.metadata, title: `Changed ${index}`, customProperties: session.document.metadata.customProperties.map(p => p.name === 'Currency' ? { ...p, value } : p) });
      const prepared = await session.prepareSave({ mode: 'edit' }); if (prepared.status !== 'ready') throw new Error(JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes; rounds.push([...bytes]);
    } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseCurrencySave(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const value of [0.5, 0.0625, 2]) {
    const session = await api.importPptx(bytes, { projection: 'content', customCurrencyProjection: 'exact-save-v2', customPropertySaveProfile: 'scalar-v1' });
    try {
      session.document.setMetadata({ ...session.document.metadata, customProperties: session.document.metadata.customProperties.map(p => p.name === 'Exact' ? { ...p, value } : p) });
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error(JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes; rounds.push({ bytes: [...bytes], sources: session.report.customPropertySources });
    } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseEscapedReservation(api, input) {
  const session = await api.importPptx(new Uint8Array(input), { projection: 'content', customPropertySaveProfile: 'append-and-remove-v4' });
  try {
    const existing = session.document.metadata.customProperties;
    session.document.setMetadata({ ...session.document.metadata, customProperties: [{ ...existing[0], name: 'Renamed', value: 'changed' }, { name: 'New', type: 'string', value: 'added' }] });
    const prepared = await session.prepareSave({ mode: 'edit', customPropertyAdditions: [1] });
    if (prepared.status !== 'ready') throw new Error(JSON.stringify(prepared.report));
    return { bytes: [...(await session.save(prepared.plan)).bytes], sources: session.report.customPropertySources };
  } finally { session.dispose(); }
}

async function exerciseCreation(api) {
  const doc = api.createPresentation({ metadata: { title: 'before' } });
  const generated = await api.generatePptx(doc); let bytes = generated.bytes;
  const rounds = [];
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', customPropertySaveProfile: 'create-and-append-v5' });
    try {
      const properties = session.document.metadata.customProperties ?? [];
      session.document.setMetadata({ ...session.document.metadata, customProperties: [...properties, { name: `property ${round}`, type: 'string', value: `中文 & ${round}` }] });
      const prepared = await session.prepareSave({ mode: 'edit', customPropertyAdditions: [round] });
      if (prepared.status !== 'ready') throw new Error('custom creation blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ bytes: [...bytes], insertion: session.report.customPropertyInsertion });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { original: [...generated.bytes], rounds, properties: reopened.document.metadata.customProperties }; }
  finally { reopened.dispose(); }
}

async function exerciseRevision(api) {
  const generated = await api.generatePptx(api.createPresentation({ metadata: { title: 'before', revision: 7 } }));
  let bytes = generated.bytes; const rounds = [];
  for (const revision of [8, 42, Number.MAX_SAFE_INTEGER]) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-values-v2' });
    try {
      session.document.setMetadata({ ...session.document.metadata, revision });
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error('revision edit blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ bytes: [...bytes], binding: session.report.coreMetadataSources.find(item => item.field === 'revision') });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, revision: reopened.document.metadata.revision }; }
  finally { reopened.dispose(); }
}

async function exerciseKeywords(api) {
  const generated = await api.generatePptx(api.createPresentation({ metadata: { keywords: ['first, second'], revision: 7 } }));
  let bytes = generated.bytes; const rounds = [];
  for (const value of ['中文 & text', '', 'last']) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-keywords-v3' });
    try {
      session.document.setMetadata({ ...session.document.metadata, keywords: [value] });
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error('keyword edit blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ bytes: [...bytes], binding: session.report.coreMetadataSources.find(item => item.field === 'keywords') });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, keywords: reopened.document.metadata.keywords }; }
  finally { reopened.dispose(); }
}

async function exerciseCompany(api) {
  const generated = await api.generatePptx(api.createPresentation({ metadata: { company: 'Old Company' } }));
  let bytes = generated.bytes; const rounds = [];
  for (const value of ['中文 & company', '', 'Final']) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'extended-company-v4' });
    try {
      session.document.setMetadata({ ...session.document.metadata, company: value });
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error('company edit blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ bytes: [...bytes], binding: session.report.coreMetadataSources.find(item => item.field === 'company') });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, company: reopened.document.metadata.company }; }
  finally { reopened.dispose(); }
}

async function exerciseCoreInsertion(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-insert-v5' });
    try {
      if (round > 0) session.document.setMetadata({ ...session.document.metadata, title: `Round ${round} 中文`, subject: `Subject ${round}` });
      const prepared = await session.prepareSave(round === 0 ? { mode: 'edit', coreMetadataInsertions: ['title', 'author', 'language'] } : { mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error('core insertion blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ bytes: [...bytes], changes: prepared.plan.report.changes, sources: session.report.coreMetadataSources });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, metadata: reopened.document.metadata }; } finally { reopened.dispose(); }
}

async function exerciseSameValueReplacement(api, input) {
  const session = await api.importPptx(new Uint8Array(input), { projection: 'content', customPropertySaveProfile: 'append-and-remove-v4' });
  try {
    const sourceObjectId = session.report.customPropertySources.find(item => item.projectedIndex === 0).source.sourceObjectId;
    const prepared = await session.prepareSave({ mode: 'edit', customPropertyRemovals: [sourceObjectId], customPropertyAdditions: [0] });
    if (prepared.status !== 'ready') throw new Error('same-value replacement blocked: ' + JSON.stringify(prepared.report));
    const bytes = (await session.save(prepared.plan)).bytes;
    const reopened = await api.importPptx(bytes, { projection: 'content' });
    try { return { bytes: [...bytes], changes: prepared.plan.report.changes, properties: reopened.document.metadata.customProperties, ids: reopened.report.inspection.metadata.custom.properties.map(item => item.id) }; }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
}

async function exerciseKeywordContent(api) {
  const keywordContent = { language: 'zh', segments: [
    { kind: 'value', value: '前&后' }, { kind: 'text', value: ', ' },
    { kind: 'value', value: 'a\rb', language: 'en' }, { kind: 'value', value: '', language: '' },
  ] };
  const deck = api.createPresentation({ metadata: { keywordContent } });
  deck.addSlide();
  let bytes = (await api.generatePptx(deck)).bytes;
  const rounds = [];
  for (let i = 0; i < 3; i++) {
    const session = await api.importPptx(bytes, { projection: 'content', keywordProjection: 'segments-v1' });
    try {
      const { keywordContent, keywords } = session.document.metadata;
      const flat = await api.generatePptx(session.document, { keywordMode: 'aggregate' });
      rounds.push({ keywordContent, keywords, bytes: [...bytes], flat: [...flat.bytes], warnings: flat.warnings });
      bytes = (await api.generatePptx(session.document)).bytes;
    } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseKeywordValueEdits(api, input) {
  const rounds = [];
  let bytes = new Uint8Array(input);
  for (const value of ['A & B', '', '终点']) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'keyword-values-v20' });
    try {
      const metadata = structuredClone(session.document.metadata);
      const source = session.report.coreMetadataSources.find(item => item.field === 'keywords');
      delete metadata.keywords;
      metadata.keywordContent.segments[2].value = value;
      session.document.setMetadata(metadata);
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw Error(JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes;
      rounds.push({ source, changes: prepared.plan.report.changes, diagnostics: prepared.plan.report.diagnostics, bytes: [...bytes] });
    } finally { session.dispose(); }
  }
  return rounds;
}

async function exerciseAdditionalProperties(api, descriptive = false) {
  const metadata = { category: 'A&B', identifier: '00007', lastModifiedBy: '雪', contentStatus: 'Draft', version: '01.00', lastPrintedAt: '2024-02-29T10:00:00.123Z' };
  if (descriptive) Object.assign(metadata, { manager: '张三', templateName: 'https://example.invalid/deck.potx' });
  const deck = api.createPresentation({ metadata });
  deck.addSlide();
  const input = (await api.generatePptx(deck)).bytes;
  const session = await api.importPptx(input, { projection: 'content', metadataSaveProfile: descriptive ? 'extended-descriptive-v19' : 'core-properties-v18' });
  try {
    const before = session.document.metadata;
    const next = { ...before, category: '', version: '02.00', lastPrintedAt: '2024-03-01T09:00:00.000Z' };
    delete next.contentStatus;
    if (descriptive) {
      delete next.manager;
      next.company = "R&D";
      next.templateName = "Next.potx";
    }
    session.document.setMetadata(next);
    const edit = await session.prepareSave({ mode: 'edit' });
    if (edit.status !== 'ready') throw Error(JSON.stringify(edit.report));
    const { bytes } = await session.save(edit.plan);
    const reopened = await api.importPptx(bytes, { projection: 'structure', corePropertyProjection: 'additional-v1', ...(descriptive ? { extendedPropertyProjection: 'descriptive-v1' } : {}) });
    try { return { before, after: reopened.document.metadata, sources: session.report.coreMetadataSources, bytes: [...bytes] }; }
    finally { reopened.dispose(); }
  } finally { session.dispose(); }
}

async function exerciseCoreDates(api, input) {
  const authored = api.createPresentation({ metadata: { createdAt: '2020-02-29T12:34:56.123Z', modifiedAt: '2021-01-02T03:04:05.000Z' } });
  const fresh = await api.generatePptx(authored); let bytes = new Uint8Array(input), rounds = [];
  for (const createdAt of ['2022-01-01T00:00:00.000Z', '2022-01-02T00:00:00.000Z', '2022-01-03T00:00:00.000Z']) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-date-values-v6' });
    try { session.document.setMetadata({ ...session.document.metadata, createdAt }); const p = await session.prepareSave({ mode: 'edit' }); if (p.status !== 'ready') throw new Error(JSON.stringify(p.report)); bytes = (await session.save(p.plan)).bytes; rounds.push({ bytes: [...bytes], changes: p.plan.report.changes }); }
    finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' }); const freshImport = await api.importPptx(fresh.bytes, { projection: 'content' });
  try { return { fresh: [...fresh.bytes], authored: freshImport.document.metadata, rounds, metadata: reopened.document.metadata }; } finally { reopened.dispose(); freshImport.dispose(); }
}

async function exerciseCoreDateInsertion(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-date-insert-v7' });
    try { session.document.setMetadata({ ...session.document.metadata, createdAt: `2022-01-0${round + 1}T00:00:00.000Z`, modifiedAt: '2023-01-01T00:00:00.000Z' }); const plan = await session.prepareSave({ mode: 'edit' }); if (plan.status !== 'ready') throw new Error(JSON.stringify(plan.report)); bytes = (await session.save(plan.plan)).bytes; rounds.push({ bytes: [...bytes], sources: session.report.coreMetadataSources, changes: plan.plan.report.changes }); }
    finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' }); try { return { rounds, metadata: reopened.document.metadata }; } finally { reopened.dispose(); }
}

async function exerciseCoreCreation(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'core-keywords-insert-v10', customPropertySaveProfile: 'create-and-append-v5' });
    try {
      session.document.setMetadata({ ...session.document.metadata, title: `Title ${round}`, createdAt: `2020-01-0${round + 1}T00:00:00.000Z`, revision: round + 1, keywords: [round === 0 ? '' : `keyword ${round}`], ...(round === 0 ? { customProperties: [{ name: 'A', type: 'integer', value: 3 }] } : {}) });
      const plan = await session.prepareSave(round === 0 ? { mode: 'edit', customPropertyAdditions: [0], coreMetadataInsertions: ['revision'] } : { mode: 'edit' });
      if (plan.status !== 'ready') throw new Error(JSON.stringify(plan.report)); bytes = (await session.save(plan.plan)).bytes; rounds.push({ bytes: [...bytes], changes: plan.plan.report.changes });
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' }); try { return { rounds, metadata: reopened.document.metadata }; } finally { reopened.dispose(); }
}

async function exerciseCompanyInsertion(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const company of ['', '中文 & Co', 'Final']) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'extended-company-insert-v11' });
    try { session.document.setMetadata({ ...session.document.metadata, company }); const p = await session.prepareSave({ mode: 'edit' }); if (p.status !== 'ready') throw new Error(JSON.stringify(p.report)); bytes = (await session.save(p.plan)).bytes; rounds.push({ bytes: [...bytes], sources: session.report.coreMetadataSources, changes: p.plan.report.changes }); } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' }); try { return { rounds, company: reopened.document.metadata.company }; } finally { reopened.dispose(); }
}

async function exerciseExtendedCreation(api, input) {
  const session = await api.importPptx(new Uint8Array(input), { projection: 'content', metadataSaveProfile: 'extended-create-v12', customPropertySaveProfile: 'create-and-append-v5' });
  try {
    session.document.setMetadata({ ...session.document.metadata, title: 'Title', company: '中文 & Co', customProperties: [{ name: 'A', type: 'integer', value: 3 }] });
    const plan = await session.prepareSave({ mode: 'edit', customPropertyAdditions: [0] }); if (plan.status !== 'ready') throw new Error(JSON.stringify(plan.report));
    const bytes = (await session.save(plan.plan)).bytes, reopened = await api.importPptx(bytes, { projection: 'content' });
    try { return { bytes: [...bytes], metadata: reopened.document.metadata }; } finally { reopened.dispose(); }
  } finally { session.dispose(); }
}

async function exerciseMetadataRemoval(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (let round=0;round<3;round++) {
    const session=await api.importPptx(bytes,{projection:'content',metadataSaveProfile:'metadata-remove-v13'});
    try { session.document.setMetadata({...session.document.metadata,subject:round===1?'New':undefined,company:round===1?'New company':undefined}); const plan=await session.prepareSave({mode:'edit'}); if(plan.status!=='ready')throw new Error(JSON.stringify(plan.report)); bytes=(await session.save(plan.plan)).bytes; rounds.push({bytes:[...bytes],sources:session.report.coreMetadataSources}); } finally { session.dispose(); }
  }
  const reopened=await api.importPptx(bytes,{projection:'content'});try{return {rounds,metadata:reopened.document.metadata};}finally{reopened.dispose();}
}

async function exerciseDateRemoval(api, input) {
  let bytes=new Uint8Array(input);const rounds=[];
  for(let round=0;round<3;round++){const s=await api.importPptx(bytes,{projection:'content',metadataSaveProfile:'metadata-date-remove-v14'});try{s.document.setMetadata({...s.document.metadata,createdAt:round===1?'2024-01-01T00:00:00.123Z':undefined});const p=await s.prepareSave({mode:'edit'});if(p.status!=='ready')throw new Error(JSON.stringify(p.report));bytes=(await s.save(p.plan)).bytes;rounds.push({bytes:[...bytes],sources:s.report.coreMetadataSources});}finally{s.dispose();}}
  const r=await api.importPptx(bytes,{projection:'content'});try{return {rounds,metadata:r.document.metadata};}finally{r.dispose();}
}

async function exerciseKeywordRemoval(api, input) {
  let bytes=new Uint8Array(input);const rounds=[];
  for(let round=0;round<3;round++){const s=await api.importPptx(bytes,{projection:'content',metadataSaveProfile:'metadata-keywords-remove-v15'});try{s.document.setMetadata({...s.document.metadata,keywords:round===1?['中文 & key']:[]});const p=await s.prepareSave({mode:'edit'});if(p.status!=='ready')throw new Error(JSON.stringify(p.report));bytes=(await s.save(p.plan)).bytes;rounds.push({bytes:[...bytes],sources:s.report.coreMetadataSources});}finally{s.dispose();}}
  const r=await api.importPptx(bytes,{projection:'content'});try{return {rounds,metadata:r.document.metadata};}finally{r.dispose();}
}

async function exerciseRevisionRemoval(api, input) {
  let bytes=new Uint8Array(input);const rounds=[];
  for(let round=0;round<3;round++){const s=await api.importPptx(bytes,{projection:'content',metadataSaveProfile:'metadata-revision-remove-v16'});try{s.document.setMetadata({...s.document.metadata,revision:round===1?1:undefined});const p=await s.prepareSave(round===1?{mode:'edit',coreMetadataInsertions:['revision']}:{mode:'edit',coreMetadataRemovals:['revision']});if(p.status!=='ready')throw new Error(JSON.stringify(p.report));bytes=(await s.save(p.plan)).bytes;rounds.push({bytes:[...bytes],sources:s.report.coreMetadataSources});}finally{s.dispose();}}
  const r=await api.importPptx(bytes,{projection:'content'});try{return {rounds,metadata:r.document.metadata};}finally{r.dispose();}
}

async function exerciseDefaultRemoval(api, input) {
  let bytes=new Uint8Array(input);const rounds=[],fields=['title','author','language','revision'];
  for(let round=0;round<3;round++){const s=await api.importPptx(bytes,{projection:'content',metadataSaveProfile:'metadata-default-remove-v17'});try{s.document.setMetadata({...s.document.metadata,...(round===1?{title:'PPTKit Presentation',author:'PPTKit',language:'en-US',revision:1}:{title:undefined,author:undefined,language:undefined,revision:undefined})});const p=await s.prepareSave(round===1?{mode:'edit',coreMetadataInsertions:fields}:{mode:'edit',coreMetadataRemovals:fields});if(p.status!=='ready')throw new Error(JSON.stringify(p.report));bytes=(await s.save(p.plan)).bytes;rounds.push({bytes:[...bytes],sources:s.report.coreMetadataSources});}finally{s.dispose();}}
  const r=await api.importPptx(bytes,{projection:'content'});try{return {rounds,metadata:r.document.metadata};}finally{r.dispose();}
}

async function exerciseMixedDefaultAndCustom(api, input) {
  let bytes = new Uint8Array(input); const rounds = [], fields = ['title', 'author', 'language', 'revision'];
  const defaults = { title: 'PPTKit Presentation', author: 'PPTKit', language: 'en-US', revision: 1 };
  for (let round = 0; round < 3; round++) {
    const session = await api.importPptx(bytes, { projection: 'content', metadataSaveProfile: 'metadata-default-remove-v17', customPropertySaveProfile: 'create-and-append-v5' });
    try {
      session.document.setMetadata({ ...session.document.metadata, ...(round === 1 ? defaults : { title: undefined, author: undefined, language: undefined, revision: undefined }), customProperties: [{ name: 'Count', type: 'integer', value: 40 + round }] });
      const edit = round === 0 ? { coreMetadataRemovals: fields, customPropertyAdditions: [0] } : round === 1 ? { coreMetadataInsertions: fields } : { coreMetadataRemovals: fields };
      const plan = await session.prepareSave({ mode: 'edit', ...edit }); if (plan.status !== 'ready') throw new Error(JSON.stringify(plan.report));
      bytes = (await session.save(plan.plan)).bytes; rounds.push([...bytes]);
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, metadata: reopened.document.metadata }; } finally { reopened.dispose(); }
}

async function exerciseIntegerVariants(api, input) {
  let bytes = new Uint8Array(input); const rounds = [];
  for (const [small, unsigned, single, basic, date] of [[127, 65535, 2.5, '中文 & _x0041_', '2021-02-03T04:05:06.000Z'], [-128, 0, 1.25, '', '2022-02-03T04:05:06.123Z'], [0, 1, -0, 'final', '2023-02-03T04:05:06.000Z']]) {
    const session = await api.importPptx(bytes, { projection: 'content', customPropertySaveProfile: 'scalar-v1' });
    try {
      const properties = session.document.metadata.customProperties.map(item => ({ ...item, value: item.name === 'Small' ? small : item.name === 'Unsigned' ? unsigned : item.name === 'Single' ? single : item.name === 'Decimal' ? (single === -0 ? 0 : single) : item.name === 'Date' ? date : basic }));
      session.document.setMetadata({ ...session.document.metadata, customProperties: properties });
      const prepared = await session.prepareSave({ mode: 'edit' });
      if (prepared.status !== 'ready') throw new Error('integer variant edit blocked: ' + JSON.stringify(prepared.report));
      bytes = (await session.save(prepared.plan)).bytes; rounds.push([...bytes]);
    } finally { session.dispose(); }
  }
  const reopened = await api.importPptx(bytes, { projection: 'content' });
  try { return { rounds, properties: reopened.document.metadata.customProperties, types: reopened.report.inspection.metadata.custom.properties.map(item => item.valueType) }; }
  finally { reopened.dispose(); }
}

test('custom property authoring and import agree across Node, browser ESM and global bundles', async t => {
  const expected = await exercise({ createPresentation, generatePptx, importPptx });
  const expectedExactDecimal = await exerciseExactDecimal({ createPresentation, generatePptx, importPptx });
  const expectedCreation = await exerciseCreation({ createPresentation, generatePptx, importPptx });
  const expectedRevision = await exerciseRevision({ createPresentation, generatePptx, importPptx });
  const expectedKeywords = await exerciseKeywords({ createPresentation, generatePptx, importPptx });
  const expectedCompany = await exerciseCompany({ createPresentation, generatePptx, importPptx });
  const insertion = metadataFixture(); insertion.add('core', '<c:revision>7</c:revision>');
  const insertionInput = [...encodeMetadata(insertion)], expectedInsertion = await exerciseCoreInsertion({ importPptx }, insertionInput);
  const replace = metadataFixture(); replace.add('custom', custom(2, 'lpwstr', 'same', 'name="A"'));
  const replaceInput = [...encodeMetadata(replace)], expectedReplace = await exerciseSameValueReplacement({ importPptx }, replaceInput);
  const dates = metadataFixture(); dates.add('core', '<t:created xsi:type="t:W3CDTF">2020-02-29T10:00:00.1200+08:00</t:created><t:modified xsi:type="t:W3CDTF">2021-01-02T03:04:05Z</t:modified>');
  const datesInput = [...encodeMetadata(dates)], expectedDates = await exerciseCoreDates({ createPresentation, generatePptx, importPptx }, datesInput);
  const dateInsertion = metadataFixture(); dateInsertion.add('core', '<c:revision>7</c:revision>');
  const dateInsertionInput = [...encodeMetadata(dateInsertion)], expectedDateInsertion = await exerciseCoreDateInsertion({ importPptx }, dateInsertionInput);
  const coreCreationInput = [...encodeMetadata(metadataFixture())], expectedCoreCreation = await exerciseCoreCreation({ importPptx }, coreCreationInput);
  const expectedExtendedCreation = await exerciseExtendedCreation({ importPptx }, coreCreationInput);
  const removeFixture=metadataFixture();removeFixture.add('core','<d:subject>Old</d:subject>');removeFixture.add('extended','<Company>Old company</Company>');const removeInput=[...encodeMetadata(removeFixture)],expectedRemoval=await exerciseMetadataRemoval({importPptx},removeInput);
  const expectedDateRemoval=await exerciseDateRemoval({importPptx},datesInput);
  const keywordRemovalFixture=metadataFixture();keywordRemovalFixture.add('core','<c:keywords>one</c:keywords>');const keywordRemovalInput=[...encodeMetadata(keywordRemovalFixture)],expectedKeywordRemoval=await exerciseKeywordRemoval({importPptx},keywordRemovalInput);
  const revisionRemovalFixture=metadataFixture();revisionRemovalFixture.add('core','<c:revision>1</c:revision>');const revisionRemovalInput=[...encodeMetadata(revisionRemovalFixture)],expectedRevisionRemoval=await exerciseRevisionRemoval({importPptx},revisionRemovalInput);
  const defaultRemovalFixture=metadataFixture();defaultRemovalFixture.add('core','<d:title>Title</d:title><d:creator>Author</d:creator><d:language>fr-FR</d:language><c:revision>7</c:revision>');const defaultRemovalInput=[...encodeMetadata(defaultRemovalFixture)],expectedDefaultRemoval=await exerciseDefaultRemoval({importPptx},defaultRemovalInput);
  const keywordRounds = await exerciseKeywordContent({ createPresentation, generatePptx, importPptx });
  for (const round of keywordRounds) {
    assert.deepEqual(round.warnings.map(w => w.code), ['keyword-content-flattened']);
    assert.deepEqual(round.keywords, ['前&后, a\rb']);
    assert.deepEqual(round.keywordContent, { language: 'zh', segments: [
      { kind: 'value', value: '前&后' }, { kind: 'text', value: ', ' },
      { kind: 'value', value: 'a\rb', language: 'en' }, { kind: 'value', value: '', language: '' },
    ] });
  }
  const keywordInputs = [false, true].map(strict => {
    const f = metadataFixture(strict);
    f.add('core', '<c:keywords xml:lang="zh"><c:value>一</c:value>, <c:value xml:lang="en">two</c:value></c:keywords>');
    return [...encodeMetadata(f)];
  });
  const keywordEdits = await Promise.all(keywordInputs.map(input => exerciseKeywordValueEdits({ importPptx }, input)));
  for (const rounds of keywordEdits) assert.deepEqual(rounds.map(r => r.changes[0].metadata.before), ['two', 'A & B', '']);
  const descriptive = await exerciseAdditionalProperties({ createPresentation, generatePptx, importPptx }, true);
  assert.equal(descriptive.before.manager, "张三");
  assert.equal(descriptive.before.templateName, "https://example.invalid/deck.potx");
  assert.equal(descriptive.after.manager, undefined);
  assert.equal(descriptive.after.company, "R&D");
  assert.equal(descriptive.after.templateName, "Next.potx");
  const additional = await exerciseAdditionalProperties({ createPresentation, generatePptx, importPptx });
  assert.equal(additional.before.identifier, '00007');
  assert.equal(additional.after.contentStatus, undefined);
  assert.equal(additional.after.lastPrintedAt, '2024-03-01T09:00:00.000Z');
  const expectedMixedDefaultAndCustom = await exerciseMixedDefaultAndCustom({ importPptx }, defaultRemovalInput);
  const companyInsertion = metadataFixture(); companyInsertion.add('extended', '<Manager>Sentinel</Manager>');
  const companyInsertionInput = [...encodeMetadata(companyInsertion)], expectedCompanyInsertion = await exerciseCompanyInsertion({ importPptx }, companyInsertionInput);
  const variants = metadataFixture(); variants.add('custom', custom(2, 'i1', '-128', 'name="Small"') + custom(3, 'ui2', '0', 'name="Unsigned"') + custom(4, 'r4', '1.25', 'name="Single"') + custom(5, 'bstr', 'original', 'name="Basic"') + custom(6, 'lpstr', 'original', 'name="Narrow"') + custom(7, 'date', '2020-02-03T04:05:06.120000+08:00', 'name="Date"') + custom(8, 'decimal', '1.25', 'name="Decimal"'));
  const variantInput = [...encodeMetadata(variants)], expectedVariants = await exerciseIntegerVariants({ importPptx }, variantInput);
  const escapedReservation = metadataFixture(); escapedReservation.add('custom', custom(2, 'vector', '<v:lpstr>x</v:lpstr>', 'name="_x0041_"') + custom(3, 'lpwstr', 'old', 'name="B"'));
  const escapedInput = [...encodeMetadata(escapedReservation)], expectedEscapedReservation = await exerciseEscapedReservation({ importPptx }, escapedInput);
  const collision = metadataFixture(); collision.add('custom', custom(2, 'lpwstr', 'first', 'name="_x005F_x0041_"') + custom(3, 'vector', '<v:lpstr>x</v:lpstr>', 'name="_x005f_x0041_"') + custom(4, 'lpwstr', 'a', 'name="A"') + custom(5, 'vector', '<v:lpstr>x</v:lpstr>', 'name="_x0041_"'));
  const collisionInput = [...encodeMetadata(collision)];
  const collisionSession = await importPptx(new Uint8Array(collisionInput), { projection: 'content' });
  const expectedCollision = { properties: collisionSession.document.metadata.customProperties, tiers: collisionSession.report.findings.filter(item => item.feature === 'metadata.custom-property').map(item => item.tier) };
  collisionSession.dispose();
  const combinedExact = metadataFixture(); combinedExact.add('custom', custom(2, 'cy', '1.2500', 'name="Currency"') + custom(3, 'decimal', '0.1', 'name="Decimal"'));
  const combinedExactInput = [...encodeMetadata(combinedExact)], expectedCombinedExact = await exerciseCombinedExact({ importPptx }, combinedExactInput);
  const decimalStructuralInput = [...encodeMetadata(metadataFixture())], expectedDecimalStructural = await exerciseExactDecimalStructural({ importPptx }, decimalStructuralInput);
  const decimalSave = metadataFixture(); decimalSave.add('custom', custom(2, 'decimal', ' +0001.2500 ', 'name="Decimal"') + custom(3, 'vector', '<v:lpstr>x</v:lpstr>', 'name="Opaque"'));
  const decimalSaveInput = [...encodeMetadata(decimalSave)], expectedDecimalSave = await exerciseExactDecimalSave({ importPptx }, decimalSaveInput);
  const mixedCurrency = metadataFixture(); mixedCurrency.add('core', '<d:title>Original</d:title>'); mixedCurrency.add('custom', custom(2, 'cy', '1.2500', 'name="Currency"') + custom(3, 'cy', '0.1000', 'name="Opaque"'));
  mixedCurrency.parts['deck/z.xml'] = mixedCurrency.p('sld', `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name="Root"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shape({ id: '2', txBox: true, text: body() })}</p:spTree></p:cSld>`, `xmlns:a="${mixedCurrency.A}" show="0"`);
  const mixedCurrencyInput = [...encodeMetadata(mixedCurrency)], expectedMixedCurrency = await exerciseMixedCurrency({ importPptx }, mixedCurrencyInput);
  const currencyInput = [...await readFile('tests/fixtures/custom-currency-source.pptx')];
  const titleInput = [...await readFile('tests/fixtures/authored-native-sections-powerpoint.pptx')];
  const expectedTitles = await inspectPptxPartTitles(new Uint8Array(titleInput));
  const expectedOpaque = await inspectPptxOpaqueCustomProperties(new Uint8Array(currencyInput));
  const expectedCurrencySave = await exerciseCurrencySave({ importPptx }, currencyInput);
  const nodeCurrencySession = await importPptx(new Uint8Array(currencyInput), { projection: 'content', customCurrencyProjection: 'exact-v1' });
  const expectedCurrencyProjection = nodeCurrencySession.document.metadata.customProperties;
  nodeCurrencySession.dispose();
  const currencyTexts = ['1.2500', '.1000', '-12.5000', '9007199254740993.9999', '1.0000\u2028'];
  const expectedCurrency = currencyTexts.map(assessPptxCurrencyText);
  const expectedCurrencyNumbers = currencyTexts.map(assessPptxCurrencyNumber);
  const browser = await chromium.launch(); t.after(() => browser.close());
  const page = await browser.newPage(), requests = [];
  await page.route('**/*', route => { requests.push(route.request().url()); return route.abort(); });
  const names = ['core', 'layout', 'pptx-exporter', 'pptx-parser'], imports = {}, globals = [];
  for (const name of names) {
    imports[`@pptkit/${name}`] = 'data:text/javascript;base64,' + Buffer.from(await readFile(`packages/${name}/dist/browser/index.js`, 'utf8')).toString('base64');
    globals.push(await readFile(`packages/${name}/dist/browser/global.js`, 'utf8'));
  }
  await page.setContent(`<script type="importmap">${JSON.stringify({ imports })}</script>`);
  for (const format of ['esm', 'global']) {
    if (format === 'global') for (const content of globals) await page.addScriptTag({ content });
    const actualEscapedReservation = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseEscapedReservation.toString(), input: escapedInput });
    assert.deepEqual(actualEscapedReservation, expectedEscapedReservation);
    const actualCollision = await page.evaluate(async ({ format, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      const session = await api.importPptx(new Uint8Array(input), { projection: 'content' });
      try { return { properties: session.document.metadata.customProperties, tiers: session.report.findings.filter(item => item.feature === 'metadata.custom-property').map(item => item.tier) }; } finally { session.dispose(); }
    }, { format, input: collisionInput });
    assert.deepEqual(actualCollision, expectedCollision);
    const actualMixedCurrency = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseMixedCurrency.toString(), input: mixedCurrencyInput });
    assert.deepEqual(actualMixedCurrency, expectedMixedCurrency);
    const actualCombinedExact = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCombinedExact.toString(), input: combinedExactInput });
    assert.deepEqual(actualCombinedExact, expectedCombinedExact);
    const actualDecimalStructural = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseExactDecimalStructural.toString(), input: decimalStructuralInput });
    assert.deepEqual(actualDecimalStructural, expectedDecimalStructural);
    const actualDecimalSave = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseExactDecimalSave.toString(), input: decimalSaveInput });
    assert.deepEqual(actualDecimalSave, expectedDecimalSave);
    const actualExactDecimal = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(name => import('@pptkit/' + name))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exerciseExactDecimal.toString() });
    assert.deepEqual(actualExactDecimal, expectedExactDecimal);
    const actualCurrencySave = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCurrencySave.toString(), input: currencyInput });
    assert.deepEqual(actualCurrencySave, expectedCurrencySave);
    const actualCurrencyProjection = await page.evaluate(async ({ format, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      const session = await api.importPptx(new Uint8Array(input), { projection: 'content', customCurrencyProjection: 'exact-v1' });
      try { return session.document.metadata.customProperties; } finally { session.dispose(); }
    }, { format, input: currencyInput });
    assert.deepEqual(actualCurrencyProjection, expectedCurrencyProjection);
    const actualTitles = await page.evaluate(async ({ format, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return api.inspectPptxPartTitles(new Uint8Array(input));
    }, { format, input: titleInput });
    assert.deepEqual(actualTitles, expectedTitles);
    const actualOpaque = await page.evaluate(async ({ format, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return api.inspectPptxOpaqueCustomProperties(new Uint8Array(input));
    }, { format, input: currencyInput });
    assert.deepEqual(actualOpaque, expectedOpaque);
    const actualCurrency = await page.evaluate(async ({ format, texts }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return texts.map(api.assessPptxCurrencyText);
    }, { format, texts: currencyTexts });
    assert.deepEqual(actualCurrency, expectedCurrency);
    const actualCurrencyNumbers = await page.evaluate(async ({ format, texts }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return texts.map(api.assessPptxCurrencyNumber);
    }, { format, texts: currencyTexts });
    assert.deepEqual(actualCurrencyNumbers, expectedCurrencyNumbers);
    const actual = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exercise.toString() });
    assert.deepEqual(actual, expected);
    const actualCreation = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exerciseCreation.toString() });
    assert.deepEqual(actualCreation, expectedCreation);
    const actualRevision = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exerciseRevision.toString() });
    assert.deepEqual(actualRevision, expectedRevision);
    const actualKeywords = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exerciseKeywords.toString() });
    assert.deepEqual(actualKeywords, expectedKeywords);
    const actualCompany = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', `return (${exercise})(api)`)(api);
    }, { format, exercise: exerciseCompany.toString() });
    assert.deepEqual(actualCompany, expectedCompany);
    const actualInsertion = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCoreInsertion.toString(), input: insertionInput });
    assert.deepEqual(actualInsertion, expectedInsertion);
    const actualReplace = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseSameValueReplacement.toString(), input: replaceInput });
    assert.deepEqual(actualReplace, expectedReplace);
    const actualKeywordRounds = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function(`return (${exercise})`)()(api);
    }, { format, exercise: exerciseKeywordContent.toString() });
    assert.deepEqual(actualKeywordRounds, keywordRounds);
    const actualKeywordEdits = await page.evaluate(async ({ format, exercise, inputs }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      const run = Function(`return (${exercise})`)();
      return Promise.all(inputs.map(input => run(api, input)));
    }, { format, exercise: exerciseKeywordValueEdits.toString(), inputs: keywordInputs });
    assert.deepEqual(actualKeywordEdits, keywordEdits);
    const [actualAdditional, actualDescriptive] = await page.evaluate(async ({ format, exercise }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      const run = Function(`return (${exercise})`)();
      return [await run(api), await run(api, true)];
    }, { format, exercise: exerciseAdditionalProperties.toString() });
    assert.deepEqual(actualDescriptive, descriptive);
    assert.deepEqual(actualAdditional, additional);
    const actualDates = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : Object.assign({}, ...await Promise.all(['core', 'pptx-exporter', 'pptx-parser'].map(n => import('@pptkit/' + n))));
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCoreDates.toString(), input: datesInput });
    assert.deepEqual(actualDates, expectedDates);
    const actualDateInsertion = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCoreDateInsertion.toString(), input: dateInsertionInput });
    assert.deepEqual(actualDateInsertion, expectedDateInsertion);
    const actualCoreCreation = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCoreCreation.toString(), input: coreCreationInput });
    assert.deepEqual(actualCoreCreation, expectedCoreCreation);
    const actualExtendedCreation = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseExtendedCreation.toString(), input: coreCreationInput });
    assert.deepEqual(actualExtendedCreation, expectedExtendedCreation);
    const actualRemoval=await page.evaluate(async ({format,exercise,input})=>{const api=format==='global'?PPTKit:await import('@pptkit/pptx-parser');return Function('api','input',`return (${exercise})(api, input)`)(api,input);},{format,exercise:exerciseMetadataRemoval.toString(),input:removeInput});
    assert.deepEqual(actualRemoval,expectedRemoval);
    const actualDateRemoval=await page.evaluate(async ({format,exercise,input})=>{const api=format==='global'?PPTKit:await import('@pptkit/pptx-parser');return Function('api','input',`return (${exercise})(api,input)`)(api,input);},{format,exercise:exerciseDateRemoval.toString(),input:datesInput});
    assert.deepEqual(actualDateRemoval,expectedDateRemoval);
    const actualKeywordRemoval=await page.evaluate(async ({format,exercise,input})=>{const api=format==='global'?PPTKit:await import('@pptkit/pptx-parser');return Function('api','input',`return (${exercise})(api,input)`)(api,input);},{format,exercise:exerciseKeywordRemoval.toString(),input:keywordRemovalInput});
    assert.deepEqual(actualKeywordRemoval,expectedKeywordRemoval);
    const actualRevisionRemoval=await page.evaluate(async ({format,exercise,input})=>{const api=format==='global'?PPTKit:await import('@pptkit/pptx-parser');return Function('api','input',`return (${exercise})(api,input)`)(api,input);},{format,exercise:exerciseRevisionRemoval.toString(),input:revisionRemovalInput});
    assert.deepEqual(actualRevisionRemoval,expectedRevisionRemoval);
    const actualDefaultRemoval=await page.evaluate(async ({format,exercise,input})=>{const api=format==='global'?PPTKit:await import('@pptkit/pptx-parser');return Function('api','input',`return (${exercise})(api,input)`)(api,input);},{format,exercise:exerciseDefaultRemoval.toString(),input:defaultRemovalInput});
    const actualMixedDefaultAndCustom = await page.evaluate(async ({format, exercise, input}) => { const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser'); return Function('api', 'input', `return (${exercise})(api,input)`)(api, input); }, { format, exercise: exerciseMixedDefaultAndCustom.toString(), input: defaultRemovalInput });
    assert.deepEqual(actualMixedDefaultAndCustom, expectedMixedDefaultAndCustom);
    assert.deepEqual(actualDefaultRemoval,expectedDefaultRemoval);
    const actualCompanyInsertion = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseCompanyInsertion.toString(), input: companyInsertionInput });
    assert.deepEqual(actualCompanyInsertion, expectedCompanyInsertion);
    const actualVariants = await page.evaluate(async ({ format, exercise, input }) => {
      const api = format === 'global' ? PPTKit : await import('@pptkit/pptx-parser');
      return Function('api', 'input', `return (${exercise})(api, input)`)(api, input);
    }, { format, exercise: exerciseIntegerVariants.toString(), input: variantInput });
    assert.deepEqual(actualVariants, expectedVariants);
  }
  assert.deepEqual(expected.saved, expected.bytes);
  assert.deepEqual(requests, []);
});

test('reproduce keyword controls, source edits and aggregate output for three Impress resaves', async () => {
  const fixture = name => readFile(`tests/fixtures/keyword-content-impress/${name}-0.pptx`);
  const cases = {
    plain: { keywords: ['alpha', 'beta'] },
    language: { keywordContent: { language: 'zh', segments: [{ kind: 'text', value: '中文' }] } },
    children: { keywordContent: { segments: [{ kind: 'value', value: '甲' }, { kind: 'value', language: 'en', value: 'two' }] } },
    control: { keywordContent: { language: 'zh', segments: [
      { kind: 'text', value: '前:' }, { kind: 'value', value: '设计' }, { kind: 'text', value: ', ' },
      { kind: 'value', value: 'design', language: 'en' }, { kind: 'text', value: ' / ' },
      { kind: 'value', value: 'reset', language: '' }, { kind: 'value', value: '', language: 'fr' }, { kind: 'text', value: '; end' },
    ] } },
  };
  for (const [name, fields] of Object.entries(cases)) {
    const deck = createPresentation({ metadata: { title: 'Keyword retention', author: 'PPTKit', revision: 7, ...fields } });
    deck.addSlide({ elements: [{ type: 'text', box: { x: 60, y: 80, width: 500, height: 90 }, content: 'Keyword retention' }] });
    const generated = await generatePptx(deck);
    assert.deepEqual(Buffer.from(generated.bytes), await fixture(name));
    assert.deepEqual(generated.warnings.map(w => w.code), name === 'plain' ? [] : ['keyword-content-compatibility']);
  }
  const control = await fixture('control'), edited = await fixture('edited');
  const session = await importPptx(control, { projection: 'content', metadataSaveProfile: 'keyword-values-v20' });
  try {
    const metadata = structuredClone(session.document.metadata);
    delete metadata.keywords;
    metadata.keywordContent.segments[3].value = 'R&D 中文';
    metadata.keywordContent.segments[6].value = 'fin';
    session.document.setMetadata(metadata);
    const plan = await session.prepareSave({ mode: 'edit' });
    assert.equal(plan.status, 'ready');
    assert.deepEqual(plan.plan.report.diagnostics.map(d => d.code), ['save-keyword-content-compatibility']);
    assert.deepEqual(plan.plan.report.losses, []);
    assert.deepEqual(Buffer.from((await session.save(plan.plan)).bytes), edited);
    const before = readGeneratedZip(control), after = readGeneratedZip(edited);
    assert.deepEqual([...before.keys()], [...after.keys()]);
    assert.deepEqual([...before.keys()].filter(k => !before.get(k).equals(after.get(k))), ['docProps/core.xml']);
    const flat = await generatePptx(session.document, { keywordMode: 'aggregate' });
    assert.deepEqual(Buffer.from(flat.bytes), await fixture('aggregate'));
  } finally { session.dispose(); }
  execFileSync('python3', ['scripts/research/verify-keyword-content-impress.py']);
});
