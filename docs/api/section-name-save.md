# Preserving native section names

The [CLI workflow](cli-save.md#native-section-names) uses `mixed-v2` for discovery, dry runs and batch saves.

Use the experimental Parser profile `sectionNameSaveProfile: "attribute-v1"` with content import and `sectionProjection: "collection-v2"`. This projection keeps legacy slide labels unset, so changing a section name does not also edit its member slides. Defaults and the `collection-v1` projection do not change.

```ts
import { importPptx } from "@pptkit/pptx-parser";

const session = await importPptx(inputBytes, {
  projection: "content",
  sectionProjection: "collection-v2",
  sectionNameSaveProfile: "attribute-v1",
});
try {
  const sections = session.document.sections ?? [];
  const target = sections.find(section => section.id === selectedSectionId);
  if (!target) throw new Error("Select an imported section.");
  session.document.setSections(sections.map(section =>
    section.id === target.id ? { ...section, name: "Updated title" } : section,
  ));
  const result = await session.prepareSave({ mode: "edit" });
  if (result.status !== "ready") throw new Error(JSON.stringify(result.report));
  const { bytes } = await session.save(result.plan);
  // Pass bytes to your download or file publication code.
} finally {
  session.dispose();
}
```

**Compatibility warning.** [PowerPoint 16.104](../testing/authored-native-sections.md#empty-absent-and-repeated-names) requested repair after two name attributes were removed. The preserved edit still writes exactly what you requested. Ready plans and save reports include a located warning per affected change under `diagnostics`. Removal produces `save-section-name-absent` and an explicit empty name produces `save-section-name-empty`. An explicit empty name opened without repair but was rewritten to a localized title. Choose a nonempty name when the displayed text must survive. Exact no-op saves never normalize source names.

A string inserts or replaces the unqualified `name` attribute, `""` sets an explicit empty name, and `undefined` removes it. Names may repeat. A section with no member slides can still be renamed. The bounded source profile requires a GUID and the direct native extension ancestry in raw and effective XML. Missing GUIDs and wrapped sources are not writable. Eligibility is reported as `section.native-name` / `edit-save`. A named change report records the raw element and GUID, with absent attributes omitted from `sectionName.before` or `sectionName.after`. Eligibility is not a guarantee that package guards, budgets or the complete candidate will pass.

The writer preserves slide membership, section order, GUIDs, nested unknown markup and every unrelated package payload. Parser checks source closure, rebinds changed names by source identity, and compares the entire reimported normalized document to the requested snapshot. It can combine a rename with a compatible `editSaveProfile` text replacement in one transaction. Section structure changes, slide-label changes and legacy collection modes remain blocked. An unchanged document still supports exact no-op save.

## Mixed edits

Use `sectionNameSaveProfile: "mixed-v2"` with the same content and collection settings to add any combination of the following options.

- `firstSlideNumberSaveProfile: "attribute-v2"` permits inserting, replacing or clearing the [starting number](first-slide-number-save.md).
- `slideVisibilitySaveProfile: "attribute-v1"` enables bound slide visibility changes.
- `metadataSaveProfile` enables the selected core and extended document property operations.
- `editSaveProfile` enables bound text runs under v1, v2 or v3.

Each option retains its own eligibility rules. The original section profile still rejects numbering, visibility and metadata. Mixed edits exclude table property profiles, custom properties, drawing attributes, chart edits and picture replacements. A rejected change blocks the entire save. Both presentation attributes count against the change limit even though they share a single output part. [Three PowerPoint 16.104 reopens](../testing/authored-native-sections.md#mixed-section-edits-in-powerpoint) retained all five edit types on a Transitional file, including the empty section’s new name and the cleared number declaration.

This is a source save, not fresh export or a claim that every application preserves absent, empty or duplicate names. Automated tests cover both dialects and three successive reopens in Node and Chromium (ESM and global), including exact ZIP payload comparisons and stale/invalid edit controls.

## Moving section boundaries

Use `sectionSaveProfile: "boundaries-v1"` in a `collection-v2` content import. It includes the same name and companion edits as [mixed-v2](#mixed-edits). Omit `sectionNameSaveProfile`. The CLI uses a [separate boundary manifest](cli-save.md#native-section-boundaries) for membership changes.

The following example moves the last slide of the first section to the beginning of the second. Empty sections keep their identities.

```ts
import { importPptx } from "@pptkit/pptx-parser";

const session = await importPptx(bytes, {
  projection: "content",
  sectionProjection: "collection-v2",
  sectionSaveProfile: "boundaries-v1",
});
try {
  const [first, second, ...rest] = session.document.sections ?? [];
  const last = first?.slideIds.at(-1);
  if (!first || !second || !last) throw new Error("Select two sections with a slide to move.");
  session.document.setSections([
    { ...first, slideIds: first.slideIds.slice(0, -1) },
    { ...second, slideIds: [last, ...second.slideIds] },
    ...rest,
  ]);
  const prepared = await session.prepareSave({ mode: "edit" });
  if (prepared.status !== "ready") throw new Error(JSON.stringify(prepared.report));
  const saved = await session.save(prepared.plan);
  // Use saved.bytes for publication.
} finally {
  session.dispose();
}
```

Look for `section.native-membership` findings with operation `edit-save` and tier `editable`. The entire source must be a direct GUID-bound collection covering every slide once in presentation order. The direct member lists must share one namespace prefix with their references. Each reference must be an empty element with only its numeric ID attribute. Additional elements, comments or processing instructions inside the member lists prevent boundary binding. Unsupported sources can still use eligible name changes and unchanged no-op saves.

Keep the original section IDs, section order, slide order and complete contiguous coverage. A section can gain or lose all of its slides. Adding, deleting or reordering sections or slides blocks the transaction. Each changed list counts once toward `maxSaveChanges`. A `structure` change reports its original list element, source GUID and `sectionMembership.before` and `after` arrays of Core slide IDs. Reports identify the source even when moving references shifts later XML element indices. All edits share one plan and one validation budget.
