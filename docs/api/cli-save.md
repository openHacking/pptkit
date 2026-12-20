# CLI create-only PPTX save

`pptkit save source.pptx destination.pptx --mode no-op [--json]` captures a bounded regular-file input, imports its structure using the public Parser API, prepares an original-byte no-op plan and publishes it through `@pptkit/pptx-parser/node` in `create` mode. The destination must be a new name. An existing symlink also occupies the name. Both paths may be relative to the execution cwd, and `--` terminates option parsing. The source may be a symlink to a regular file under the same rules as [CLI inspection](cli-inspection.md).

## Verified rebuild

```sh
pptkit save source.pptx rebuilt.pptx --mode rebuild --dry-run --json
pptkit save source.pptx rebuilt.pptx --mode rebuild --accept-rebuild "$reviewed_sha256" --json
```

Rebuild regenerates the captured source using the [Parser rebuild profile](import-session.md#save-workflow). CLI enables the native section collection, [additional core properties](core-metadata-save.md#additional-core-properties), [manager and template name](#manager-and-template-name), exact decimal custom properties, native page-number and date/time fields, and the bounded embedded PCM WAVE and MP4 projections. To review eligible omissions and diagnostics, run the first command and inspect `report.losses` and `report.diagnostics`. A ready plan with losses includes a lowercase `approvalSha256` in the JSON envelope and shows the corresponding option in human-readable output. Set `reviewed_sha256` to that value after reviewing the complete loss list. A ready plan with an empty loss list can be published by running the second command without `--accept-rebuild`.

Publishing prepares the current source again. The approval digest covers the captured source bytes, exact output bytes and complete ordered loss records, excluding the Parser's process-local loss IDs. The destination path is independent of the digest, so a failed create can be retried at a new path. After digest verification, CLI passes the current plan and its current loss IDs through the same create-only file adapter. Parser owns projection, candidate verification and publication guards. The rebuild command accepts no edit manifests and uses the captured local source and embedded resources.

For [older PPTKit files with missing section names](../testing/authored-native-sections.md#rebuilding-an-older-pptkit-file), inspect each `rebuild.section-name-materialized` loss before approving. The CLI writes an explicit empty name. PowerPoint may localize it on save. To choose a stable display name or retain unrelated source markup, use [native section name edits](#native-section-names) on eligible GUID-bound targets. A blocked rebuild grants no edit permission.

Dry run returns 0 for a ready plan and 1 for a blocked plan. Publishing with a blocked plan or missing, stale or surplus approval returns 3. Missing and mismatched approval use `rebuild-approval-required` and `rebuild-approval-mismatch`. Invalid option syntax returns 2, resource limits return 4 and cancellation returns 130. A successful publish reports `semantic-rebuild` assurance and the accepted losses. If the report exceeds the output bound after publication, the committed summary retains the loss count. Native application verification is outside this command's scope.

## Table margins and dimensions

```sh
pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --json
```

Copy the `version` and `sourceSha256` from `tableEditCandidates`. Copy each selected target into `edits` and supply its `replacementEmu`. The following example resizes one column and its matching frame, and changes a direct cell inset.

```json
{
  "version": "pptkit-table-edits-v1",
  "sourceSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "edits": [
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "size", "axis": "width", "index": 1 }, "expectedEmu": 762000, "replacementEmu": 889000 },
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "size", "axis": "width" }, "expectedEmu": 1270000, "replacementEmu": 1397000 },
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "margin", "rowIndex": 0, "cellIndex": 0, "side": "left" }, "expectedEmu": 12700, "replacementEmu": 38100 }
  ]
}
```

The size axis `width` indexes columns and `height` indexes rows. Omitting the track index selects the corresponding frame dimension. Margin indices select the zero-based Core row and compact anchor cell. Each raw attribute location appears in `report.tableScalarSources`. Candidates list bound attributes and values, while dry run checks source ownership, topology, references, combined grid totals and the reopened candidate. `--text-edits` can join the transaction with a v3 manifest for the same source. [Parser table preservation](table-text-save.md#existing-table-grid-dimensions).

Publishing requires a new destination and re-prepares the whole candidate from the captured source. Stale hashes or expected values, duplicate targets, unbound changes and rejected Parser plans block publication. Native application checks remain separate.

## Table text layout and fills

Use `--table-values-v2` to discover existing direct vertical alignment, text direction, literal RGB and explicit alpha alongside the v1 margin and size targets.

```sh
pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v2 --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --json
```

Copy `version` and `sourceSha256` from `tableEditCandidates`. Copy the selected targets into `edits`, using `replacement` for text layout and fill and `replacementEmu` for the original margin and size fields. Style field indices identify the zero-based row and compact anchor cell.

```json
{
  "version": "pptkit-table-edits-v2",
  "sourceSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "edits": [
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "text-layout", "rowIndex": 0, "cellIndex": 0, "property": "verticalAlign" }, "expected": "top", "replacement": "middle" },
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "fill", "rowIndex": 0, "cellIndex": 0, "property": "color" }, "expected": "AABBCC", "replacement": "1166DD" },
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "fill", "rowIndex": 0, "cellIndex": 0, "property": "opacity" }, "expected": 0.5, "replacement": 0.35 }
  ]
}
```

For `kind: "text-layout"`, select `verticalAlign` or `textDirection` and use the values in the [Parser text layout contract](table-text-save.md#existing-direct-cell-text-layout). For `kind: "fill"`, use uppercase six-digit RGB for `color`, or a number from 0 to 1 for `opacity`. Existing opacity targets must round-trip through their source percentage representation. Style source locations appear in `report.tableCellTextLayoutSources` and `report.tableCellFillSources`. Inherited properties, missing alpha and unsupported paint declarations have no direct style target. [Parser fill contract](table-text-save.md#existing-direct-rgb-cell-fills).

A v2 manifest can mix style, margin and size edits and join a v3 `--text-edits` manifest. Dry run and create-only publication use the same Parser transaction and guards. The original `--table-values` flag continues to emit the v1 manifest and EMU fields.

## Table border widths

Choose `--table-values-v3` for the v2 targets plus [direct and merged cell widths](table-text-save.md#merged-cell-border-widths). Choose only one table discovery flag per invocation. Existing v1 and v2 manifests retain their original fields.

```sh
pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v3 --json
pptkit save source.pptx edited.pptx --mode edit --table-edits borders.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --table-edits borders.json --json
```

Copy the version, digest and selected targets from `tableEditCandidates`. Keep the reported `side`. A uniform stroke has one target with `side: "all"`. Separate borders have individual `left`, `right`, `top` or `bottom` targets. Widths use integers from 0 through 20,116,800 EMUs, with 12,700 EMUs per point. A width change preserves the existing line paint, including no-fill lines.

```json
{
  "version": "pptkit-table-edits-v3",
  "sourceSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "edits": [
    { "slideId": "slide-id", "elementId": "table-id", "field": { "kind": "border-width", "rowIndex": 0, "cellIndex": 0, "side": "all" }, "expectedEmu": 12700, "replacementEmu": 25400 }
  ]
}
```

Row and compact cell indices address the logical anchor. A single edit may update several perimeter segments and matching anchor declarations. Inspect `report.tableCellBorderWidthSources` for those physical locations. Source-only details such as `segmentIndex`, `uniform` and `mergedAnchor` are rejected in manifests. Widths can share a transaction with dimensions, insets, fills, text layout and v3 text edits. Dry run checks the whole transaction, including changes that would collapse distinct edges into one stroke.

## Shared table border widths

Choose `--table-values-v4` to edit a complete shared edge with one manifest entry. This version uses [Parser shared-v3](table-text-save.md#shared-merged-border-widths). Existing flags and manifests keep their scopes. In v4, ordinary widths still use `border-width`. A grouped edge appears once as `shared-border-width` and its individual owners are unavailable as separate targets.

```sh
pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v4 --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --json
```

Copy the digest, version and target from `tableEditCandidates` and add a positive integer `replacementEmu` up to 20,116,800. This example edits the [PowerPoint right-edge sample](../../tests/fixtures/table-border-powerpoint-right.pptx) from 2.25 to 4.5 pt.

```json
{
  "version": "pptkit-table-edits-v4",
  "sourceSha256": "4704708a5790a3479d8f89d66acd24324238637675b6d26dbaada41e8629e531",
  "edits": [{
    "slideId": "source-slide-257",
    "elementId": "source-slide-257-object-2",
    "field": { "kind": "shared-border-width", "rowIndex": 0, "cellIndex": 0, "side": "right" },
    "expectedEmu": 28575,
    "replacementEmu": 57150
  }]
}
```

The row and compact cell index identify the merged anchor. Only `bottom` and `right` can be grouped. The expected value comes from the anchor and facing cells. Continuation XML can still contain [several older widths](table-text-save.md#unequal-continuations-after-an-anchor-edit). The captured file digest covers those declarations. Do not include a span, member list or physical source coordinates. Parser supplies all group members on each import.

For an edge spanning N cells, a changed width produces N + 1 logical changes and updates 2N + 1 physical attributes together. This example produces three changes and updates five widths. Inspect the new file before editing again. A stale baseline, duplicate target or attempt to address a single grouped owner blocks the entire batch, including unrelated edits. Shared widths can be combined with other v4 fields and a v3 text manifest.

## Individual table border segments

Use `--table-values-v5` to discover [matched perimeter segments](table-text-save.md#individual-merged-border-segments) alongside shared widths. Larger reports may require a higher output limit.

```sh
pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v5 --max-output-bytes 4000000 --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --table-edits table.json --json
```

Copy the version, source digest and selected targets from `tableEditCandidates`. The following manifest changes just the upper right segment of the [two-slide fixture](../../tests/fixtures/table-borders.mjs) from 4 pt to 8 pt.

```json
{
  "version": "pptkit-table-edits-v5",
  "sourceSha256": "ca97a635d130fb2369ff832883feac76834e5e525dea8824ceae36a6be6f4e27",
  "edits": [{
    "slideId": "source-slide-256",
    "elementId": "source-slide-256-object-2",
    "field": { "kind": "segment-border-width", "rowIndex": 1, "cellIndex": 1, "side": "right", "index": 0 },
    "expectedEmu": 50800,
    "replacementEmu": 101600
  }]
}
```

The row and compact cell identify the merged anchor. Count segments from zero in physical grid order, including gaps. Each segment appears once. Its facing cell cannot be edited separately in v5. Duplicate targets, stale values and unsupported coordinates prevent publication of the entire batch. Widths must be positive integers up to 20,116,800 EMUs. If all strokes on a side become identical, Parser can [validate a uniform border](table-text-save.md#equalizing-segment-widths). Inspect the output again before the next edit. A two-row merge with a complete right edge, for example, can now expose one `shared-border-width` target in place of two `segment-border-width` targets. Reusing an old segment with the new digest fails with `table-edits-target-unbound` when that segment is no longer present.

## Segment colors

Run `pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v6 --max-output-bytes 4000000 --json`. The v6 manifest includes v5 targets and one color target per [eligible segment](table-text-save.md#segment-colors). Copy the digest, IDs, field and expected value from inspection. This example changes the first segment of the right edge from green to orange.

```json
{
  "version": "pptkit-table-edits-v6",
  "sourceSha256": "ca97a635d130fb2369ff832883feac76834e5e525dea8824ceae36a6be6f4e27",
  "edits": [{
    "slideId": "source-slide-256",
    "elementId": "source-slide-256-object-2",
    "field": { "kind": "segment-border-color", "rowIndex": 1, "cellIndex": 1, "side": "right", "index": 0 },
    "expected": "00AA00",
    "replacement": "FF9900"
  }]
}
```

Use six uppercase hexadecimal digits without a leading hash. A separate width edit can address the same segment. Save with the commands above and inspect the result before editing again. A complete edge with identical strokes can lose its individual targets.

## Complete merged edge colors

Run `pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v7 --max-output-bytes 4000000 --json`. Version 7 includes v6 targets and one `edge-border-color` per [eligible merged side](table-text-save.md#complete-merged-edge-colors). The field identifies the merged cell by compact indices. Omit the segment index. Use the displayed baseline from inspection, even if the source contains older perimeter colors.

```json
{
  "version": "pptkit-table-edits-v7",
  "sourceSha256": "d354904bf38a133858469677361a48bbc32a232bd1ab3c042d73dc54dc0c72c7",
  "edits": [{
    "slideId": "source-slide-256",
    "elementId": "source-slide-256-object-2",
    "field": { "kind": "edge-border-color", "rowIndex": 1, "cellIndex": 1, "side": "top" },
    "expected": "2266CC",
    "replacement": "B01562"
  }]
}
```

Save the manifest as `table.json` and run `pptkit save source.pptx recolored.pptx --mode edit --table-edits table.json --dry-run --json`. Remove `--dry-run` to publish. One edit can update several cells. Inspect again after a segment merge. Old segment addresses can become unavailable.

## Uniform merged perimeter colors

Use `pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v8 --max-output-bytes 4000000 --json`. Version 8 retains v7 targets and adds `side: "all"` for a [uniform merged perimeter](table-text-save.md#uniform-merged-perimeter-colors). Copy the emitted target, version and source digest. An example from the [PowerPoint round trip](../planning/execution-record.md#recoloring-a-uniform-merged-perimeter) follows.

```json
{
  "version": "pptkit-table-edits-v8",
  "sourceSha256": "74177261c88be81cc84379a405daacbfa01f9c523e2338afa928ea858abcc203",
  "edits": [{
    "slideId": "source-slide-256",
    "elementId": "source-slide-256-object-2",
    "field": { "kind": "edge-border-color", "rowIndex": 1, "cellIndex": 1, "side": "all" },
    "expected": "2266CC",
    "replacement": "DD1155"
  }]
}
```

Use the same dry run and save commands as for complete edges. One edit updates the shared stroke and all matching neighboring sides. Individual sides of this perimeter have no separate color target. A stale baseline or unavailable target prevents publication of the batch.

## Adjacent merged borders

Run `pptkit inspect source.pptx --projection content --edit-save-profile text-runs-v3 --table-values-v9 --max-output-bytes 4000000 --json`. Copy the returned version `pptkit-table-edits-v9`, source digest and selected targets into the edits manifest. Each [shared group](table-text-save.md#adjacent-merged-borders) has one address at the first cell above or to the left. Use the exact returned field and baseline.

For `shared-border-width`, keep `expectedEmu` and add a positive `replacementEmu`. For `edge-border-color`, keep `expected` and add a six-digit RGB `replacement`. Either or both can be supplied. Run `pptkit save source.pptx out.pptx --mode edit --table-edits edits.json --dry-run --json` to see all affected logical owners, then omit `--dry-run` to write. Version 9 withholds individual writes on these boundaries. When PowerPoint suppresses trailing copies on one side, the same group targets cover the remaining visible lines and preserve the zero-width copies. Reinspect the saved file before another edit.

## Native section boundaries

Use [boundary preservation](section-name-save.md#moving-section-boundaries) to move slides between existing sections without changing presentation order. Inspect the source first.

```sh
pptkit inspect source.pptx --projection content --section-boundary-values --json
```

Copy `version` and `sourceSha256` from `sectionBoundaryEditCandidates`. For each affected section copy its exact `sectionGuid` and `expected` array from `targets`, then provide the complete new list in `replacement`. Use the numeric source slide IDs shown by inspection. Page numbers and Core slide IDs are different identifiers. The following `boundaries.json` moves the first slide of the [sample file](../../tests/fixtures/authored-native-sections-powerpoint.pptx) into its empty second section.

```json
{
  "version": "pptkit-section-boundary-edits-v1",
  "sourceSha256": "c9917f74ae175e53bb383442b56536b36d46400d58dd557bba305881cc819189",
  "edits": [
    {
      "sectionGuid": "{FAB7F38F-4347-8A71-BA1E-92B419C6FFB6}",
      "expected": [256],
      "replacement": []
    },
    {
      "sectionGuid": "{904FEFB3-D01C-82AE-B51E-1AEA66183C25}",
      "expected": [],
      "replacement": [256]
    }
  ]
}
```

```sh
pptkit save source.pptx edited.pptx --mode edit --section-boundary-edits boundaries.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --section-boundary-edits boundaries.json --json
```

The UTF-8 manifest accepts 1–10,000 unique section targets in any order. Omitted sections keep their members. Reading all resulting lists in original section order must yield every original slide exactly once in presentation order. Invalid IDs, stale baselines, missing targets, duplicate assignments and reordering stop the entire save before publication. A changed list appears in `report.changes` with its source GUID and `sectionMembership` arrays expressed as Core slide IDs. Reinspect the new file before another edit.

You can include `--section-name-edits`, `--text-edits`, `--visibility-edits`, `--metadata-edits` and `--first-slide-number` in the same transaction. Each manifest binds to the same input digest. The existing name manifest accepts names only.

## Merging sections

Add `--section-removals` to boundary inspection for the [merge profile](section-name-save.md#merging-sections).

```sh
pptkit inspect source.pptx --projection content --section-boundary-values --section-removals --json
```

Copy the returned version `pptkit-section-boundary-edits-v2` and digest into the [boundary manifest](#native-section-boundaries). A target listed in `removableSectionGuids` accepts `replacement: null` to remove the section. An empty array keeps an empty section. Keep the original `expected` array in both cases. The v1 manifest rejects null replacements.

For the preceding sample, switch the version to v2 and change the first replacement from `[]` to `null`. Keep the second replacement as `[256]`. This merges the first section into the second. Use the same `--section-boundary-edits` dry run and save commands. Never rename and remove the same GUID together. At least one section must survive. References or opaque content can still block preparation even when the section was listed as removable.

## Splitting sections

Start with the [two-slide source](../../tests/fixtures/section-impress/merge1-0.pptx) as `source.pptx` and the [matching plan](../../tests/fixtures/section-splits/plan-1.json) as `plan.json`. This moves slide 257 into a new trailing section.

```sh
pptkit inspect source.pptx --projection content --section-boundary-values --section-additions --json
pptkit save source.pptx edited.pptx --mode edit --section-boundary-edits plan.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --section-boundary-edits plan.json --json
```

Use the returned `pptkit-section-boundary-edits-v3` version and digest when `canInsert` is true. Supply the v2 `edits` array (possibly empty) and a nonempty `additions` array. Each addition supplies a unique zero-based final `index`, a new Core `id`, a nonempty `name` and ordered numeric source `slideIds`. The combined limit is 10,000 entries. The [empty-section plan](../../tests/fixtures/section-splits/plan-2.json) shows how final indices work independently of array order. The [mixed plan](../../tests/fixtures/section-splits/plan-3.json) removes two sections and inserts one. Each plan needs its own exact input. See the [Impress sequence](../testing/authored-native-sections.md#splitting-sections-in-impress) and [SDK constraints](section-name-save.md#splitting-sections).

## Native section names

Use the [section name preservation profile](section-name-save.md) to rename existing native sections, including sections with no slides. First inspect the captured source.

```sh
pptkit inspect source.pptx --projection content --section-name-values --json
```

Copy `version` and `sourceSha256` from `sectionNameEditCandidates`. Select one or more entries from `targets`, copy each exact `sectionGuid` and `expected` into `edits`, then supply a `replacement`. This example renames the empty section in the [PowerPoint fixture](../../tests/fixtures/authored-native-sections-powerpoint.pptx).

```json
{
  "version": "pptkit-section-name-edits-v1",
  "sourceSha256": "c9917f74ae175e53bb383442b56536b36d46400d58dd557bba305881cc819189",
  "edits": [
    {
      "sectionGuid": "{904FEFB3-D01C-82AE-B51E-1AEA66183C25}",
      "expected": "Empty",
      "replacement": "R&D 研发"
    }
  ]
}
```

```sh
pptkit save source.pptx edited.pptx --mode edit --section-name-edits sections.json --dry-run --json
pptkit save source.pptx edited.pptx --mode edit --section-name-edits sections.json --json
```

**PowerPoint compatibility.** Use a nonempty string to avoid repair or localized replacement. The [native experiment](../testing/authored-native-sections.md#empty-absent-and-repeated-names) triggered repair after removal. Dry runs and committed reports expose [section name diagnostics](section-name-save.md). If the output limit cannot accommodate the warnings even without detailed changes, publication stops.

In either field, `null` means the name attribute is absent and `""` means an explicit empty name. Repeated names are allowed. Copy GUIDs exactly, including braces and letter case. The UTF-8 manifest accepts 1–10,000 distinct targets. A stale digest or baseline, unknown key, duplicate target or unbound section rejects the batch. Inspect again after each save.

You can add `--text-edits` (v1–v3), `--visibility-edits`, `--metadata-edits` and `--first-slide-number` (0–9999 or `clear`) in one save. For example, add `--first-slide-number 17` to both commands above to start numbering at 17 while renaming sections. All manifests must match the same captured source. The CLI validates the entire candidate before publication. This operation leaves GUIDs, member slides, section order and legacy slide labels unchanged.

## Other preservation edits

`pptkit save source.pptx destination.pptx --mode edit --first-slide-number 17 --json` sets the starting number through the existing [attribute-v2 preservation profile](first-slide-number-save.md). The value is a canonical decimal integer from 0 to 9999, or `clear` to remove the declaration. An absent declaration and explicit `1` are distinct; attempting an unchanged edit returns `save-edit-no-changes` and creates no destination. Parser guards, source closure and candidate validation remain authoritative; blocked plans report their first diagnostic and do not publish a file.

`pptkit save source.pptx destination.pptx --mode edit --text-edits edits.json --json` applies an explicit batch of existing text-run character replacements through [text-runs-v1](text-edit-save.md). The UTF-8 manifest has this shape:

```json
{
  "version": "pptkit-text-edits-v1",
  "sourceSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "edits": [
    { "slideId": "slide-id", "elementId": "text-id", "paragraphIndex": 0, "runIndex": 0, "expected": "Old text", "replacement": "New text" }
  ]
}
```

Use `inspect --projection content --edit-save-profile text-runs-v1 --text-values --json` to obtain the captured source SHA-256, source-bound run identities and current expected text. The hash in this example is a placeholder. The manifest must have 1–10,000 unique targets, an exact lowercase source hash, zero-based safe integer indices, and an exact expected string for each current run. Unknown fields and stale hashes reject. V1 supports existing text boxes at the slide root or inside imported groups. Each target must have exactly one bound Parser source record and an unambiguous imported owner. Multiple edits within one group are staged in one cloned root; all targets are checked before replacements are applied. Parser's whole-plan guards, closure inspection and candidate reprojection still decide whether the batch is saveable; a bound record alone is not permission. Any blocked or invalid batch creates no destination. Source and each manifest are separately bounded by `--max-input-bytes`. The report's `inputs` includes source and manifest hashes; successful changes may include the original and replacement text. This operation is synchronous while staging and checks cancellation between targets, but cannot preempt an individual synchronous clone or Core replacement.

`--text-values` adds `textEditCandidates` to the inspect JSON envelope, with the corresponding manifest `version`, `sourceSha256`, an ordered `targets` array and `unboundCount`. Each target contains the fields needed for that profile plus `expected`, but no `replacement`: select targets, add replacements and place them in the manifest's `edits` array. Unmapped runs are counted and remain in the ordinary source report, but are not candidates. Ambiguous or inconsistent bound identities fail rather than being silently dropped. This opt-in exposes document text in stdout; default inspection remains unchanged. Candidate listing does not run save guards or guarantee a subsequent save, and reports over `--max-output-bytes` fail without partial results. The flag requires JSON content inspection with an explicit text profile and cannot be combined with the capability view.

For the separate [text-runs-v2](text-owner-save.md) scope, use `version: "pptkit-text-edits-v2"` and specify `owner` on every edit: `"text-box"` or `"shape-text"` with `elementId`, or `"notes"` without `elementId`. Use `inspect --projection content --edit-save-profile text-runs-v2 --json` for drawing `textRuns` and the separate `notesTextRuns` identities. A single batch may combine existing bound text boxes, mapped shape text and direct notes-body runs, including mapped groups; wrong owners, unmapped or ambiguous sources, and a notes edit carrying an element ID reject. V1's manifest shape and profile are unchanged.

Use `version: "pptkit-text-edits-v3"` for the [table-cell character profile](table-text-save.md). It includes V2 owners and adds `owner: "table-cell"` with `elementId`, `rowIndex`, `cellIndex` and `columnIndex`, in addition to the paragraph/run indices and expected/replacement strings. Obtain these from `tableTextRuns` using `inspect --projection content --edit-save-profile text-runs-v3 --json`. `cellIndex` is the compact Core anchor index and `columnIndex` is the physical source grid column; both must match the same binding, including after merges. Tables nested in mapped groups are supported. Covered cells, wrong physical columns, missing/ambiguous bindings and unsupported ranges reject the batch. Cell styles, grid/merge changes, dynamic fields, structural edits and inferred inheritance remain unsupported. V1 and V2 do not gain table permission.

`--chart-edits charts.json` admits the separate [existing chart numeric profile](chart-value-save.md). Its manifest uses `version: "pptkit-chart-edits-v1"`, the captured `sourceSha256`, and 1–10,000 `edits` with `slideId`, `elementId`, `seriesIndex`, `pointIndex`, `expected` and `replacement`. The last two are **canonical finite numeric strings**, as produced by JavaScript's `String(number)`, with `"-0"` retained separately from `"0"`; noncanonical spellings such as `"1e3"`, non-finite numbers and JSON numeric values reject. Use `inspect --projection content --chart-edit-save-profile existing-values-v1 --chart-values --json` to obtain the matching `chartEditCandidates` with expected values; choose targets and add replacements. Unmapped values are counted, ambiguous identities fail and the full report must fit the output budget. Fixed axis ranges are not recalculated and may clip changed values.

When scatter-coordinate bindings are present, the same inspection also returns `chartEditCandidatesV2` with `version: "pptkit-chart-edits-v2"`. Its scatter targets add `coordinate: "x"` or `"y"`; category-chart targets omit that field. Use the v2 version, source hash and selected targets to construct a v2 `--chart-edits` manifest. X and Y at the same point are distinct targets and may be edited together with category values in one transaction. Sparse or otherwise unbound source coordinates remain excluded and count as unbound. The v1 candidates and manifest retain their previous behavior.

For the opt-in sparse-scatter profile, inspect with `--chart-edit-save-profile existing-values-v2 --chart-values --json`. This produces `chartEditCandidatesV3` for the v3 manifest instead of the v1/v2 candidate fields. V3 retains the same coordinate fields and numeric-string rules, and selects Parser's `existing-values-v2` during save. Existing nonblank coordinates are eligible only when sparse cache and workbook values agree, including blank positions; blanks themselves cannot be inserted, removed or edited. V1 and v2 manifests continue to select the v1 Parser profile and cannot be used to bypass these restrictions.

For dense bubble and column/line combination charts, use `inspect --projection content --chart-edit-save-profile existing-values-v3 --chart-values --json`. The output field `chartEditCandidatesV4` uses `version: "pptkit-chart-edits-v4"` and reports separate `coordinate: "x"`, `"y"` and `"size"` targets for bubbles. Combination targets omit `coordinate` and identify the column or line series by its global `seriesIndex`. Copy the selected targets into `edits`, add canonical numeric `replacement` strings, and pass the manifest to `save --mode edit --chart-edits`. Size replacements must be strictly positive. V4 selects Parser's `existing-values-v3`; V1–V3 retain their original behavior. Sources without matching cache and workbook cells yield unbound targets.

For supported category labels, inspect with `--chart-edit-save-profile existing-values-and-labels-v4 --chart-values --json`. `chartEditCandidatesV5` uses `pptkit-chart-edits-v5`: category targets carry `kind: "category"`, `slideId`, `elementId`, `categoryIndex` and the exact expected text. Copy targets into `edits` and add a nonempty string `replacement`; numeric targets keep the v4 format and may be included in the same manifest. The source SHA-256 and expected values protect against stale targets. Unsupported source bindings are omitted and counted in `unboundCount`; save rejects a stale, duplicate or unbound target without producing a partial output. See [chart source-save limits](chart-value-save.md).

For supported series names, inspect with `--chart-edit-save-profile existing-values-and-series-names-v5 --chart-values --json`. The `chartEditCandidatesV6` field uses `pptkit-chart-edits-v6` and adds `kind: "series-name"` targets identified by `slideId`, `elementId` and `seriesIndex`. Copy a target into `edits` and add a nonempty string `replacement`. V6 also accepts v5 category and numeric targets in the same transaction. Expected text and source SHA-256 must match; duplicate, missing, ambiguous or unbound targets are rejected without an output file.


In `--mode edit`, `--chart-edits`, `--text-edits` and `--first-slide-number` can be combined in one plan. Each manifest must match the same captured source hash. All requested modifications are staged before Parser preparation; any invalid target, unsupported combination, source-closure issue or candidate failure blocks the entire publication. The command creates a new file only and does not advance or overwrite the original source.

`--description-edits descriptions.json` edits directly bound slide-object descriptions. First run `inspect source.pptx --projection content --description-values --json`; its `descriptionEditCandidates` contains the manifest version, source SHA-256, eligible targets and `unboundCount`. Copy selected targets into `edits` and add `replacement` to each. Both `expected` and `replacement` are strings or `null`: `null` means the attribute is absent, while `""` means an explicitly empty description. The manifest requires 1–10,000 unique targets, exact source hash and expected values; unknown fields, ambiguous or unbound identities and stale values reject before publication. Groups and their nested objects are supported when directly bound. Candidate enumeration does not grant save authority: Parser guards and candidate validation remain decisive.

Description edits can be combined with `--text-edits`, `--chart-edits` and `--first-slide-number` in one plan. A combined text manifest must use `pptkit-text-edits-v3`; description-only commands also use the Parser's `mixed-v5` profile. For simultaneous candidate inspection, add `--edit-save-profile text-runs-v3 --text-values` and/or `--chart-edit-save-profile existing-values-v1 --chart-values`. `--description-values` requires JSON content inspection and cannot be combined with capabilities, picture-source, diagram or older text profiles. Descriptions appear in stdout and reports when requested. Picture replacement cannot be combined with description edits. The result is scoped preservation, not a native application verification.

`--name-edits names.json` accepts a `pptkit-name-edits-v1` manifest with `sourceSha256` and `edits`, each containing `slideId`, `elementId`, `expected` and `replacement`. Both values must be strings: an empty string is an explicit name and `null` is invalid. Obtain bound candidates from `inspect source.pptx --projection content --name-values --json`; absent or ambiguous source names are excluded or rejected. The same hash, expected-value, duplicate, budget and whole-plan checks apply as for description edits. Name edits may join description, V3 text, chart and starting-number edits in the same transaction. Candidate inspection may combine `--name-values` and `--description-values` with V3 text and chart-value inspection. Picture edits remain separate, and native application behavior is not verified by this CLI operation.

`--decorative-edits decorative.json` accepts a `pptkit-decorative-edits-v1` manifest with `sourceSha256` and `edits`, each containing `slideId`, `elementId`, and Boolean `expected` and `replacement`. Use `inspect source.pptx --projection content --decorative-values --json` to obtain `decorativeEditCandidates`. Only directly bound existing decorative values are candidates; absent, ambiguous, MCE-promoted or unsupported extensions are counted as unbound. This operation neither inserts nor removes an extension. The manifest may join name, description, V3 text, chart and starting-number edits in one guarded transaction. Source hash, expected value, duplicates, limits and Parser candidate checks apply; picture edits remain separate. No native or assistive technology behavior is inferred from a successful save.

`--visibility-edits visibility.json` accepts a `pptkit-visibility-edits-v1` manifest with `sourceSha256` and 1–10,000 `edits`, each containing `slideId`, Boolean `expected` and Boolean `replacement`. `true` means hidden. Obtain source-bound candidates via `inspect source.pptx --projection content --visibility-values --json`; select entries from `visibilityEditCandidates.targets` and add replacements. The report counts unbound slides separately. Duplicate identities, missing/unbound slides, stale hashes or expected states, and non-Boolean values reject before publication. A candidate does not guarantee a save: source guards, shared-source agreement and candidate validation apply. Visibility can be combined with compatible text, chart, name, description, decorative and starting-number edits; picture replacement remains separate. `--dry-run` reports the full plan without publication.

`--metadata-edits metadata.json` accepts a `pptkit-metadata-edits-v1` manifest with `sourceSha256` and 1–5 `edits`, each containing `field`, string `expected` and string `replacement`. Eligible field names are `title`, `author`, `subject`, `description` and `language`. Obtain them from `inspect source.pptx --projection content --metadata-values --json`; select entries from `metadataEditCandidates.targets` and add replacements. Missing or non-character-only properties are counted as unbound and cannot be inserted. Duplicate/unknown fields, stale hashes or baseline values and non-string values reject before publication. The command preserves other metadata values and does not implicitly change author, revision or timestamps. Metadata may join compatible text, chart, visibility, name, description, decorative and starting-number edits; picture replacement remains separate. The Parser's guards and candidate validation remain authoritative.

Add `--metadata-revision` to that inspection to request `pptkit-metadata-edits-v2`. It retains the string fields and adds a source-bound `revision` target when its existing XML text is a canonical nonnegative safe integer. Its `expected` and `replacement` are JSON numbers, both nonnegative safe integers; v1 still rejects revision edits. Missing or unbound revision values cannot be created by this manifest, and revision is never updated automatically.

Use `--metadata-values --metadata-keywords` to request `pptkit-metadata-edits-v3`, which also includes v2 revision targets. A bound `keywords` target uses string `expected` and `replacement` values for the single aggregate keyword entry. Missing, language-tagged or segmented keywords are unbound; v1 and v2 do not accept keyword edits. This operation does not split or combine keyword entries.

Use `--metadata-values --metadata-company` to request `pptkit-metadata-edits-v4`. It also includes v3 targets and admits string edits to a bound existing `company` in the extended-properties part. Missing, mixed-content or compatibility-processed sources remain unbound; earlier manifest versions cannot edit company.

Use `--metadata-values --metadata-insert` to request `pptkit-metadata-edits-v5`, including the v4 targets and missing direct core string fields eligible for insertion into an existing core-properties part. An insertion target has `expected: null`; supply a string `replacement`, including an empty string or the normalized default. Bound fields retain their existing string or numeric `expected` values. The manifest remains tied to the captured source hash, and missing, ambiguous or guarded parts cannot be inserted. Earlier manifest versions do not accept insertion targets.

Use `--metadata-values --metadata-dates` to request `pptkit-metadata-edits-v6`. This includes v5 targets and adds existing, bound `createdAt` and `modifiedAt` values. Their `expected` and `replacement` strings must be canonical UTC timestamps with millisecond precision, for example `2020-02-29T12:34:56.123Z`; an offset source is reported as its equivalent UTC value. Missing or unrepresentable dates remain unbound and cannot be inserted by this manifest. Date edits can be combined with the other admitted v5 metadata changes.

Use `--metadata-values --metadata-date-insert` to request `pptkit-metadata-edits-v7`. It includes v6 targets and exposes eligible absent dates as `expected: null`; provide a canonical UTC millisecond `replacement`. An existing core-properties part is required. Existing dates and other eligible fields may be edited in the same source-hash-bound manifest.

Use `--metadata-values --metadata-create` to request `pptkit-metadata-edits-v8`. It includes v7 targets and exposes eligible string and date insertions when the core-properties part is absent. A missing target has `expected: null`; a canonical UTC millisecond value is required for dates. Core and custom property creation may share one guarded save transaction. Revision and keywords cannot be created by this profile.

Use `--metadata-values --metadata-revision-insert` to request `pptkit-metadata-edits-v9`. It includes v8 targets and identifies an eligible missing revision as `expected: null`. Provide a nonnegative safe integer replacement, including `1` to explicitly insert the normalized default. Existing invalid or ambiguous revisions remain unbound.

Use `--metadata-values --metadata-keywords-insert` to request `pptkit-metadata-edits-v10`. It includes v9 targets and exposes an eligible missing aggregate keyword as `expected: null`. Provide one string `replacement`, including an empty string. Existing segmented or language-tagged source keywords remain unbound.

Use `--metadata-values --metadata-company-insert` to request `pptkit-metadata-edits-v11`. It includes v10 targets and exposes an eligible missing company as `expected: null`; supply one string `replacement`. An existing unambiguous extended-properties part is required.

Use `--metadata-values --metadata-extended-create` to request `pptkit-metadata-edits-v12` when the extended-properties part may be missing. An eligible missing company is exposed as `expected: null`, and saving can create extended, core and custom property parts in one transaction. Existing declaration conflicts and unsafe source graphs remain rejected. A [LibreOfficeDev headless observation](../testing/extended-create-libreoffice.md) covers one generated sample; interactive and PowerPoint behavior remain unverified.

Use `--metadata-values --metadata-remove` to request `pptkit-metadata-edits-v13`. The candidate report lists `removableFields`; for a listed bound field, supply its exact string `expected` and `replacement: null` to remove it. An empty string replacement writes an empty element instead. V13 retains v12 insertion and creation; `expected: null` with a string replacement still means insertion. Source guards and the final package validation can block a listed removal, and the complete transaction fails on stale or invalid edits. A [LibreOfficeDev comparison](../testing/metadata-remove-libreoffice.md) observed empty subject and description elements added after removal; interactive and PowerPoint behavior remain unverified.

`--metadata-values --metadata-date-remove` requests v14 and additionally permits deletion of listed `createdAt` and `modifiedAt` values with their canonical UTC `expected` and `replacement: null`. The same source eligibility and transaction guards apply. A [LibreOfficeDev headless comparison](../testing/metadata-date-remove-libreoffice.md) covers one synthetic sample; PowerPoint and interactive behavior remain unverified.

`--metadata-values --metadata-keywords-remove` requests v15 and additionally permits removal of an eligible single keyword using its exact string `expected` and `replacement: null`. A replacement of `""` retains an empty keyword instead. Segmented or language-tagged sources remain unavailable. A [LibreOfficeDev headless comparison](../testing/metadata-keywords-remove-libreoffice.md) covers one sample; PowerPoint and interactive behavior remain unverified.

`--metadata-values --metadata-revision-remove` requests v16 and additionally permits removal of an eligible canonical revision with its numeric `expected` and `replacement: null`. This explicit action also removes a source revision of 1, despite the normalized default. A [LibreOfficeDev comparison](../testing/metadata-revision-remove-libreoffice.md) observes an application-inserted revision `0` in one sample; PowerPoint and interactive behavior remain unverified.

`--metadata-values --metadata-default-remove` requests v17 and additionally permits removal of eligible `title`, `author` and `language` using their exact string `expected` and `replacement: null`. The operation is explicit even when the source equals its normalized default. A [LibreOfficeDev comparison](../testing/metadata-default-remove-libreoffice.md) covers one sample; PowerPoint and interactive behavior remain unverified.

### Additional core properties

Use `--metadata-values --metadata-additional` to request `pptkit-metadata-edits-v18`. It includes v17 and adds `category`, `contentStatus`, `identifier`, `lastModifiedBy`, `version` and `lastPrintedAt`. The first five are strings. Keep identifiers and versions quoted to preserve leading zeros. Print times use canonical UTC milliseconds, for example `2024-02-29T12:34:56.123Z`. Unrepresentable print times remain source-only. The original date spelling survives an unrelated edit.

The manifest accepts 1–16 distinct fields. Copy each target's `expected` exactly. A null baseline indicates an eligible insertion. Set `replacement` to null only for fields in `removableFields`. An empty string keeps an empty string property. A changed source digest or stale baseline rejects the entire batch, including any companion manifests. Older versions retain their field sets. When combining metadata inspection switches, the highest requested version wins.

The following example prepares an approval status and a version label. Run the final command after checking the dry-run report. The top-level `version` identifies the manifest format. The edit with `field: "version"` changes the document label.

```sh
pptkit inspect source.pptx --projection content --metadata-values --metadata-additional --json > inspected.json
node --input-type=module <<'JS'
import { readFileSync, writeFileSync } from "node:fs";
const { metadataEditCandidates: plan } = JSON.parse(readFileSync("inspected.json", "utf8"));
const edits = Object.entries({ contentStatus: "Approved", version: "02.00" }).map(([field, replacement]) => {
  const target = plan.targets.find(item => item.field === field);
  if (!target) throw Error("Unavailable field " + field);
  return { ...target, replacement };
});
writeFileSync("edits.json", JSON.stringify({ version: plan.version, sourceSha256: plan.sourceSha256, edits }), { flag: "wx" });
JS
pptkit save source.pptx approved.pptx --mode edit --metadata-edits edits.json --dry-run --json
pptkit save source.pptx approved.pptx --mode edit --metadata-edits edits.json --json
```

### Manager and template name

```sh
pptkit inspect source.pptx --projection content --metadata-values --metadata-descriptive --json
```

This selects `pptkit-metadata-edits-v19` and all eligible v18 targets plus `manager` and `templateName`. Use the [v18 workflow](#additional-core-properties) with `--metadata-descriptive` in place of `--metadata-additional`, keeping the returned manifest version and source digest. For example, use `{ manager: "Reviewer A", templateName: "QA.potx" }` as the replacement map. The limit is 18 distinct fields. A missing eligible target has `expected: null`. An empty string retains a property. A null replacement deletes a listed removable field. Template names do not load files or change slide designs.

### Individual keyword values

Dry runs and saves that replace keyword values report `save-keyword-content-compatibility` for [Impress resave risk](../testing/keyword-content-impress.md). The `--aggregate-keywords` option applies only to [fresh generation and export validation](cli-generation.md).

Use v20 for [structured keyword values](core-metadata-save.md#individual-keyword-values) alongside eligible v19 metadata targets.

```sh
pptkit inspect source.pptx --projection content --metadata-values --metadata-keyword-values --json
```

Copy `version` (`pptkit-metadata-edits-v20`) and `sourceSha256` from `metadataEditCandidates` into a manifest. Populate its `edits` array from the returned targets, adding a string replacement to each selected keyword value. An example item is shown below.

```json
{ "field": "keywords", "segmentIndex": 2, "expected": "design", "replacement": "设计" }
```

`segmentIndex` counts all Core segments starting at zero, including literal separators. Use the returned indices even if they have gaps. A string of length zero clears the value while keeping its element. Null, duplicate indices, changed expectations or an unbound target reject the batch. Unsegmented keyword targets continue to use the previous format without an index. The v20 manifest accepts 1–10,000 edits, subject to the shared save limits.

```sh
pptkit save source.pptx result.pptx --mode edit --metadata-edits edits.json --dry-run --json
pptkit save source.pptx result.pptx --mode edit --metadata-edits edits.json --json
```

### Picture replacement

For a single [source-bound picture replacement](picture-edit-save.md), use `--picture-edit picture.json --picture-bytes replacement.gif`. The manifest is an object with `version: "pptkit-picture-edit-v1"`, `sourceSha256`, `replacementSha256`, `slideId`, `elementId`, `expectedAssetId`, `mimeType`, `width` and `height`. Both hashes are exact lowercase SHA-256 of the captured files. MIME must be `image/png`, `image/jpeg` or `image/gif`, and dimensions must be positive safe integers matching the actual image. Use `inspect --projection content --picture-source-profile embedded-v1 --json` for the picture identity and asset ID. The replacement is a separately named local file, read as a bounded regular-file snapshot; all three captured inputs and hashes appear in the success report. Slide-root and mapped grouped pictures are supported. The Parser verifies the actual replacement, source closure and candidate before publication; its JPEG validation does not fully decode pixels, and native appearance is not guaranteed.

```json
{
  "version": "pptkit-picture-edit-v1",
  "sourceSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "replacementSha256": "0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef",
  "slideId": "slide-id", "elementId": "picture-id", "expectedAssetId": "asset-id",
  "mimeType": "image/gif", "width": 1, "height": 1
}
```

The hashes and identities in this example are placeholders; calculate the replacement file's SHA-256 independently and use the source report for its hash and identities.

Picture replacement may be combined with `--first-slide-number`, but the Parser picture profile excludes text and chart edit profiles, so the CLI rejects those combinations as well as description, name, decorative, visibility or metadata edits. Only one picture can be replaced per plan. Existing media and relationships are retained, including when another picture shares the original media; no source-asset garbage collection or automatic recropping occurs. Source or replacement hash mismatch, unsupported picture effects, incompatible options or invalid bytes reject without publication. `--dry-run` reports Parser-blocked picture plans without publishing; malformed manifests or mismatched hashes remain command errors.

### Publication and reporting

Add `--dry-run` to either save mode to prepare the same Parser plan without publishing a destination. A ready plan returns exit 0 and `status: "ready"`; a Parser-blocked plan returns exit 1 and `status: "blocked"`. The JSON report contains the full preservation report, including changes, losses and diagnostics when present, and `dryRun: true`. Manifest, import, resource and cancellation failures retain their normal error exits. The complete report must fit `--max-output-bytes`; no partial result is returned. The destination argument is recorded but is not opened or checked for existence, permissions or filesystem support. The plan is disposed at command exit and cannot be reused: a later save recaptures inputs and prepares a new plan, and may fail if inputs or the destination have changed. Dry-run success is not a native application or publication guarantee.

The JSON success envelope uses `pptkit-cli-report-v1`, `command: "save"`, captured source path/size/SHA-256, `nativeVerification: "not-performed"`, relative `destination`, and `report` with `status: "committed"`, assurance, `directorySynced`, `warnings` and any preservation changes. Edited saves also carry `edit.firstSlideNumber`, with `null` denoting clear. A successful command means the destination has been published, even if directory sync or postcommit cleanup has a warning. If details exceed the output limit, the successful report instead has `detailsTruncated: true` and conservative `directorySynced: false`; inspect the destination and its directory. Human output likewise indicates omitted details. Output capacity for that fallback is checked before publication, so an output-limit error cannot follow a successful commit. After commit, cancellation cannot undo publication.

Parser's [file adapter contract](file-save.md) specifies temp files, file sync, create-only atomic publication, cleanup warnings, cancellation boundaries and filesystem/platform limits. A precommit cleanup failure reports `file-cleanup-failed`, with `error.source.temporaryPath` when available so callers can locate the leftover; no destination was committed. Other file errors carry their Parser code and exit 3, resource limits exit 4, and cancellation before commit exits 130. `--max-input-bytes` and `--max-output-bytes` have the same bounds as inspection. The JSON stdout result is not a native PowerPoint/LibreOffice validation.

Focused tests cover byte identity, malformed input, existing files and symlink destinations, same-path refusal, output preflight, cancellation and competing create requests. Both dialects exercise number edits and three text replacement/reimport rounds for root, nested-group, shape, notes and merged-table text, with independent part comparison and stale, duplicate, missing, mixed-invalid and invalid-XML controls. The installed executable exercises V1–V3 text manifests against freshly generated decks. CLI-specific native reopen, broader text edits, replacement and lossy rebuild remain outstanding.

### Custom properties

`inspect source.pptx --projection content --custom-property-values --json` returns `customPropertyEditCandidates`: source SHA-256, bound source `part` and `sourceObjectId`, and each target's expected `name`, `type` and `value`. Values are strings even for booleans and numbers, preserving `-0`. To edit, create a `pptkit-custom-property-edits-v1` JSON manifest with `sourceSha256` and an `edits` array; copy each target's `part`, `sourceObjectId` and `expected`, then add a string `replacement`. Boolean replacements are `true` or `false`; integers and finite reals use canonical JavaScript decimal notation; dates require canonical millisecond UTC form. String values are literal. Duplicate identities, stale hashes/baselines, noncanonical values and unbound sources reject before publishing. Names, types and membership cannot be changed through this profile. Custom edits may join compatible core metadata, text, visibility, chart and drawing-property transactions; picture replacement remains separate. `--dry-run` prepares the candidate without publishing it.

To rename an existing bound custom property, add `--custom-property-names` to the inspection command alongside `--custom-property-values`. The returned version is `pptkit-custom-property-edits-v2`; each edit may supply a nonempty `replacementName`, a `replacement` value, or both. The same source identity and expected baseline are mandatory. Renaming into an existing modeled or opaque property name rejects the transaction. When an opaque source name has undecidable escape semantics, v2 omits rename candidates; v1 can still offer bound value edits. V1 remains value-only and rejects `replacementName`.

To delete bound custom properties, inspect with `--custom-property-values --custom-property-deletions`. The returned `pptkit-custom-property-edits-v3` manifest accepts `delete: true` for an existing target, instead of `replacement` or `replacementName` for that target. Other targets in the same v3 manifest may be renamed or updated using the v2 fields. Each deletion retains its explicit source identity and expected baseline; unknown or unbound properties cannot be deleted. The original custom-properties part remains present. V1 and v2 manifests reject `delete`.

To append custom properties to an existing supported part, inspect with `--custom-property-values --custom-property-additions`. The `pptkit-custom-property-edits-v4` candidate report includes `insertion.status`. A v4 manifest contains `sourceSha256`, an `edits` array (which may be empty), and an `additions` array of `{ "name", "type", "value" }`; values use the same canonical string conventions as replacements. At least one edit or addition is required. V4 also accepts v3 deletes and v2 rename/value edits. Additions are appended in manifest order, and the Parser allocates new IDs without reusing any ID present in that source snapshot. A missing or ambiguous custom-properties part reports insertion unavailable and rejects insertion before publication. V1–V3 do not accept `additions`.

Add `--custom-property-create` to that inspection to request the `pptkit-custom-property-edits-v5` manifest. V5 has the same fields and edit operations as v4, and can also create a missing custom-properties part when the raw package graph and declarations permit it. The report's insertion status indicates whether creation or appending is available; source SHA-256 binding and dry-run behavior are unchanged. V4 continues to reject insertion when the part is missing.

For exact decimal source edits, inspect with `--projection content --custom-property-values --custom-property-decimal --json`. This returns a `pptkit-custom-property-edits-v7` report with bound targets and insertion status. V7 supports value changes, renames, deletions, appends and creation of a missing custom-properties part. Decimal values are canonical strings such as `"9007199254740993.0001"`; they are never converted to JavaScript numbers. The same source hash and baseline checks apply, and `--dry-run` does not publish. V7 combines with compatible text, metadata and visibility manifests, while currency, chart, drawing, picture and starting-number edit profiles remain incompatible. Previous manifest versions do not accept decimal additions. See [ADR 0066](../architecture/decisions/0066-exact-decimal-custom-properties.md) for precision and cross-application limits.

For files containing both kinds, combine `--custom-property-values --custom-property-currency --custom-property-decimal` with content inspection. The returned `pptkit-custom-property-edits-v8` manifest supports the v7 structural operations while also binding exactly representable existing currency values. Currency replacements use canonical JavaScript number strings and must be exactly representable at four decimal places; decimal replacements use canonical decimal strings. Newly appended `real` values are `vt:r8`, not currency. V8 may combine with compatible text, metadata and visibility manifests, and the same atomic failure and source checks apply.

For exact currency source edits, inspect with `--projection content --custom-property-values --custom-property-currency --json`. The `pptkit-custom-property-edits-v6` manifest uses the v1 value-only fields and source/baseline checks. Copy a target and supply a canonical JavaScript numeric string such as `"0.5"`; currency replacements must additionally be nonnegative and mathematically exact at four decimal places, so `"0.1"` is rejected. V6 can edit other bound scalar values in the same custom-property manifest and can combine with compatible text, metadata and slide-visibility manifests. Each manifest must match the same source SHA-256 and its own expected baselines; any unsupported edit blocks the entire save. V6 cannot rename, delete or add custom properties, or combine with chart, drawing, picture or starting-number edits. Inspection rejects incompatible profile options. `--dry-run` does not publish. The existing v1–v5 behavior is unchanged. See [currency source-save limitations and the LibreOfficeDev observation](opaque-custom-properties.md).
