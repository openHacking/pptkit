# Authored native sections: PowerPoint observation

On macOS 26.5 (25F71), Microsoft PowerPoint 16.104 opened [this PPTKit-authored sample](../../tests/fixtures/authored-native-sections.pptx) without a visible repair prompt. Its normal-view thumbnail pane reported Introduction (1 slide), Empty (0 slides), and Conclusion (1 slide), in that order. The second slide was hidden. After Save As and closing and reopening the [saved copy](../../tests/fixtures/authored-native-sections-powerpoint.pptx), the same section names, order and counts appeared in the pane. This is one manual observation; section editing in PowerPoint and other applications are not established by it.

The two retained files have SHA-256 hashes `194f12063b331f75cc262e1421ca16448b7bddca9527c51259b8d34a2f311344` and `c9917f74ae175e53bb383442b56536b36d46400d58dd557bba305881cc819189`. [A registered integration test](../../scripts/import-content-parity.test.mjs) regenerates the first file through public authoring and export APIs, checks both hashes, and compares Core inspection with an independent Python ZIP/XML reader. Both files retain the three GUIDs, ordered memberships `[256]`, `[]`, `[257]`, and names. Separate [parser tests](../../packages/pptx-parser/test/sections.test.mjs) exercise unknown nested section and presentation extensions as uninterpreted descriptors in both dialects. The observed sample does not contain unknown extensions.

The legacy slide label remains independent of native collection authoring. Default import projects member names to labels; the explicit collection projection additionally maps section membership into Core. No-op source save and preservation-aware structural editing remain separate contracts.

## Native rename observation

On the same PowerPoint version, the first section in the saved sample was renamed from `Introduction` to `Renamed α & Test`, saved, closed and reopened. The thumbnail pane showed the new name, the same one-slide membership, and the unchanged empty and final sections. The [retained renamed file](../../tests/fixtures/authored-native-sections-powerpoint-renamed.pptx) has SHA-256 `fad6dee9fa187d29318035f287d27b7dd01c9cca484aeea4c7be777726beb398`.

The [registered test](../../scripts/import-content-parity.test.mjs) independently checks both ZIP contents and the Python section reader: `ppt/presentation.xml` differs only in the escaped name attribute, with all section GUIDs and slide IDs unchanged. PowerPoint also rewrote `docProps/app.xml`, `docProps/core.xml`, and `ppt/viewProps.xml`; every other part's uncompressed bytes match. This is one sample and does not establish behavior for unknown extensions or every name.

The observation exposes a source-save design constraint: current import projects the same source name into both the Core section name and the legacy member slide label. Renaming only the independent Core section leaves the label unchanged, while reimporting PowerPoint's file changes both. The [opt-in section name save](../api/section-name-save.md) avoids this mismatch by keeping legacy labels unset and validating the reimported candidate. The older projections still cannot save a rename.

## Three source-save and PowerPoint reopen rounds

On macOS 26.5 (25F71) with PowerPoint 16.104, the [original PowerPoint copy](../../tests/fixtures/authored-native-sections-powerpoint.pptx) went through three single-attribute PPTKit edits, each followed by PowerPoint open, Save As, close and reopen. Each new edit used the preceding PowerPoint output as its actual source. The accessibility tree showed the expected names before Save As and after reopening, with slide counts 1, 0 and 1. No repair prompt was observed for these six opens.

| Round | Name changed | PPTKit edit | PowerPoint copy |
| --- | --- | --- | --- |
| 1 | Introduction → PPTKit α & one | [edit-1](../../tests/fixtures/section-name-save/edit-1.pptx) | [office-1](../../tests/fixtures/section-name-save/office-1.pptx) |
| 2 | Empty → PPTKit 中文 two | [edit-2](../../tests/fixtures/section-name-save/edit-2.pptx) | [office-2](../../tests/fixtures/section-name-save/office-2.pptx) |
| 3 | Conclusion → PPTKit β three | [edit-3](../../tests/fixtures/section-name-save/edit-3.pptx) | [office-3](../../tests/fixtures/section-name-save/office-3.pptx) |

The [registered regression](../../scripts/section-name-save-parity.test.mjs) checks all seven hashes, recreates the PPTKit edits from their actual inputs, and compares each output with the independent Python ZIP/XML section reader. Between each input and PPTKit output, only the selected escaped name in the main part changed. PowerPoint retained the main part byte-for-byte in all three rounds. It rewrote app and core properties in round one and only core properties in the following rounds. Native retention of absent names, explicitly empty names, duplicate names, nested unknown extensions and Strict packages is not claimed; those source-writer cases have automated coverage rather than native evidence.

## Empty, absent and repeated names

On macOS 26.5 (25F71), PowerPoint 16.104 with a Chinese interface opened four separate inputs. Each run used Save As to a new PPTX, close and reopen, three times in sequence. The thumbnail pane showed three sections with 1, 0 and 1 slides on every successful open. The second slide remained hidden on inspection of the original duplicate case. The missing-attribute case required repair before its first save.

| Case | Input | PowerPoint rounds | Observation |
| --- | --- | --- | --- |
| All three names set to 同名 & Test | [duplicate](../../tests/fixtures/section-name-edges/duplicate-0.pptx) | [1](../../tests/fixtures/section-name-edges/duplicate-1.pptx), [2](../../tests/fixtures/section-name-edges/duplicate-2.pptx), [3](../../tests/fixtures/section-name-edges/duplicate-3.pptx) | No prompt. The three names remained identical and the main part stayed byte-identical. |
| First two names explicitly empty | [empty](../../tests/fixtures/section-name-edges/empty-0.pptx) | [1](../../tests/fixtures/section-name-edges/empty-1.pptx), [2](../../tests/fixtures/section-name-edges/empty-2.pptx), [3](../../tests/fixtures/section-name-edges/empty-3.pptx) | No prompt. Both headings displayed 无标题节 and the first save wrote that literal text. |
| First two name attributes removed | [absent](../../tests/fixtures/section-name-edges/absent-0.pptx) | [repaired 1](../../tests/fixtures/section-name-edges/absent-1.pptx), [2](../../tests/fixtures/section-name-edges/absent-2.pptx), [3](../../tests/fixtures/section-name-edges/absent-3.pptx) | PowerPoint requested repair and reported removing unreadable content. The repaired copy wrote 无标题节 in both positions. The original failed input is retained unchanged. |
| Corrected fresh export with one missing Core name and one explicit empty name | [fresh](../../tests/fixtures/section-name-edges/fresh-0.pptx) | [1](../../tests/fixtures/section-name-edges/fresh-1.pptx), [2](../../tests/fixtures/section-name-edges/fresh-2.pptx), [3](../../tests/fixtures/section-name-edges/fresh-3.pptx) | Both attributes were present and empty. No prompt appeared. The first save wrote 无标题节 for both. |

The first three inputs were generated by CLI name edits on the [same PowerPoint seed](../../tests/fixtures/authored-native-sections-powerpoint.pptx). The fourth was regenerated from the public text fixture. The [registered checks](../../scripts/section-name-save-parity.test.mjs) reproduce those inputs, check the [16 hashes](../../tests/fixtures/section-name-edges/sha256.json), verify exact no-op saves and use [independent ZIP/XML inspection](../../scripts/research/inspect-authored-sections.py) to compare GUIDs and ordered membership. In the repaired file the only uncompressed payload changes were core metadata and the two name attributes. The first native save of fresh output rewrote many package parts. Rounds two and three of all four runs retained all payloads except core metadata.

The prompt and pane labels are manual observations. The retained bytes establish serialized values and membership only. The test does not infer a repair from a localized string. Strict packages, other locales, unknown extensions, other applications and single missing attributes have no native result from this experiment.

## Rebuilding an older PPTKit file

The [legacy input](../../tests/fixtures/legacy-section-rebuild/legacy.pptx) was exported with the PPTX Exporter compiled from commit `9bf19d2fb11e195a57abfc11aa44b4c32306f518`. The document and explicit GUID overrides came from [rebuildSectionFixture](../../packages/pptx-parser/test/rebuild-fixture.mjs). The first two section names were omitted before export. The first section contains slide 256, the second has no slides and the third is named `Repeated` with slides 257 and 258.

PowerPoint 16.104 on macOS 26.5 with a Chinese interface prompted for repair on the legacy file. Repair was cancelled. The [CLI rebuild](../api/cli-save.md#verified-rebuild) listed two missing names and package serialization. After approval, the [rebuilt copy](../../tests/fixtures/legacy-section-rebuild/repaired.pptx) opened directly. The only uncompressed payload change was the insertion of two empty name attributes in `ppt/presentation.xml`.

The rebuilt copy went through three successive PowerPoint Save As, close and reopen cycles. The thumbnail pane showed 无标题节, 无标题节 and Repeated with slide counts 1, 0 and 2 on initial open and all three reopens. The [first save](../../tests/fixtures/legacy-section-rebuild/office-1.pptx) wrote both localized names into the XML. The [second](../../tests/fixtures/legacy-section-rebuild/office-2.pptx) and [third](../../tests/fixtures/legacy-section-rebuild/office-3.pptx) saves retained them. No repair prompt appeared for these four opens.

The [registered regression](../../scripts/section-name-save-parity.test.mjs) pins all five hashes, checks exact no-op bytes and compares browser ESM and global rebuilds against the retained CLI output. The [independent ZIP/XML reader](../../scripts/research/inspect-authored-sections.py) verifies the three GUIDs, names and ordered memberships across all five files. The prompts and pane labels were observed manually. This sample does not qualify other producer packages, dialects or locales for rebuild.

## Mixed section edits in PowerPoint

PowerPoint 16.104 on macOS 26.5 (25F71) opened three successive [mixed edits](../api/section-name-save.md#mixed-edits). Each round started from the previous PowerPoint output, beginning with the [original PowerPoint copy](../../tests/fixtures/authored-native-sections-powerpoint.pptx). After Save As to a new PPTX, close and reopen, the three sections still contained 1, 0 and 1 slides. No repair prompt appeared. The first Save As required access to the temporary output folder.

| Round | Section renamed | Starting number | Second slide | Files |
| --- | --- | --- | --- | --- |
| 1 | Introduction → Start & α | Insert 0 | Visible | [CLI](../../tests/fixtures/section-mixed-save/edit-1.pptx) · [PowerPoint](../../tests/fixtures/section-mixed-save/office-1.pptx) |
| 2 | Empty → 空节 | Replace with 17 | Hidden | [CLI](../../tests/fixtures/section-mixed-save/edit-2.pptx) · [PowerPoint](../../tests/fixtures/section-mixed-save/office-2.pptx) |
| 3 | Conclusion → Final β | Clear declaration | Visible | [CLI](../../tests/fixtures/section-mixed-save/edit-3.pptx) · [PowerPoint](../../tests/fixtures/section-mixed-save/office-3.pptx) |

Each round also set the document title to `Mixed N` and the first text run to `Round N & ` with a trailing space. The [CLI regression](../../packages/cli/test/commands.test.mjs) derives fresh manifests from each actual input. The [cross-runtime regression](../../scripts/section-name-save-parity.test.mjs) checks seven hashes, reproduces each CLI output byte-for-byte with Node and both browser builds, and checks exact no-op saves after each native rewrite. Only the main presentation, two slides and core properties changed in each CLI save.

The [independent ZIP/XML reader](../../scripts/research/inspect-authored-sections.py) checks the saved values, GUIDs and ordered membership. PowerPoint omitted the explicit `show="1"` on visible slides while retaining `show="0"` on the hidden slide. It moved the starting-number attribute in round one and removed excess whitespace after clearing in round three. The declaration remained absent on the final reopen, distinct from an explicit 1. This observation covers one Transitional sample and one Mac PowerPoint version. It does not establish native Strict support or visual fidelity.

## Section boundaries and merges in Impress

LibreOfficeDev 26.8.0.0.alpha0 (build `2c87e51eeaa2b413ff4ae097b2705eea1995d8e5`) used the headless Impress Office Open XML filter. Each of seven inputs was resaved three times, using the previous output as the next input and fresh profiles between rounds. A second run reproduced the same observations. The [PowerPoint-authored control](../../tests/fixtures/authored-native-sections-powerpoint.pptx) has slide 256 in Introduction, an empty section named Empty and slide 257 in Conclusion.

| Inputs | Expected membership in each of three saved outputs |
| --- | --- |
| Control | Original three sections and membership |
| [First](../../tests/fixtures/section-impress/first-0.pptx), [middle](../../tests/fixtures/section-impress/middle-0.pptx), [last](../../tests/fixtures/section-impress/last-0.pptx) | All three sections retained. The selected one owns slides 256 and 257 in order. |
| [Merge into Introduction](../../tests/fixtures/section-impress/merge0-0.pptx), [Empty](../../tests/fixtures/section-impress/merge1-0.pptx), [Conclusion](../../tests/fixtures/section-impress/merge2-0.pptx) | Only the selected section survives, with slides 256 and 257 in order. |

All 21 outputs retained the expected GUIDs, names, section order and slide IDs. The selected section named Empty kept its name even when it contained both slides. [Hashes](../../tests/fixtures/section-impress/sha256.json) cover the seven inputs and 21 outputs. The control uses the existing PowerPoint fixture as `control-0.pptx`. Files numbered 1 through 3 are consecutive Impress outputs. [Node and Chromium tests](../../scripts/section-name-save-parity.test.mjs) recreate the six edited packages, then reopen each retained Impress output with Parser and verify exact no-op saves.

The [independent verifier](../../scripts/research/verify-section-impress.py) checks package hashes and XML inventories. The second command also reruns the conversions in temporary profiles. These results cover this Transitional sample and filter. PowerPoint reopening of edited boundaries, visual fidelity and interactive behavior remain unverified.

```sh
python3 scripts/research/verify-section-impress.py
python3 scripts/research/verify-section-impress.py --soffice /path/to/soffice
```

## Splitting sections in Impress

LibreOfficeDev 26.8.0.0.alpha0 (2c87e51eeaa2b413ff4ae097b2705eea1995d8e5) saved each [CLI v3](../api/cli-save.md#splitting-sections) output with the Impress Office Open XML filter in a fresh headless profile. Each next plan binds to the preceding retained Impress file. All three resaves retained names, GUIDs, empty lists and ordered numeric membership. PowerPoint reopening of these edits remains unverified.

| Input | Plan | PPTKit | Impress | Result |
| --- | --- | --- | --- | --- |
| [Seed](../../tests/fixtures/section-impress/merge1-0.pptx) | [Split](../../tests/fixtures/section-splits/plan-1.json) | [Edit 1](../../tests/fixtures/section-splits/edit-1.pptx) | [Save 1](../../tests/fixtures/section-splits/office-1.pptx) | Slide 256 stays in Empty and 257 moves to R&D 中文. |
| Save 1 | [Insert](../../tests/fixtures/section-splits/plan-2.json) | [Edit 2](../../tests/fixtures/section-splits/edit-2.pptx) | [Save 2](../../tests/fixtures/section-splits/office-2.pptx) | Empty Opening and a second R&D 中文 appear at indices 0 and 2. |
| Save 2 | [Replace](../../tests/fixtures/section-splits/plan-3.json) | [Edit 3](../../tests/fixtures/section-splits/edit-3.pptx) | [Save 3](../../tests/fixtures/section-splits/office-3.pptx) | Middle takes slide 256 from the removed pair. Opening and the final R&D 中文 survive. |

Run `python3 scripts/research/verify-section-splits.py` for [hashes](../../tests/fixtures/section-splits/sha256.json), ZIP payloads and independent XML checks. Append `--soffice /path/to/soffice` to resave each retained edit independently. Fresh Impress files may have different ZIP hashes. [CLI tests](../../packages/cli/test/commands.test.mjs) replay the bound manifests and [browser parity](../../scripts/section-name-save-parity.test.mjs) exercises the SDK.
