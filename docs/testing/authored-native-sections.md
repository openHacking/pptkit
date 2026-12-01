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
