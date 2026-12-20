# Keyword retention in Impress

LibreOfficeDev 26.8.0.0.alpha0 (build `2c87e51eeaa2b413ff4ae097b2705eea1995d8e5`) ran headlessly on macOS 26.5 (25F71, arm64). Each round opened the previous PPTX and exported it through the Impress Office Open XML filter in a fresh profile. These observations apply to this build and filter. PowerPoint and interactive saves remain unverified.

| Input | Original keyword content | Each of rounds 1, 2 and 3 |
| --- | --- | --- |
| [Control](../../tests/fixtures/keyword-content-impress/control-0.pptx) | Mixed text and four values with inherited Chinese, English, a language reset and an empty French value | ` end` with a leading space |
| [Edited](../../tests/fixtures/keyword-content-impress/edited-0.pptx) | v20 replaces `design` with `R&D 中文` and fills the French value with `fin` | ` end` with a leading space |
| [Children](../../tests/fixtures/keyword-content-impress/children-0.pptx) | Two adjacent values `甲` and `two` | Entire property absent |
| [Language](../../tests/fixtures/keyword-content-impress/language-0.pptx) | Text `中文` with parent language `zh` | `中文` without language |
| [Plain](../../tests/fixtures/keyword-content-impress/plain-0.pptx) | `alpha, beta` | `alpha beta` |
| [Aggregate](../../tests/fixtures/keyword-content-impress/aggregate-0.pptx) | `前:设计, R&D 中文 / resetfin; end` | `前 设计 R&D 中文 / resetfin end` |

All surviving keyword properties contained only text after the first save. Title, creator and revision remained unchanged and no duplicate core properties appeared. The unedited control lost the same data as the edited file. [Aggregate export](../api/pptx-exporter.md#keyword-export) retained the words in this sample, but Impress changed punctuation. The adjacent values `reset` and `fin` have no intervening literal separator in the source.

## Reproduce

The [SDK regression](../../scripts/custom-properties-browser-parity.test.mjs) regenerates the six inputs byte for byte and checks that the v20 edit changes only `docProps/core.xml`. The [independent verifier](../../scripts/research/verify-keyword-content-impress.py) checks the [hashes of all 24 packages](../../tests/fixtures/keyword-content-impress/sha256.json), ZIP integrity and ordered XML content. Files numbered 0 are inputs and 1 through 3 are consecutive outputs. Run the first command to inspect retained files, or supply a local executable to repeat the conversions and compare XML observations.

```sh
python3 scripts/research/verify-keyword-content-impress.py
python3 scripts/research/verify-keyword-content-impress.py --soffice /path/to/soffice
```
