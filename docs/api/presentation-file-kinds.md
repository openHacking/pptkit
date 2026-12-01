# Presentation file kinds

PPTKit classifies the file kind from the main part's content type, following the effective package `officeDocument` relationship. The caller's path and the names of parts inside the package are independent of this selection. The [entry classifier](presentation-inspection.md) supplies the suggested extension.

| Main-part classification | Entry and structural inspection | Structure and content sessions | Original-byte save | Fresh export through the imported document |
| --- | --- | --- | --- | --- |
| Ordinary presentation (`.pptx`) | Available | Available to eligible packages | Available for an unchanged eligible session | Ordinary Transitional presentation |
| Ordinary template (`.potx`) | Available | Inspection only | Unavailable | Unavailable |
| Ordinary slideshow (`.ppsx`) | Available | Inspection only | Unavailable | Unavailable |
| Macro-enabled presentation (`.pptm`) | Available | Inspection only | Unavailable | Unavailable |
| Macro-enabled template (`.potm`) | Available | Inspection only | Unavailable | Unavailable |
| Macro-enabled slideshow (`.ppsm`) | Available | Inspection only | Unavailable | Unavailable |

Inspection applies the existing bounded [OPC and structural profiles](pptx-inspection.md). Import runs those package-level checks and verifies the effective presentation root before declining an inspection-only kind. The resulting `import-unsupported` identifies the main part, entry relationship and suggested extension. Slide-order checks and the selected semantic projection run for ordinary presentations. Conflicting main-part content-type declarations fail OPC validation. A main root that disagrees with the relationship's dialect or expected local name is an invalid package. Existing eligibility checks for dimensions and recognized signatures or VBA components still apply to ordinary presentations.

The classification flag `macroEnabled` follows the declared main content type. Macro structure and preservation remain part of ADV-11. The available fresh output is an independent authoring operation that takes an eligible Core document and emits ordinary Transitional PPTX. The destination filename in the Node file adapter is chosen by the caller. An original-byte copy written to another suffix retains its source content type and bytes.

Evidence covers all six content types in both dialects, malformed main roots, incomplete slide structures, conflicting content-type declarations, misleading filenames, and a Node/Chromium original-byte copy and admission check. The fixtures establish the library's contract for these inputs. [Parser cases](../../packages/pptx-parser/test/file-kind-policy.test.mjs) and [consumer integration](../../scripts/import-content-parity.test.mjs).
