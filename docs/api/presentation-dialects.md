# Strict and Transitional presentation admission

Parser chooses the source dialect from the package's effective officeDocument relationship. The relationship URI fixes the expected PresentationML and DrawingML namespaces, and the structural reader applies the selected dialect to the effective document. The [file-kind policy](presentation-file-kinds.md) covers the six main content types. The import and save profiles then determine which operations are available.

| Operation or source feature | Transitional | Strict |
| --- | --- | --- |
| [Entry classification](presentation-inspection.md) | Transitional relationship and matching raw root | Strict relationship and matching raw root |
| [Structural inspection](pptx-inspection.md) | Effective root, slide size and order, inheritance graph, metadata, notes references and native section inventory | Same structural subset with Strict root/relationship URIs and the documented Microsoft section extension |
| [Structural import](import-session.md) | Core document skeleton and selected metadata | Same profile against Strict inputs |
| [Shapes, rich text and groups](content-import.md) | Bounded presets, local paint and text, grouping and supported inheritance | Same authored subset through Strict expanded names |
| [Pictures](content-import.md#embedded-image-assets) and [connections/actions](content-import.md) | Supported embedded raster images, internal relationships and direct connection/action profiles | Same profiles through Strict relationship URIs |
| [Table grids](table-import.md) and [charts](chart-import.md) | Bounded tables and named chart families with source-backed values | Same profile checks for Strict relationship and drawing namespaces |
| [Notes text](notes-import.md) | Bounded direct notes body | Same direct body profile through the Strict notes relationship |
| [Table styles and text](table-style-import.md), [script fonts](script-font-import.md), [notes inventory](notes-source-inventory.md) | Opt-in projection and provenance by profile | Opt-in projection and provenance by profile, including the documented dialect-specific source paths |
| [Native sections](import-session.md#native-section-member-labels), [timing inventory](native-timing-inventory.md), [SmartArt inventory](diagram-data.md) | Named extension/island and inventory profiles | Same named profiles where their individual contracts admit Strict, including the fixed Microsoft extension namespaces |
| [No-op save](import-session.md) | Exact source bytes for an unchanged eligible session | Exact source bytes for an unchanged eligible session, including the Strict namespaces |
| Edit save | Available to bound sources admitted by the individual save profile | Available to bound sources admitted by the individual save profile. The candidate must reimport in the original dialect |
| [Fresh export](../architecture/import-export-boundaries.md) | Emits a new Transitional PPTX from normalized Core state | Emits a new Transitional PPTX from normalized Core state |

Entry classification checks the raw main root. Structural inspection and import read the selected MCE root, including supported root AlternateContent. Classification, structure and content are separate API results. Consult feature findings for fallbacks and source-only content, and the named profile for evidence such as native application editability. A structure-only import contains a skeleton suitable for structural operations and diagnostics.

## Mixed-dialect structures

When the structure walker asks for a relationship role on a part, the standardized URI for the other dialect produces `presentation-invalid` at the corresponding relationship part. This includes implicit layout, master, notes and theme relationships, and applies when the correct URI is also present. A truly absent inheritance relationship still produces `missing-inheritance`, and extension URIs remain in the OPC inventory. Explicit ID references also require the expected relationship type and a matching target root.

Direct children in the opposite PresentationML namespace on an effective PresentationML part root produce a located `presentation-invalid` error. Namespace declarations, inactive MCE choices and opaque extension descendants stay within their existing interpretation boundaries. Import reports these structural errors as `import-invalid-package` with a located cause. Inspectors leave unrelated parts available through the package inventory.

The [structure tests](../../packages/pptx-parser/test/structure.test.mjs) cover both directions of namespace and relationship mismatch. The [consumer regression](../../scripts/import-content-parity.test.mjs) checks entry and structure, both Core projections, browser refusal parity, exact source no-op, and fresh Transitional output for one content fixture per dialect.
