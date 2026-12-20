# Document metadata projection contract

This table describes Parser's current structure and content imports. Inspection retains XML-normalized source values and identities; it is not a byte-exact lexical record or an assertion that every value is represented in Core. Invalid structures fail import, while valid but unsupported values remain in inspection and receive an unsupported finding. Unchanged no-op saves retain the original package bytes. Source-preserving edits require their separate opt-in profile and candidate validation; a Core projection alone does not grant edit-save permission.

| Source | Core projection | Boundary |
| --- | --- | --- |
| Core `title`, `creator`, `subject`, `description`, `language` | `title`, `author`, `subject`, `description`, `language` | Decoded strings, including empty strings. Missing fields remain absent. |
| Core `keywords` | One `keywords` entry containing aggregate text | Default import reports unsupported mixed or annotated content. [Structured keywords](#structured-keywords) add ordered values and language overrides on request. An empty element becomes `[""]`. |
| Core `revision` | `revision` | Canonical nonnegative integer text within JavaScript's safe-integer range; other values stay in inspection. |
| Core `created`, `modified` | `createdAt`, `modifiedAt` | Valid explicitly zoned timestamps exactly representable in milliseconds and supported four-digit UTC year; converted to canonical UTC. Unzoned, unknown-offset, invalid or sub-millisecond values remain source-only. |
| Core `category`, `contentStatus`, `identifier`, `lastModifiedBy`, `version` | Same-named optional strings with [additional-v1](core-metadata-save.md#additional-core-properties) | Source-only by default. Empty strings and lexical identifiers are preserved when selected. |
| Core `lastPrinted` | `lastPrintedAt` with the same opt-in | Same precision and zone policy as created/modified. The original lexical value remains in inspection. |
| Extended `Company` | `company` | Decoded scalar string, including empty. |
| Extended `HeadingPairs`, `TitlesOfParts` | None | [Source inventory](part-titles.md) reads ordered labels, counts and titles on request. |
| Extended `Manager`, `Template` | Optional `manager` and `templateName` with [descriptive-v1](core-metadata-save.md#manager-and-template-name) | Source-only by default. Template names have no loading behavior. |
| Other extended properties | None | Remain in inspection and are individually reported unsupported. |
| Named, unlinked custom `lpstr`, `lpwstr`, `bstr` | String custom property | Literal escape decoding must succeed; empty string values are allowed. |
| Named, unlinked custom `bool` | Boolean custom property | Only exact source text `true`, `false`, `1` or `0` maps, even if inspection accepts surrounding whitespace. |
| Named, unlinked custom integer variants | Integer custom property | Canonical integer text in both the original variant range and Core's int32 range; other valid source integers remain source-only. |
| Named, unlinked custom `r8`, `r4`, `decimal` | Real custom property | Finite canonical number text; `r4` additionally requires exact binary32 representation and `decimal` exact mathematical binary64 representation. |
| Named, unlinked custom `date`, `filetime` | Date custom property | The same explicitly zoned, exact-millisecond and four-digit UTC boundary as core dates. |
| Exact decimal opt-in | `decimal` custom property | `customDecimalProjection: "exact-v1"` maps bounded decimal source text to a canonical string without floating-point conversion. Default decimal projection remains unchanged; `exact-save-v2` explicitly enables bounded source-value edits. See [ADR 0066](../architecture/decisions/0066-exact-decimal-custom-properties.md). |
| Other custom values, including `empty`, `null` and complex variants | None | Retained in inspection and reported unsupported. Names absent, empty, linked, undecodable or ambiguous after decoding also prevent projection. |
| Custom `cy` | None by default | An explicit read-only opt-in can project an exact binary64 subset; see [opaque custom-property inventory](opaque-custom-properties.md). |

Custom source identity is format GUID plus PID; it is not a Core identifier. Duplicate source names or identities are rejected during inspection. A decoded-name collision with any named source property prevents projection, including when the other value is opaque or linked. Names that are not eligible for projection remain source-only; one layer of `_xHHHH_` escaping is decoded for collision detection, including escaped literal underscores. Package, XML and report limits apply, and Strict and Transitional namespaces must match the presentation dialect.

The [projection contract tests](../../packages/pptx-parser/test/metadata-projection-contract.test.mjs) exercise missing versus empty fields, mixed-language keywords, out-of-range revision, date precision, source-only values and byte-identical no-op saves in both dialects. Detailed type boundaries and failure cases are covered by the [metadata inspection tests](../../packages/pptx-parser/test/metadata.test.mjs), [decimal tests](../../packages/pptx-parser/test/custom-property-decimal.test.mjs) and [currency projection tests](../../packages/pptx-parser/test/custom-property-currency-projection.test.mjs).

## Structured keywords

Fresh [keyword export](pptx-exporter.md#keyword-export) preserves segments by default. Rebuild also keeps the structured form and reports `rebuild-keyword-content-compatibility` when exporting it. [Impress resaves](../testing/keyword-content-impress.md) can remove entire values.

Pass `keywordProjection: "segments-v1"` to either structure or content import to keep language annotations and ordered keyword values. The same option works with `importPptxFile`. Default imports keep one aggregate string and report unsupported segment detail.

```ts
import { createPresentation, type KeywordContent } from "@pptkit/core";
import { generatePptx } from "@pptkit/pptx-exporter";
import { importPptx } from "@pptkit/pptx-parser";

const keywordContent: KeywordContent = {
  language: "zh",
  segments: [
    { kind: "value", value: "设计" },
    { kind: "text", value: ", " },
    { kind: "value", value: "design", language: "en" },
    { kind: "value", value: "", language: "" },
  ],
};
const deck = createPresentation({ metadata: { keywordContent } });
deck.addSlide();
const { bytes } = await generatePptx(deck);
const session = await importPptx(bytes, {
  projection: "content",
  keywordProjection: "segments-v1",
});
try {
  console.log(session.document.metadata.keywords); // ["设计, design"]
  console.log(session.document.metadata.keywordContent?.segments);
} finally {
  session.dispose();
}
```

A `value` segment keeps a distinct boundary even when empty. It inherits the parent language unless an override is supplied. An empty language resets inheritance. A `text` segment records literal text, including separators. Core joins adjacent text, drops empty literal text and omits overrides equal to the parent. Plain text without a language or value segment uses only the aggregate field. A missing source property stays absent on import. A plain empty property produces `[""]`. An empty property with a language also retains `keywordContent` with no segments.

Core derives the one-entry `keywords` array by concatenation without adding separators. When replacing structured content via `setMetadata`, omit the previous `keywords` field or supply the matching aggregate. Conflicting views reject the entire replacement. Ordinary multi-entry string arrays still use comma-space joining on fresh export.

Fresh export writes structured values and language overrides. CDATA boundaries, comments and redundant language declarations remain source details. Exact no-op save retains those bytes. [Aggregate edit profiles](core-metadata-save.md) cannot replace structured keywords. The [v20 profile](core-metadata-save.md#individual-keyword-values) can replace individual bound values. Other admitted edits can preserve them. A verified rebuild can change structured content when the source is reproducible and the caller accepts the reported losses. Native applications may rewrite these properties.
