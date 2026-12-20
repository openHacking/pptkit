# Reading heading pairs and part titles

Use `inspectPptxPartTitles(bytes, options?)` from `@pptkit/pptx-parser` or run `pptkit inspect deck.pptx --part-titles --json`. The CLI includes the same frozen inventory as JSON under `partTitles`. This opt-in output can contain private labels and titles.

The [typed example](../examples/part-titles.ts) partitions the ordered titles only when the heading counts add up. In the [PowerPoint sample](../../tests/fixtures/authored-native-sections-powerpoint.pptx), the first heading 主题 covers one theme title and 幻灯片标题 covers two identical presentation titles. Producers can localize labels and leave stale counts. A match establishes only internal consistency. Never use these positions as slide IDs.

## Result

`part` is the package-linked extended property part when present. `headings` and `titles` are independent. Each returns `absent`, `read` with ordered `items`, or `unsupported` with a reason and no partial items. An empty vector reads as an empty list.

| Field | Accepted source | Items |
| --- | --- | --- |
| `headings` | `HeadingPairs` vector of alternating single-value variants containing an `lpstr` or `lpwstr` label and a nonnegative `i4` count | Objects with `label` and `count` |
| `titles` | `TitlesOfParts` vector with uniform `lpstr` or `lpwstr` entries matching its base type | Strings, including empty and repeated values |

`pairing` is `unavailable` unless both vectors read successfully. It is then `matched` or `count-mismatch`. Counts never drive allocation. A zero count consumes no titles.

Unsupported reasons are `shape` for vector attributes, content or base type, `size` for an invalid or mismatched size or an odd variant count, `item` for an unexpected member and `count` for an invalid count. Item and count failures include the zero-based vector entry `index`. Sizes and counts accept decimal digits, optional leading plus and surrounding XML whitespace up to 4294967295 and 2147483647 respectively. Strings preserve XML-normalized direct text and CDATA. Nested content, comments and extra attributes within the vector fall outside this profile.

The reader uses the effective metadata compatibility branch for both presentation dialects. Existing [package and metadata checks](pptx-inspection.md), including the required vector wrapper, still throw on failure. OPC options, cancellation and lower ZIP/XML limits apply. Across both vectors the reader allows up to 100,000 actual vector entries and one million UTF-16 code units of leaf text including counts. Excess raises `package-limit-exceeded`. Ordinary inspection keeps both descriptors uninterpreted. The inventory grants no Core projection, title editing or count recalculation.
