# ADR0041: Shared physical table borders with sparse direct overrides

Status: accepted for direct styles, 2026-10-26. Full table-style inheritance, source writes and native fidelity remain open.

## Decision

Add sparse four-sided stroke overrides to Core cell styles. Normalize provided edges against the existing uniform stroke; preserve absence so existing tables keep their legacy path. Layout owns deterministic conflict resolution and returns a versioned physical edge graph plus exact cell geometry. It uses a bounded ownership grid and prefix geometry; request-wide budgets cover all opt-in tables. Core stays format independent and SVG/PPTX consume the same chosen styles.

Priority is visible, explicit, width, dash rank, then upper/left owner. Same-owner merge interiors are invisible. This deliberately small direct-style rule does not pretend to implement the Office theme/table-style cascade. A per-edge noFill cannot silently erase a neighbor's visible candidate.

## Native findings and representation

Independent native output exposed a missing-perimeter bug: writing only physical slot edges puts noFill on a merged anchor's right/bottom, which some producers treat as the logical merged border. Uniform logical outer sides now also go on the anchor. Continuations retain physical hints and Office-required duplicated merge spans. For heterogeneous sides, PowerPoint can hide the first segment when given a noFill placeholder. The anchor therefore repeats the actual first perimeter segment in grid order, including an intentional gap. The other physical hints and native warning remain.

Office ignores graphic-frame rotation/flips. Fresh transformed tables use a native group holding the authored root identity/action and a private editable table child. This keeps the intended group transform in a supported OOXML location; it introduces a documented hierarchy change and does not certify all applications. Named LibreOffice PDF geometry/flip discrepancies remain partial.

Parser projects supported direct unequal/incomplete edges sparsely; full uniform merged sides can aggregate from continuation hints. Heterogeneous/missing segments remain source-only and original source bytes remain preserved. Legacy anchor-only merges keep their established projection. [Segments-v4](../../api/table-text-save.md#individual-merged-border-segments) binds matching XML widths to an ordinary facing cell when the merged side has no single Core stroke. Each segment has one editable Core path and two or three physical sources. Reprojection normally retains each path and role. When widths [become uniform](../../api/table-text-save.md#equalizing-segment-widths), the validator checks both edited and untouched sources against the same physical XML elements and their new merged, facing or anchor roles. It derives the expected stroke from the requested facing cells and compares the full reimport against a separate normalized snapshot. The original plan still checks freshness against the caller's document. Validation-only bindings for a cell with four identical strokes never create new public write targets. Structural edits remain blocked.

[Segment colors](../../api/table-text-save.md#segment-colors) use the same physical lines as segment widths. Parser requires direct matching RGB declarations on every copy before exposing the facing paint. It verifies each replacement on its original line even if reimport consolidates the side. CLI v6 publishes one target per eligible segment and leaves physical roles internal.

[Complete edge colors](../../api/table-text-save.md#complete-merged-edge-colors) reuse perimeter and ordinary-cell width bindings. Parser derives group membership from physical adjacency before projecting compact rows. Every interior segment requires confirmation from its ordinary neighbor. An outer edge has no neighbor requirement. Discovery checks the full count of direct RGB sources before exposing any member. The projected color controls the edit baseline while the original XML value guards each replacement. Width and color edits have separate consistency checks even on the same side.

[Uniform perimeter colors](../../api/table-text-save.md#uniform-merged-perimeter-colors) bind four complete groups to one merged stroke. Parser defers publication until all ordinary neighbors and all four sides have been checked. The first left-hand slot represents the merged stroke once. The remaining perimeter slots retain their physical identities for validation. Shared width permissions stay independent. A uniform facing cell is ineligible because its unrelated sides would also change.

### Adjacent merged cells

Parser's opt-in [adjacent profile](../../api/table-text-save.md#adjacent-merged-borders) walks opposing anchor spans up to each common endpoint. Indexing anchor corners keeps auxiliary storage proportional to the number of logical cells. Parser blocks independent bindings on both sides before publishing a complete group. Each visible declaration binds once, including optional right and bottom hints. A zero-width noFill suffix can be excluded only when all opposite slots are painted and every visible declaration agrees. The reader still validates the physical slots before binding the visible subset. CLI exposes one target per property and expands it to the participating Core paths. Layout and Core retain their existing contracts.

## Alternatives, consequences and evidence

Independent per-cell CSS borders cause double/conflicting edges and disagree with fresh output. Collapsing unequal edges into one stroke loses authored data. Format rules in Core would violate package direction. The shared Layout graph avoids these alternatives without a new package or dependency. A complete theme/style cascade is future work.

See [API/evidence](../../api/table-borders.md). Core/Layout/Parser, exporter and cross-package tests verify direct rules, ownership, quotas and fresh/source-save boundaries. Independent Python/Chromium readers inspect physical OOXML rather than reusing the writer. PyMuPDF and PNG observations separate geometry/color coverage from strict width/alpha/transform fidelity, with an unedited source-control PDF. Native partial results and interactive/source-write gates are not promoted to pass.
