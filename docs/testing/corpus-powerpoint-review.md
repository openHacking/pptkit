# PowerPoint edit and reopen comparison

REL-02 covers seven existing PowerPoint for Mac 16.104 (build 16.104.25121423) observations on macOS 26.5. Six first slides were edited. The missing-asset slide was saved without editing. Each row compares the first open with the first reopen of that sample. The original operation records describe prompts and package checks.

**All observed RGB changes fell inside the recorded edit and pointer regions.** This includes the unchanged blank slide, where the pointer region alone changed. The slide area under the pointer cannot be assessed independently. The regions were defined from the fixture layout and inspection of the captures. They are a retrospective check on these files. For example, a change elsewhere in the merged cell can count as an edit-region change even if it was unintended.

| Operation record | First open | Reopen | Changed in edit region | Residual in edit region | Changed in pointer region | Changed elsewhere |
| --- | --- | --- | ---: | ---: | ---: | ---: |
| [Rich text and numbered paragraph](corpus-text-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/text-first.png) | [After](../../tests/fixtures/powerpoint-pages/text-reopen.png) | 9,170 | 4,516 | 432 | 0 |
| [Layout title](corpus-theme-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/theme-layout-first.png) | [After](../../tests/fixtures/powerpoint-pages/theme-layout-reopen.png) | 10,307 | 3,161 | 504 | 0 |
| [Nested group move](corpus-geometry-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/geometry-first.png) | [After](../../tests/fixtures/powerpoint-pages/geometry-reopen.png) | 11,391 | 5,175 | 427 | 0 |
| [Picture crop](corpus-images-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/images-first.png) | [After](../../tests/fixtures/powerpoint-pages/images-reopen.png) | 12,655 | 4,217 | 533 | 0 |
| [Vertical merge text](corpus-table-powerpoint-fresh-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/table-first.png) | [After](../../tests/fixtures/powerpoint-pages/table-reopen.png) | 1,912 | 896 | 478 | 0 |
| [Column chart title](corpus-charts-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/charts-first.png) | [After](../../tests/fixtures/powerpoint-pages/charts-reopen.png) | 817 | 430 | 964 | 0 |
| [Blank control](corpus-missing-powerpoint-evidence.json) | [Before](../../tests/fixtures/powerpoint-pages/missing-asset-first.png) | [After](../../tests/fixtures/powerpoint-pages/missing-asset-reopen.png) | 0 | 0 | 588 | 0 |

## Movement calibration

All seven original and reopened presentations specify 12,192,000 × 6,858,000 EMU (960 × 540 pt). The accessibility records report 128% zoom. The measured slide rectangle is 1,227 × 690 pixels at (314, 159) in each 1,600 × 900 capture. The comparison projects horizontal and vertical movement using the measured width and height separately.

- **Group.** The [geometry verifier](../../scripts/research/verify-corpus-geometry-powerpoint.py) checks the outer offset, rotation and nested group. Its offset changed by (89,451, 129,208) EMU, projecting to (9.0023, 12.9999) pixels. In the group area, the centroid of pixels whose blue channel exceeds red by more than 60, 100 or 140 moved by (8.9586, 12.9736), (9.0114, 13.0303) and (8.9818, 13.0098) pixels. Each coordinate differs from the projection by less than 0.05 pixel.
- **Crop.** The [picture verifier](../../scripts/research/verify-corpus-images-powerpoint.py) checks the crop and frame. The left edge moved 416,338 EMU, projecting to 41.9002 pixels. At slide-local rows 192, 200, 210, 220 and 230, the audit locates the first green pixel of the lower-left quadrant over the blue background. Taking the median position per capture at green-minus-red thresholds of 60, 100 and 140 gives shifts of 40, 42 and 42 pixels. The weakest threshold detects the color transition earlier.

[Regression checks](../../scripts/fixture-corpus.test.mjs) retain the exact observations and check the group movement within half a pixel and the crop within two pixels. These bounds describe sensitivity to these two controls. They do not define an Office rendering tolerance.

## What is measured

The [manifest](../../tests/fixtures/powerpoint-pages/manifest.json) pins the native records, original capture hashes, Chromium version and extracted slide PNGs. The original files have a PNG suffix but contain JPEG data. The collector checks those bytes, the zoom records, original and saved presentation hashes and capture dimensions. Chromium displayed each JPEG at its original dimensions and captured only the slide rectangle without rescaling. App chrome and raw accessibility dumps stay local. JPEG noise and the pointer shadow remain in the slide pixels.

The [results](corpus-powerpoint-deltas.json) include full-slide counts, peak differences, residual bounds and each region's counts. Coordinates are slide-local pixels from the top left. Region rectangles exclude their right and bottom edges. The pointer region is x = 960–1023 and y = 352–415 on all slides, including the pie chart. All pixels participate in the [same symmetric RGB comparison](corpus-stable-review.md#calibration-and-limits) as the LibreOffice study. Each residual exceeds eight channel levels after a one-pixel neighborhood search. One screen pixel here covers about 0.78 pt. Counts cannot be directly compared with 144 dpi PDF renders.

These are retained UI observations. They do not authenticate the capture process, identify fallback fonts, cover hidden slides or establish equivalence with PPTKit preview. The chart operation changed its title only. Native PowerPoint chart data editing remains untested.

## Reproduce

Run `pnpm test:fixtures` with Playwright Chromium to replay both application comparisons. Run `node scripts/research/corpus-powerpoint-audit.mjs` for the PowerPoint JSON alone. Replay checks each original and saved PPTX, operation record, capture reference and slide PNG against pinned hashes. It needs no Office installation.

With the original local files and the pinned browser, use a new directory to repeat collection. The independent verifiers also inspect the source and saved OOXML.

```sh
for sample in text theme geometry images charts missing
do
  python3 -B "scripts/research/verify-corpus-${sample}-powerpoint.py" --local
done
python3 -B scripts/research/verify-corpus-table-powerpoint.py --fresh --local
node scripts/research/corpus-powerpoint-audit.mjs --collect .tmp/powerpoint-review
diff -qr tests/fixtures/powerpoint-pages .tmp/powerpoint-review
```
