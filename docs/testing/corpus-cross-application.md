# PowerPoint and Impress on identical files

The same seven decks were compared twice on macOS 26.5 arm64. The **first** comparison uses the original PPTX in both applications. The **reopen** comparison uses the PowerPoint-saved PPTX in both. This separates differences between renderers from the six intentional edits. The seventh deck is a blank control.

The most useful distinction is on the column chart. **Column tops agree within one pixel, while the title and legend move.** For both files, the top of the title is seven pixels lower in the Impress PDF and the top of the legend marker is sixteen pixels higher. A single aggregate difference count would conflate data geometry with label layout.

## Evidence by fixture

Each row links the two views of the same file. Values are changed pixels out of 842,534 outside the pointer rectangle. The exact count includes any channel change. The residual uses the [symmetric neighborhood comparison](corpus-stable-review.md#calibration-and-limits) with a one-pixel radius and an eight-level channel tolerance.

| Fixture | File | PowerPoint | Impress PDF | Exact | Residual |
| --- | --- | --- | --- | ---: | ---: |
| text | [first](../../tests/fixtures/powerpoint-inputs/text.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/text-first.png) | [Page](../../tests/fixtures/cross-application-pages/text-first.png) | 16,679 | 8,171 |
| text | [reopen](../../tests/fixtures/corpus-text-powerpoint-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/text-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/text-reopen.png) | 16,571 | 8,054 |
| theme-layout | [first](../../tests/fixtures/powerpoint-inputs/theme-layout.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/theme-layout-first.png) | [Page](../../tests/fixtures/cross-application-pages/theme-layout-first.png) | 840,287 | 5,512 |
| theme-layout | [reopen](../../tests/fixtures/corpus-theme-powerpoint-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/theme-layout-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/theme-layout-reopen.png) | 840,315 | 4,802 |
| geometry | [first](../../tests/fixtures/powerpoint-inputs/geometry.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/geometry-first.png) | [Page](../../tests/fixtures/cross-application-pages/geometry-first.png) | 47,257 | 3,505 |
| geometry | [reopen](../../tests/fixtures/corpus-geometry-powerpoint-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/geometry-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/geometry-reopen.png) | 46,636 | 3,498 |
| images | [first](../../tests/fixtures/powerpoint-inputs/images.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/images-first.png) | [Page](../../tests/fixtures/cross-application-pages/images-first.png) | 153,582 | 64,258 |
| images | [reopen](../../tests/fixtures/corpus-images-powerpoint-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/images-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/images-reopen.png) | 149,650 | 62,749 |
| table | [first](../../tests/fixtures/powerpoint-inputs/table.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/table-first.png) | [Page](../../tests/fixtures/cross-application-pages/table-first.png) | 32,612 | 3,017 |
| table | [reopen](../../tests/fixtures/corpus-table-powerpoint-fresh-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/table-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/table-reopen.png) | 32,973 | 3,102 |
| charts | [first](../../tests/fixtures/powerpoint-inputs/charts.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/charts-first.png) | [Page](../../tests/fixtures/cross-application-pages/charts-first.png) | 69,370 | 13,706 |
| charts | [reopen](../../tests/fixtures/corpus-charts-powerpoint-interactive.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/charts-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/charts-reopen.png) | 70,061 | 14,233 |
| missing-asset | [first](../../tests/fixtures/powerpoint-inputs/missing-asset.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/missing-asset-first.png) | [Page](../../tests/fixtures/cross-application-pages/missing-asset-first.png) | 1,590 | 0 |
| missing-asset | [reopen](../../tests/fixtures/corpus-missing-powerpoint-resave.pptx) | [Screen](../../tests/fixtures/powerpoint-pages/missing-asset-reopen.png) | [Page](../../tests/fixtures/cross-application-pages/missing-asset-reopen.png) | 1,590 | 0 |

- **Text and table.** The PDF uses Linux Libertine G for body text. The PowerPoint captures show a sans-serif face. Actual substitution in PowerPoint was not identified. The extracted PDF text includes the revised numbered item and the edited merged cell. The internal slide link looks different in the two text views. This audit does not activate links.
- **Theme.** Almost every pixel differs in the exact count. At slide-local (950, 503) the PowerPoint background is RGB (223, 231, 255) and the PDF is (224, 231, 255). A one-level change over a flat field explains why exact pixel counts alone can mislead.
- **Geometry and pictures.** The [PowerPoint movement controls](corpus-powerpoint-review.md#movement-calibration) were applied to both views. For each file the triangle centroid differs by less than 0.19 pixel on each axis across all three thresholds. The left green edge differs by at most two pixels. The four-quadrant source picture has softer transitions in the screen capture than in the PDF.
- **Charts.** At the fixed viewport, the three blue columns span rows 325–446, 202–446 and 263–446 in PowerPoint. The PDF has the same spans except that the first column starts at 324. The title spans 117–126 versus 124–133 and the legend marker spans 306–311 versus 290–296. The [measurement code](../../scripts/research/corpus-raster-delta.mjs) scans fixed windows, selecting dark title pixels with all channels below 160 and blue marks where blue exceeds red by more than 100.
- **Missing asset.** Both comparisons have zero residual. The 1,590 exact differences in this nominally blank control illustrate the capture floor. No count was subtracted from any other fixture.

## Provenance and limits

The [PowerPoint records](corpus-powerpoint-review.md) cover version 16.104 (16.104.25121423). This review reuses the captured slide regions. The older LibreOffice study used different source bytes for all seven decks. Here the [collector](../../scripts/research/corpus-cross-application.py) verifies every input against the PowerPoint records before passing it directly to LibreOffice 26.8.2.2 in a fresh profile. The application ran from a read-only disk image matching the [stable release digest](libreoffice-stable-macos-evidence.json) after code signature verification. Fontconfig emitted cache-directory warnings. The [manifest](../../tests/fixtures/cross-application-pages/manifest.json) records these warnings, the application build, hashes, PDF rectangles, font inventories and extracted lines.

Only the visible first slide is included. All files have a 960 × 540 pt slide. PyMuPDF 1.28.0 rasterized the full 960.00946 × 540 pt PDF page directly to the 1,227 × 690 screen grid. There was no search for a better alignment. The [results](corpus-cross-application-deltas.json) separately report the 64 × 64 pointer region at (960, 352). Its pixels participate in neighborhood lookup. JPEG compression, antialiasing, font choice and screen versus PDF output can all affect these measurements. They cannot identify an application defect on their own. The headless PDF export does not test interactive data editing, prompts or an Impress PPTX save.

## Reproduce

Run `pnpm test:fixtures` with Playwright Chromium for portable replay or `node scripts/research/corpus-cross-application.mjs` to print the measurements. Replay verifies the PPTX files, native records, page manifests and rendered PNGs. The historical source files are retained so a later exporter change cannot silently change this baseline.

For a fresh native check, use the recorded application, fonts and PyMuPDF version with a new target directory.

```sh
python3 -B scripts/research/test_corpus_cross_application.py
python3 -B scripts/research/corpus-cross-application.py /path/to/soffice .tmp/cross-comparison --check
```

The script prints the PDF and log directory. The repeat check allows different PDF container hashes while comparing rendered bytes, extracted text, font inventories, dimensions, versions and warning sets. A different environment can yield a different observation.
