# Stable LibreOffice resave comparison

REL-02 compares seven repository-authored fixtures before and after a native headless save. The [macOS run](libreoffice-stable-macos-evidence.json) used LibreOffice 26.8.2.2 on macOS 26.5 arm64. The [Debian run](libreoffice-stable-linux-evidence.json) used LibreOffice 25.2.3.2 on Debian 13.7 arm64. Each pair uses the same application and environment for both PDF exports. The two environments use different fonts and application versions.

**Six of fourteen visible page pairs matched pixel for pixel.** Both platforms retained extracted text, corresponding text span contents, font names, sizes, path counts and decoded image pixels. Charts had the most changed pixels on both platforms. The three embedded chart workbooks disappeared on both platforms even though their cached values survived. The blank missing-asset page is expected. The hidden second slides of text and theme-layout have no PDF observations.

## Visible pages at 144 dpi

Each cell links to the original render and the render after reopening the resaved PPTX. Counts show exact changed pixels followed by pixels remaining after the local comparison, out of 2,074,680 pixels. Identical PNGs share one file. The final columns report the largest absolute change to any extracted text span bounding-box coordinate, in points.

| Fixture | macOS exact / residual | Debian exact / residual | macOS span | Debian span |
| --- | ---: | ---: | ---: | ---: |
| text | [991](../../tests/fixtures/stable-pages/macos-text-source.png) / [885](../../tests/fixtures/stable-pages/macos-text-saved.png) | [1,403](../../tests/fixtures/stable-pages/linux-text-source.png) / [1,312](../../tests/fixtures/stable-pages/linux-text-saved.png) | 0.029 | 0.029 |
| theme-layout | [0 / 0](../../tests/fixtures/stable-pages/macos-theme-layout-source.png) | [0 / 0](../../tests/fixtures/stable-pages/linux-theme-layout-source.png) | 0.000 | 0.000 |
| geometry | [2,979](../../tests/fixtures/stable-pages/macos-geometry-source.png) / [484](../../tests/fixtures/stable-pages/macos-geometry-saved.png) | [2,857](../../tests/fixtures/stable-pages/linux-geometry-source.png) / [473](../../tests/fixtures/stable-pages/linux-geometry-saved.png) | 0.099 | 0.101 |
| images | [1,027](../../tests/fixtures/stable-pages/macos-images-source.png) / [955](../../tests/fixtures/stable-pages/macos-images-saved.png) | [863](../../tests/fixtures/stable-pages/linux-images-source.png) / [848](../../tests/fixtures/stable-pages/linux-images-saved.png) | 0.028 | 0.028 |
| table | [0 / 0](../../tests/fixtures/stable-pages/macos-table-source.png) | [0 / 0](../../tests/fixtures/stable-pages/linux-table-source.png) | 0.000 | 0.000 |
| charts | [10,652](../../tests/fixtures/stable-pages/macos-charts-source.png) / [3,580](../../tests/fixtures/stable-pages/macos-charts-saved.png) | [10,546](../../tests/fixtures/stable-pages/linux-charts-source.png) / [3,403](../../tests/fixtures/stable-pages/linux-charts-saved.png) | 0.057 | 0.057 |
| missing-asset | [0 / 0](../../tests/fixtures/stable-pages/macos-missing-asset-source.png) | [0 / 0](../../tests/fixtures/stable-pages/linux-missing-asset-source.png) | — | — |

The largest path rectangle change was 0.057007 pt. Placed image rectangles changed by at most 0.057007 pt on the image slide and 0.028015 pt on the chart slide. Correspondence follows PDF extraction order. Equal counts or small coordinate changes alone cannot establish identical shapes or clipping. The [capture manifest](../../tests/fixtures/stable-pages/manifest.json) records counts, fonts and hashes. The [raster results](corpus-stable-deltas.json) include the peak difference, its first location and inclusive residual bounds, in pixels from the top left.

## Calibration and limits

PyMuPDF 1.28.0 rasterized each PDF at two pixels per point. Rounding the page width of 960.00946 pt up gives 1,921 pixels. Height is 1,080 pixels. There is no alignment or rescaling. The [comparison](../../scripts/research/corpus-raster-delta.mjs) first counts every unequal RGB pixel. For each differing pixel it finds the closest whole RGB triple in the other page's clipped 3×3 neighborhood, measuring the largest absolute channel difference. It repeats in reverse and keeps the larger distance. A distance above 8 on a 0–255 scale counts as a residual.

The [controls](../../scripts/fixture-corpus.test.mjs) use a black 3 × 2 pt patch on white. Moving it horizontally by 0.5 pt changes eight pixels with zero residual. Moving it by 1 pt changes sixteen with twelve residual. Changing one channel by 8 or 9 changes all 24 pixels with zero or 24 residual respectively. Removing the patch gives 24 residual pixels in either comparison direction. A separate one-pixel control checks row boundaries and rejects synthetic matches assembled from different neighboring colors.

These controls characterize sensitivity to simple changes. The radius can conceal fine details and antialiasing can leave residuals. No perceptual pass threshold is assigned. This compares the recorded application with itself across a save. PowerPoint comparisons, GUI prompts and native data editing require separate observations.

## Reproduce

After workspace setup with Playwright Chromium, run `pnpm test:fixtures`. It verifies both native record hashes, the seven source identities, the 28 PDF references and the PNG and decoded RGB hashes. It recomputes all fourteen deltas from checked-in pages. To inspect the report directly run `node scripts/research/corpus-stable-audit.mjs`.

The optional capture step requires the original local PPTX and PDF artifacts at the paths in the native records and PyMuPDF 1.28.0. Run the following with a new output directory.

```sh
python3 -B scripts/research/test_corpus_stable_pages.py
python3 -B scripts/research/corpus-stable-pages.py .tmp/stable-review
diff -qr tests/fixtures/stable-pages .tmp/stable-review
```

The collector verifies each source and saved presentation and both PDFs by digest before rendering. It rejects repaired PDFs, changed page counts and mismatched rectangles. A fresh application run can produce different PDF hashes. Keep its evidence separate from these historical records.
