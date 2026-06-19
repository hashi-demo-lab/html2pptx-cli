# Validation workflow

Visual validation compares browser reference PNGs against LibreOffice-rendered PPTX slides.

## Prerequisites

- Node.js 18+
- Playwright Chromium: `npx playwright install chromium`
- LibreOffice + Ghostscript for PPTX→PNG rendering

```bash
# macOS
brew install --cask libreoffice ghostscript

# Debian/Ubuntu
sudo apt install libreoffice ghostscript
```

## Local workflow

```bash
npm run build

# Convert sample-deck fixture
html2pptx convert fixtures/sample-deck/index.html -o out.pptx

# Full-slide visual diff (27 slides)
html2pptx diff fixtures/sample-deck/index.html out.pptx --keep diff-artifacts

# Convert with inline check (exit 4 on diff failure, PPTX retained)
html2pptx convert fixtures/sample-deck/index.html -o out.pptx --check --keep diff-artifacts
```

## Thresholds (KTD10 / KTD13)

| Gate | pixelmatch `threshold` | `maxDiffPixelRatio` |
|------|------------------------|---------------------|
| Full-slide (acceptance) | 0.1 | 0.01 (default) |
| Per-layer (native vs raster) | 0.1 | 0.12 (looser) |

Cross-renderer diffs (Chromium vs LibreOffice) are not pixel-identical; thresholds gate regressions, not perfection.

Tune with `--threshold` on `convert --check` and `diff`.

## CI

`.github/workflows/visual-diff.yml` runs:

1. Diff harness unit tests
2. Docker CI image build (`docker/Dockerfile.ci`)
3. sample-deck convert + full-slide diff gate (when convert succeeds)

Failed runs upload `diff-artifacts/` with per-slide browser, PPTX, and diff PNGs.

## Exit codes

| Code | Meaning |
|------|---------|
| 0 | Success |
| 1 | Input contract violation |
| 2 | Browser/runtime unavailable (Playwright or LibreOffice/GS) |
| 3 | Conversion error |
| 4 | Diff failure (PPTX written) |

## Manual verification

Spot-check acceptance examples in PowerPoint:

- AE1: Title slide hero gradient — text editable
- AE2: Radar chart — chart visual + editable labels
- AE3: Timeline — spine + editable phase text
- AE4: Calculator — default bar state + editable outputs
- AE5: Maturity matrix — editable table cells
- AE6: No text trapped in raster backgrounds
