# Follow-up work — visual quality

Post-ship analysis for the sample deck conversion on `feat/html-to-pptx-cli`, after the NoNamespace OPC fix (`8155ab4`).

## Documents

| File | Description |
|------|-------------|
| **[2026-06-18-visual-quality-fix-prompt.md](./2026-06-18-visual-quality-fix-prompt.md)** | **Start here** — synthesized P0/P1/P2 issues, root causes, copy-paste agent fix prompt, parallel breakdown, verification checklist |
| [analysis-visual-diff.md](./analysis-visual-diff.md) | Full-slide diff harness results (1/27 pass at 0.01 threshold) |
| [analysis-text-fidelity.md](./analysis-text-fidelity.md) | Text measurement, double-text, R5–R8 / AE6 gaps |
| [analysis-compositor-layers.md](./analysis-compositor-layers.md) | Decompose, raster, native mappers, hybrid rendering |
| [analysis-sample-slides.md](./analysis-sample-slides.md) | 27-slide inventory, registry coverage, component risks |
| [improvements-2026-06-18.md](./improvements-2026-06-18.md) | Week 1–2 quick wins: CI, Sharp, pino, cacache, css-tree, XSD |
| [architecture-reliability-2026-06-18.md](./architecture-reliability-2026-06-18.md) | Week 3–6 roadmap: text fidelity, subprocess hardening, checkpoint/resume |

## Quick status (2026-06-18)

- **Branch:** `feat/html-to-pptx-cli`
- **Output:** `out.pptx` (~4.7 MB) — opens in PowerPoint; OPC valid
- **Diff gate:** 1 / 27 slides pass at `maxDiffPixelRatio` 0.01
- **Issue counts:** P0 = 10, P1 = 10, P2 = 6

## Commands

```bash
npm run build
./bin/html2pptx convert fixtures/sample-deck/index.html -o out.pptx
./bin/html2pptx diff fixtures/sample-deck/index.html out.pptx --keep diff-artifacts --threshold 0.01
```

Worst diff artifacts: `diff-artifacts/slide-09-*`, `slide-16-*`, `slide-25-*`.
