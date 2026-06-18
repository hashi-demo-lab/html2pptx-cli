# Quality loop — iteration log (append-only)

Branch: feat/quality-loop-2026-06-18 · Rubric: docs/quality-rubric.md

| # | Target | Metric before → after | Score Δ | Accept/Revert |
|---|--------|----------------------|---------|---------------|
| 0 | BASELINE (local fonts wired; scorer built) | D1 7.52/35, pass@1% 0/27, score 39.1/100 | — | baseline |
| 1 | Clear stale `data-html2pptx-layer-source` markers per decompose (capture mis-targeted earlier slide; dark full-bleed bg blanked to white) | slides 6/15/22/23 91%→0.55-2.04%; D1 7.52→10.63; pass@1% 0→1 | +3.11 | ACCEPT |
