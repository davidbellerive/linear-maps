# Visual review samples

This is an independent sample project for editorial and geometry review. It contains ten line fixtures and does not modify production `data/` or `rfc-maps/`.

## Run

From the repository root:

```sh
npm ci
npx playwright install chromium
npm run visual:samples
```

The script generates SVGs under `samples/visual-review/generated/`, writes browser bounds and label-intersection results to `generated/reports/visual-review.json`, and writes actual PNG previews to `samples/visual-review/previews/`.

`generated/` is ignored. The PNGs in `previews/` are versioned review artifacts so the visual findings can be inspected without rerunning the renderer.

## Scenarios

| Scenario | Fixture | What it examines |
|---|---|---|
| 1 | `01-minimal` | Minimal two-station line and simple configuration |
| 2 | `02-conventional` | Conventional horizontal station rhythm |
| 3 | `03-dense-labels` | Long multilingual labels and explicit rows |
| 4 | `04-markers` | Interchange badges and multiple icon rows |
| 5 | `05-fork` | A simple fork with a shared section |
| 6 | `06-directions` | Branches departing in opposing directions |
| 7 | `07-merge` | Branches arriving at a declared merge station |
| 8 | `08-shared-routes` | Partial shared routes and service identity |
| 9 | `09-editorial` | Non-uniform station columns and lane geometry |
| 10 | `10-combined` | Dense labels, markers, branches, and shared sections together |

## Review findings

Reviewed on 2026-12-27 using the rendered PNGs, not only SVG source or bounding-box checks.

- The minimal and conventional samples establish a clear baseline with no clipping or label intersections. Their final canvas settings were reviewed to reduce unnecessary vertical whitespace.
- The dense multilingual sample preserves explicit rows and remains readable at full size.
- The marker sample shows stacked service badges and centered icon rows without clipping.
- The fork and opposing-direction samples keep branch departures legible.
- The merge sample initially exposed a renderer defect: connectors flattened before reaching the declared merge station. `src/geometry/advanced.ts` was corrected so merge connectors arrive diagonally at the station, with a regression test in `tests/integration/advanced-geometry.test.ts`.
- The shared-route and editorial samples demonstrate neutral and stacked shared-track choices and non-uniform station spacing.
- The combined sample remains a stress test for dense labels, markers, branches, and shared sections. It is legible at full size but intentionally dense; it requires editorial review before any production use.

## Acceptance limits

Browser checks report element clipping and detected label intersections. They do not prove optical alignment, colour-independent readability, or publication quality. The PNGs and the notes above are the visual acceptance record; generated SVGs remain previews, not replacements for production references.

See `DESIGN.md` for the design philosophy and `CAPABILITY_MATRIX.md` for current configuration support and limitations.
