# Architecture

## Design goals

The active implementation is a deterministic, local TypeScript pipeline. It converts JSON line and station data into standalone SVG previews without Illustrator, a runtime server, live text, external fonts, or client-side JavaScript.

The current geometry model is deliberately linear: one ordered route with evenly spaced stations on a horizontal baseline. The SVG serializer currently accepts the linear layout model, and branching topology and geometry files are not yet implemented.

## Data flow

```text
data/lines/<system>/stations.json  ─┐
                                    ├─> loadNetwork
    data/lines/<system>/*.json  ────┘       │
                                            ├─ Zod validation and reference checks
                                            ├─ Label, connection, and icon resolution
                                            v
                              resolveLayoutConfig
                                            │
                                            v
                              calculateLinearLayout
                                            │
                                            ├─ bundled FontLibrary metrics
                                            └─ icon assets loaded before rendering
                                            v
                              renderSvg + FontLibrary outlines
                                            v
                              dist/svg/<system>/<line>.svg
```

### 1. JSON loading and validation

`src/data/load.ts` discovers sorted system folders under `data/lines/`, reads each `stations.json`, and treats other JSON files except `geometry.json` as line definitions.

`src/validation/schemas.ts` defines strict Zod schemas for registries, lines, station definitions, icons, network entries, and presentation overrides. `src/validation/index.ts` adds source filenames and field paths to parse and validation errors.

The loader then resolves the dataset:

- Filters systems, regions, and lines using case-insensitive substring matching.
- Rejects duplicate line IDs and registry/line metadata mismatches.
- Resolves station IDs against the registry and rejects missing stations.
- Splits registry labels on `~`, trims pieces, and removes empty pieces.
- Deduplicates each station's connection IDs.
- Rejects unknown connection IDs, except for the current line's own ID, which is filtered during layout.
- Applies `presentation.labels.<station-id>` to the resolved station.
- Sorts resolved lines by system, region, and ID.

`geometry.json` is excluded from line discovery but has no active parser or branching behavior.

### 2. Presentation resolution

`src/config/resolve.ts` combines the optional line `presentation` with `defaultLinearConfig` from `src/layout/linear.ts`.

The resolver maps canvas, route, label, connection, and icon size fields into the layout configuration. Some mode and offset fields are handled directly by `calculateLinearLayout`; others are converted during resolution. The schema also contains reserved fields that this pipeline does not consume, and `DATASPEC.md` identifies them explicitly.

### 3. Pure linear layout

`src/layout/linear.ts` exports `calculateLinearLayout`. Given a resolved line, a text measurer, and a layout configuration, it returns a layout model containing:

- Canvas dimensions and content bounds.
- Route endpoints and station points.
- Multi-row label positions, rotations, scales, and bounds.
- Connection and icon marker positions and sizes.
- Title, subtitle, and footer text layouts.

The function uses SVG coordinates, where Y increases downward. It performs no file I/O and does not call Illustrator. Text measurement is injected through `TextMeasurer`, which keeps layout tests independent of font files.

The layout spaces stations evenly, calculates label bounds, applies limited terminal adjustment, stacks connection markers, wraps icons into centered rows, and expands the canvas when header or marker content requires more room. It does not implement automatic text wrapping, general label collision avoidance, or branching lanes.

`src/geometry/linear.ts` contains a reusable pure linear geometry helper. `src/geometry/types.ts` contains points, bounds, path/model interfaces, and bounds helpers. The geometry model interfaces are extension points, not evidence that branching is active.

### 4. Fonts and text outlines

`src/renderers/svg/fonts.ts` loads only the bundled Liberation Sans regular and bold fonts from `assets/fonts/`. It uses opentype.js for text measurement and path generation.

Because text is outlined, generated SVGs contain paths rather than live `<text>` elements and do not require font files at view time. Font loading is a generation-time dependency.

### 5. SVG serialization

`src/renderers/svg/svg.ts` serializes the layout model into deterministic SVG. It writes a white background, an accessible document title, route and station primitives, outlined labels and text, connection circles or pills, and embedded icon images.

The SVG root uses fixed numeric `width`, `height`, and `viewBox` values. Coordinates are rounded during serialization, and XML text is escaped. There are no scripts, external font references, or Illustrator APIs in the output.

`src/assets/icons.ts` loads supported icon files from `assets/icons/` and embeds their bytes as data URLs. Missing assets and duplicate asset keys are errors in the current implementation.

### 6. CLI and protected output

`src/cli/index.ts` parses `validate`, `generate`, `preview`, and `visual` command names. Validation loads the selected network and exits without creating fonts, icons, or SVG output. The other CLI command names currently follow the generation path; the browser check is invoked separately by `npm run visual`, which runs `scripts/visual-check.mjs`.

Generation resolves layout configuration, measures text with the bundled fonts, loads icon assets, renders each SVG, and writes files grouped by system. Before writing, it refuses the project root and `rfc-maps/` or any directory inside `rfc-maps/`. It removes and recreates the selected output directory to prevent stale previews after filtered or renamed runs.

The `visual` npm script uses Playwright Chromium to inspect generated SVG element bounds and write `dist/reports/visual-bounds.json`. It is a browser bounds check, not a pixel comparison or proof of visual parity.

## Verification architecture

The test suite has two levels:

1. **Unit tests** exercise schemas, linear geometry, labels, marker layout, configuration, and deterministic output with controlled fixtures and text metrics.
2. **Integration tests** load the authoritative dataset, render all 23 lines with bundled fonts and assets, check standalone deterministic SVG output, and compare canvas and route geometry with the immutable files in `rfc-maps/`.

Feature fixtures are separate from the production dataset because the checked-in data currently does not exercise multi-row labels, icons, connections, or network entries.

CI runs type checking, tests, dataset validation, compilation, generation, browser bounds checks, and a Git diff check for `rfc-maps/`. These checks protect route geometry, deterministic output, and production assets, but they do not replace editorial visual review.

## Archived implementation

The archived ExtendScript implementation, legacy dataspec, configuration, and tests are under `references/illustrator/`. They are not active dependencies and are excluded from TypeScript compilation and Vitest discovery.

Original production SVGs remain in `rfc-maps/` as immutable regression references. Generated previews belong in `dist/` and must not be published over those references without explicit visual review and a separate publication decision.

## Implemented feature modules

- `src/layout/labels.ts` handles explicit multiline rows, opt-in balanced wrapping, label bounds, and deterministic collision adjustment.
- `src/layout/markers.ts` handles connection stacks and configurable icon scaling and centered rows.
- `src/geometry/branching.ts` preserves the original shared-trunk, automatic-lane, angled-split, and route-bounds behavior for legacy geometry files.
- `src/geometry/advanced.ts` handles opt-in advanced geometry with explicit per-path lanes, multiple splits, merges, global station columns, shared station lanes, and directed route segments. `src/layout/linear.ts` selects it only when an advanced field is present.
- `src/layout/common.ts` finalizes content bounds, vertical translation, headers, footers, and artboard height.
