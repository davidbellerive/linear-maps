# Architecture

## Design goals

The active implementation is a deterministic, local TypeScript pipeline. It converts JSON line and station data into standalone SVG previews without Illustrator, a runtime server, live text, external fonts, or client-side JavaScript.

Line JSON remains the primary map definition. It owns station order, topology selection, geometry, presentation, and line-specific label overrides. Optional network configuration is loaded and applied separately only when explicitly requested.

## Data flow

```text
data/lines/<system>/stations.json  ─┐
                                    ├─> loadNetwork
    data/lines/<system>/*.json  ────┘       │
                                            ├─ Zod validation and reference checks
                                            ├─ Label, connection, and icon resolution
                                            ├─ Optional geometry matching
                                            ├─ Optional network extension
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

`src/validation/schemas.ts` defines strict Zod schemas for registries, lines, station definitions, icons, network entries, presentation overrides, geometry, and optional network extension files. `src/validation/index.ts` adds source filenames and field paths to parse and validation errors.

The loader then resolves the dataset:

- Filters systems, regions, and lines using case-insensitive substring matching.
- Rejects duplicate line IDs and registry or line metadata mismatches.
- Resolves station IDs against the registry and rejects missing stations unless inline station tokens are used.
- Splits registry labels on `~`, trims pieces, and removes empty pieces.
- Deduplicates each station's connection IDs.
- Rejects unknown connection IDs, except for the current line's own ID, which is filtered during layout.
- Applies `presentation.labels.<station-id>` to the resolved station.
- Sorts resolved lines by system, region, and ID.

`geometry.json` is excluded from line discovery. It is validated and attached to a line when its explicit `line` reference or unambiguous station set matches. Lines without matching geometry retain linear rendering.

### 2. Presentation resolution

`src/config/resolve.ts` combines the optional line `presentation` with `defaultLayoutConfig` from `src/config/defaults.ts`.

The resolver maps canvas, route, label, connection, and icon size fields into the layout configuration. Some mode and offset fields are handled directly by `calculateLinearLayout` or label layout. The schema also contains reserved fields that this pipeline does not consume; `DATASPEC.md` identifies those fields.

### 3. Layout selection

`src/layout/linear.ts` exports `calculateLinearLayout`. Given a resolved line, a text measurer, and a layout configuration, it selects a geometry strategy:

- No geometry uses the linear route layout.
- Geometry without advanced fields uses `src/geometry/branching.ts`.
- Explicit lanes, merges, global station positions, or lane-specific splits use `src/geometry/advanced.ts`.

The resulting layout model contains canvas dimensions, content bounds, station points, route paths, label positions, marker positions, and title, subtitle, and footer text layouts.

The function uses SVG coordinates, where Y increases downward. It performs no file I/O and does not call Illustrator. Text measurement is injected through `TextMeasurer`, which keeps layout tests independent of font files.

`src/geometry/types.ts` contains shared point, bounds, route, and model interfaces. `src/layout/labels.ts` handles explicit multiline rows, opt-in balanced wrapping, label bounds, and deterministic adjustment for detected label intersections. `src/layout/markers.ts` handles connection stacks and configurable icon scaling and centered rows. `src/layout/common.ts` finalizes content bounds, vertical translation, headers, footers, and artboard height.

### 4. Optional network extensions

`src/network/extensions.ts` loads `network/extensions.json` only when the CLI receives `--network-extensions`.

A line opts in by naming an extension in its `networkExtension` field. After ordinary line loading, `applyNetworkExtension` can add service definitions, interchange connection IDs, and service badges. It merges extension presentation defaults before line presentation so line values take precedence.

The extension step does not change line station order, route paths, or geometry. Without the CLI flag, extension files are not loaded or applied. Lines without an explicit extension reference remain unchanged.

### 5. Fonts and text outlines

`src/renderers/svg/fonts.ts` loads only the bundled Liberation Sans regular and bold fonts from `assets/fonts/`. It uses opentype.js for text measurement and path generation.

Because text is outlined, generated SVGs contain paths rather than live `<text>` elements and do not require font files at view time. Font loading is a generation-time dependency.

### 6. SVG serialization

`src/renderers/svg/svg.ts` serializes the layout model into deterministic SVG. It writes a white background, an accessible document title, route and station primitives, outlined labels and text, connection circles or pills, and embedded icon images.

The SVG root uses fixed numeric `width`, `height`, and `viewBox` values. Coordinates are rounded during serialization, and XML text is escaped. There are no scripts, external font references, or Illustrator APIs in the output.

`src/assets/icons.ts` loads supported icon files from `assets/icons/` and embeds their bytes as data URLs. SVG is preferred over PNG and JPEG when formats share a key. The CLI warns about missing referenced assets and skips them during layout.

### 7. CLI and protected output

`src/cli/index.ts` parses `validate`, `generate`, `preview`, and `visual` command names. Validation loads the selected network and exits without creating fonts, icons, or SVG output. The other CLI command names currently follow the generation path; the browser check is invoked separately by `npm run visual`, which runs `scripts/visual-check.mjs`.

Generation resolves layout configuration, measures text with the bundled fonts, loads icon assets, renders each SVG, and writes files grouped by system. Before writing, it refuses the project root and `rfc-maps/` or any directory inside `rfc-maps/`. It removes and recreates the selected output directory to prevent stale previews after filtered or renamed runs.

The `visual` npm script uses Playwright Chromium to inspect generated SVG element bounds and write `dist/reports/visual-bounds.json`. It is a browser bounds check, not a pixel comparison or proof of visual parity.

## Verification architecture

The test suite has two levels:

1. **Unit tests** exercise schemas, linear and advanced geometry, labels, marker layout, configuration, deterministic output, and network extension application with controlled fixtures and text metrics.
2. **Integration tests** load the authoritative dataset, render all 23 lines with bundled fonts and assets, check standalone deterministic SVG output, and compare canvas and route geometry with the immutable files in `rfc-maps/`. Additional fixtures exercise the CLI, advanced geometry, network loading, and runnable samples.

Feature fixtures are separate from the production dataset because the checked-in data currently does not exercise multi-row labels, icons, connections, network entries, or geometry files.

CI runs type checking, tests, dataset validation, compilation, generation, browser bounds checks, and a Git diff check for `rfc-maps/`. These checks protect route geometry, deterministic output, and production assets, but they do not replace editorial visual review.

## Archived implementation

The archived ExtendScript implementation, legacy dataspec, configuration, and tests are under `references/illustrator/`. They are not active dependencies and are excluded from TypeScript compilation and Vitest discovery.

Original production SVGs remain in `rfc-maps/` as immutable regression references. Generated previews belong in `dist/` and must not be published over those references without explicit visual review and a separate publication decision.
