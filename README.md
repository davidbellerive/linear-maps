# Linear Maps

Deterministic SVG generation for editorial linear transit diagrams. TypeScript is the active renderer, and JSON under `data/lines/` is the only source of line and station data. Adobe Illustrator is not required.

The renderer is intentionally linear. It spaces an ordered list of stations along one horizontal route; it does not yet lay out branching routes or geographic geometry.

## Requirements and setup

- Node.js 22 or newer.
- npm dependencies from `package-lock.json`.
- Bundled Liberation Sans fonts in `assets/fonts/` for generation.
- Playwright Chromium only for the optional browser bounds check.

```sh
npm ci
npm run typecheck
npm test
npm run validate
```

## Commands

```sh
# Validate every selected JSON file without generating SVGs.
npm run validate

# Generate all previews in dist/svg/.
npm run generate

# Equivalent preview command.
npm run preview

# Run the Playwright browser bounds check after generation.
npx playwright install chromium
npm run visual
```

Generation and validation accept these filters:

```sh
npm run validate -- --system "OC Transpo"
npm run validate -- --region Ottawa
npm run validate -- --line "Confederation"
npm run generate -- --system Metrolinx --out /tmp/linear-maps-preview
```

`--system`, `--region`, and `--line` use case-insensitive substring matching. If several filters are supplied, a line must match all of them. `--line` matches either the line ID or `line_name`. `--root DIR` selects another project root and is primarily useful for fixtures or alternate checkouts.

`--out DIR` changes the generated SVG destination. Generation deletes and recreates that output directory so filtered runs do not leave stale previews. It refuses the project root and `rfc-maps/`, including anything inside `rfc-maps/`.

Generated files are grouped by the sanitized `system` value. The filename is the sanitized `line_name`, followed by a space and sanitized `years` when years are non-empty. For example:

```text
dist/svg/OC Transpo/Line 1 - Confederation Line 2019.svg
```

`npm run build` compiles TypeScript into `dist/`. Generated SVG previews and reports are ignored by Git.

## Production assets

`rfc-maps/` contains the original production Illustrator exports. Their paths, filenames, contents, and public URLs are compatibility surfaces and immutable regression references. The TypeScript generator never writes to that directory.

Do not replace an original SVG with a generated preview without explicit visual review and a separate publication decision. Tests can verify canvas and route geometry, determinism, and unchanged production files; they do not by themselves establish typographic or visual parity.

The bundled Liberation Sans fonts are unmodified and distributed under the SIL Open Font License; see `assets/fonts/Liberation-LICENSE.txt`. Station names, titles, subtitles, connection labels, and footers are converted to SVG paths. Published SVGs do not need those font files or JavaScript. Embedded icon assets, when used, are base64 data URLs.

## Data and layout

See [DATASPEC.md](DATASPEC.md) for the complete JSON schema, examples, defaults, and renderer limitations. See [ARCHITECTURE.md](ARCHITECTURE.md) for the data flow and verification design.

The checked-in line presentations currently use `width`, `minHeight`, `baselineY`, and `paddingX` to preserve the established reference canvas geometry. These are JSON calibration values, not a runtime dependency on Illustrator or on reading `rfc-maps/`.

## Current capabilities and limits

The active renderer supports:

- Ordered, non-duplicated station IDs with at least two stations per line.
- Single- and multi-row station labels, including `label2`, explicit `labels`, and manual `~` breaks.
- Per-line label rotation and offsets plus station-specific label, rotation, and offset overrides.
- A title, subtitle, and footer converted to outlines.
- Connection circles or pills below station markers.
- Multiple icons below stations, wrapped into centered rows with per-icon scaling.
- SVG, PNG, JPG, and JPEG icon files embedded into generated SVGs.

Important limits are documented in `DATASPEC.md`. In particular, automatic text wrapping is not implemented, `position`, `terminalPadding`, and `showFooter` are accepted by the schema but are not currently honored, and some template tokens and marker configuration remain fixed. Missing icon assets cause generation to fail rather than being silently skipped. Branching geometry is implemented through optional `geometry.json` files; absent geometry preserves linear rendering.

## Verification status

CI runs strict type checking, unit and integration tests, schema validation for all 23 lines, TypeScript compilation, deterministic generation of all 23 previews, and the Playwright browser bounds check. The integration tests compare generated canvas and route geometry with the immutable production references; CI separately checks that generation leaves `rfc-maps/` unchanged.

Feature tests use separate fixtures; the checked-in production dataset does not currently exercise multi-row labels, icons, connections, or network entries. Successful generation and browser bounds checks do not prove visual parity. Visual review remains required before publishing a generated SVG as a production replacement.
