# Linear Maps

Linear Maps generates deterministic, standalone SVG diagrams from JSON. TypeScript is the active renderer. Adobe Illustrator, a server, live SVG text, and external font files are not required.

The production dataset is under `data/lines/`. Original Illustrator exports remain under `rfc-maps/` as immutable regression references; generation never writes to that directory.

## Quick start

Requirements:

- Node.js 22 or newer.
- npm dependencies from `package-lock.json`.
- Bundled Liberation Sans fonts in `assets/fonts/` for generation.
- Playwright Chromium only for the optional browser bounds check.

```sh
npm ci
npm run typecheck
npm test
npm run validate
npm run generate
```

Generated previews are written to `dist/svg/`.

## Commands

| Command | Purpose |
|---|---|
| `npm run validate` | Validate selected JSON without generating SVGs. |
| `npm run generate` | Generate previews in `dist/svg/`. |
| `npm run preview` | Equivalent to `generate`. |
| `npm run typecheck` | Run strict TypeScript checking. |
| `npm test` | Run unit and integration tests. |
| `npm run build` | Compile TypeScript into `dist/`. |
| `npm run visual` | Run the Playwright browser bounds check. |

Filters can be combined:

```sh
npm run validate -- --system "OC Transpo"
npm run validate -- --region Ottawa
npm run validate -- --line "Confederation"
npm run generate -- --system Metrolinx --out /tmp/linear-maps-preview
```

`--system`, `--region`, and `--line` use case-insensitive substring matching. A line must match all supplied filters. `--line` matches either the line ID or `line_name`. `--root DIR` selects another project root, which is useful for fixtures and the samples.

`--out DIR` changes the generated SVG destination. Generation deletes and recreates that directory so filtered runs do not leave stale previews. It refuses the project root and `rfc-maps/`, including anything inside `rfc-maps/`.

Output files are grouped by the sanitized `system` value. The filename is the sanitized `line_name`, followed by a space and sanitized `years` when years are non-empty:

```text
dist/svg/OC Transpo/Line 1 - Confederation Line 2019.svg
```

Generated previews and reports are ignored by Git.

## How the logic works

The active pipeline has five main stages:

```text
data/lines/<system>/stations.json  ─┐
                                    ├─> loadNetwork
    data/lines/<system>/*.json  ────┘       │
                                            ├─ Zod validation
                                            ├─ Station and label resolution
                                            ├─ Optional geometry matching
                                            ├─ Optional network extension
                                            v
                              resolveLayoutConfig
                                            │
                                            v
                 calculateLinearLayout
                 (linear, branching, or advanced)
                                            │
                                            ├─ bundled font metrics
                                            └─ icon assets
                                            v
                              renderSvg + text outlines
                                            │
                                            v
                    dist/svg/<system>/<line>.svg
```

### 1. Load and validate JSON

`src/data/load.ts` discovers system folders in sorted order. Each folder must contain `stations.json`. Other JSON files in that folder are line definitions, except `geometry.json`.

`src/validation/schemas.ts` defines strict Zod schemas. Validation checks required fields, identifier and colour formats, duplicate route stations, missing station references, duplicate line IDs, and registry or line metadata mismatches. Parse and validation errors include the source filename and field path.

The loader resolves each line against its registry:

- Station IDs must exist in the registry unless inline station tokens are used.
- Ordered station IDs are preserved.
- Labels, secondary labels, connections, and icons are resolved from the registry.
- `~` creates explicit label rows.
- `presentation.labels.<station-id>` can override labels and placement for one line.
- Unknown connection references are rejected during loading.

### 2. Resolve presentation

`src/config/resolve.ts` combines line `presentation` values with defaults from `src/config/defaults.ts`.

Defaults include a 1500-unit canvas, 95-unit horizontal padding, an 8-unit route stroke, and 17-unit label text. A line can override canvas dimensions, route styling, label rotation, marker sizes, and other presentation values. See `DATASPEC.md` for the complete field table and reserved fields.

### 3. Calculate layout

`src/layout/linear.ts` chooses the layout strategy:

- **No `geometry.json`:** stations are evenly spaced on a horizontal route.
- **Geometry without advanced fields:** the original branching layout handles shared trunks and automatic lanes.
- **Advanced geometry:** `src/geometry/advanced.ts` handles explicit lanes, splits, merges, shared station positions, and directed segments.

Layout calculates station points, label bounds, connection markers, icon rows, route bounds, and canvas height. Text measurement is injected into layout functions, which keeps those functions independent of file I/O and font loading.

### 4. Load fonts and icons

`src/renderers/svg/fonts.ts` loads the bundled Liberation Sans regular and bold fonts with opentype.js. Text is converted to SVG paths during generation, so published SVGs do not need font files or live `<text>` elements.

`src/assets/icons.ts` loads SVG, PNG, JPG, and JPEG files from `assets/icons/`. The filename without its extension is the asset key. SVG is preferred when multiple formats share a key. Missing referenced icons produce a warning and are skipped; they do not stop generation.

### 5. Serialize SVG

`src/renderers/svg/svg.ts` writes a white background, accessible document title, routes, station markers, labels, connection markers, icons, and optional footer. Coordinates are rounded and XML text is escaped. Icons are embedded as base64 data URLs.

The result is a standalone SVG with no script, external font reference, Illustrator API, or runtime server.

## Data model

A system folder has this structure:

```text
data/lines/
  <system-folder>/
    stations.json       Required station and network registry
    <line-file>.json    One or more line definitions
    geometry.json       Optional route geometry
```

### Registry example

```json
{
  "system": "Demo Transit",
  "region": "Example City",
  "network": {
    "red-line": {
      "label": "Red Line",
      "short_label": "R",
      "color": "#D30F1D"
    }
  },
  "stations": {
    "central": {
      "label": "Central",
      "label2": "Central Station",
      "connections": ["red-line"],
      "icons": ["bus"]
    },
    "park": { "label": "Park" }
  }
}
```

The registry supplies station labels, connections, icons, and network definitions. A connection with a short label of at most two characters renders as a circle. Other connections render as rounded pills.

### Line example

```json
{
  "id": "demo-line",
  "line_name": "Demo Line",
  "years": "Example",
  "color": "#2563EB",
  "stations": ["central", "park"],
  "presentation": {
    "width": 1400,
    "minHeight": 360,
    "baselineY": 180,
    "paddingX": 100,
    "labelMode": "horizontal"
  }
}
```

Line JSON owns station order, route topology, geometry selection, presentation, and line-specific label overrides. The registry supplies shared station metadata.

For multiline labels, use `label`, `label2`, an explicit `labels` array, or `~` row breaks. For example:

```json
{
  "label": "Parliament~Parlement",
  "label2": "Central~Station"
}
```

Automatic balanced wrapping is opt-in with `presentation.autoWrap` and `presentation.maxLabelLines`. Explicit rows and line overrides are preserved.

## Branching geometry

Add `geometry.json` beside the line JSON when a route needs multiple paths or shared stations. The following illustrates the fields used by `samples/line-branching`; its station IDs must exist in that line's registry:

```json
{
  "line": "branch-line",
  "paths": [
    {
      "id": "main-line",
      "color": "#2563EB",
      "stations": ["west", "junction", "east"],
      "lanes": [0, 0, 0]
    },
    {
      "id": "south-branch",
      "color": "#DC2626",
      "stations": ["west", "junction", "south", "east"],
      "lanes": [0, 0, 2, 0],
      "splits": [{ "at": "junction", "lane": 2, "angle": 45 }],
      "merges": [{ "at": "east", "lane": 0, "angle": 45 }]
    }
  ]
}
```

Lane `0` is the trunk. Negative lanes move above it and positive lanes move below it. Advanced geometry also supports explicit station columns and shared station lanes. Geometry changes route rendering only; it does not replace line station order or presentation.

See `DATASPEC.md` for geometry validation and renderer boundaries.

## Optional network extensions

Network configuration is an optional extension, not a replacement for line configuration. A line opts in explicitly with `networkExtension`:

```json
{
  "id": "red-line",
  "line_name": "Red Line",
  "color": "#D30F1D",
  "stations": ["west", "central", "east"],
  "networkExtension": "shared-services"
}
```

The referenced definitions live in a separate project-level file, `network/extensions.json`:

```json
{
  "version": 1,
  "extensions": {
    "shared-services": {
      "id": "shared-services",
      "services": {
        "red-line": { "label": "Red Line", "short_label": "R", "color": "#D30F1D" },
        "gold-line": { "label": "Gold Line", "short_label": "G", "color": "#8F7200" }
      },
      "interchanges": {
        "central": ["red-line", "gold-line"]
      },
      "sharedTrack": {
        "mode": "badges",
        "services": ["red-line", "gold-line"],
        "badgeStations": ["central"]
      }
    }
  }
}
```

Pass `--network-extensions` to load and apply that file:

```sh
npm run generate -- --network-extensions --out /tmp/network-preview
```

Without the flag, network files are not loaded or applied. A line without `networkExtension` is never changed by an extension.

Service IDs referenced by interchanges or shared badges must be defined in the station registry or in the extension's `services` object. The current extension step can:

- Add service definitions to the line's network registry.
- Add interchange connection IDs to selected stations.
- Add service badges at stations listed in `sharedTrack.badgeStations` when `mode` is `badges`.

Line presentation and station-specific label overrides take precedence over extension presentation defaults. Extensions do not change route topology or geometry. `neutral` and `stacked` shared-track modes are accepted by the schema but do not change rendering yet; use line `geometry.json` for shared-track geometry.

See `NETWORK.md` for the detailed extension contract.

## Product and engineering guidance

- [DESIGN.md](DESIGN.md) establishes the transit diagram and editorial design philosophy.
- [ROADMAP.md](ROADMAP.md) organizes future work around product milestones.
- [CAPABILITY_MATRIX.md](CAPABILITY_MATRIX.md) compares documented configuration with actual renderer behavior.
- [AGENTS.md](AGENTS.md) records durable engineering principles.
- [samples/visual-review/README.md](samples/visual-review/README.md) documents ten representative visual scenarios and their review findings.

Run the visual sample review with:

```sh
npx playwright install chromium
npm run visual:samples
```

This generates SVGs, browser reports, and PNG previews without changing production data or `rfc-maps/`.

## Runnable examples

The `samples/` directory contains complete project roots with their own data and font assets. They do not modify the production dataset.

### Basic line

```sh
npm run validate -- --root samples/line-basic
npm run generate -- --root samples/line-basic --out /tmp/linear-map-samples/line-basic
```

This demonstrates a minimal line registry, ordered stations, and line-owned presentation.

### Advanced branching

```sh
npm run validate -- --root samples/line-branching
npm run generate -- --root samples/line-branching --out /tmp/linear-map-samples/line-branching
```

This demonstrates line-owned `geometry.json`, explicit lanes, a split, and a merge. The shared section uses a neutral trunk so the colored branches remain distinct.

### Optional network extension

```sh
npm run validate -- --root samples/network-extension
npm run generate -- --root samples/network-extension \
  --out /tmp/linear-map-samples/network-extension \
  --network-extensions
```

This demonstrates two lines referencing `shared-services`. The extension adds the other line's badge at Central and East. Omit `--network-extensions` to see the lines without those added badges.

See `samples/README.md` for output paths and file-by-file explanations.

## Production assets and visual review

`rfc-maps/` contains original production Illustrator exports. Their paths, filenames, contents, and public URLs are compatibility surfaces and immutable regression references.

Do not replace an original SVG with a generated preview without explicit visual review and a separate publication decision. Tests can verify canvas and route geometry, determinism, and unchanged production files. They do not by themselves establish typographic or visual parity.

The bundled Liberation Sans fonts are unmodified and distributed under the SIL Open Font License. See `assets/fonts/Liberation-LICENSE.txt`.

## Verification and current limits

The test suite covers schemas, linear and advanced geometry, labels, markers, deterministic output, real CLI generation, and the three runnable samples. The production integration tests render all 23 lines and compare canvas and route geometry with the immutable references.

The Playwright check inspects generated element bounds. It is not a pixel comparison or proof of visual parity. Browser bounds checks and automated tests do not replace editorial visual review.

Current limits include:

- No geographic map projection or automatic general transit network layout.
- No general editorial collision avoidance for every label, marker, or station combination.
- `terminalPadding` is accepted by the schema but is not currently used.
- Some archived template tokens are not implemented. Active title and subtitle templates support the tokens listed in `DATASPEC.md`.
- Automatic text wrapping is opt-in rather than a universal wrapping policy.
- Missing icon assets are warned about and skipped.

For the complete schema and reserved fields, see `DATASPEC.md`. For the implementation flow, see `ARCHITECTURE.md`.
