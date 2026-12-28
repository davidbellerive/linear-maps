# Linear Maps

Linear Maps generates deterministic, standalone SVG transit diagrams from JSON. TypeScript is the active renderer. Adobe Illustrator, a server, live SVG text, and external font files are not required at runtime.

It is designed for individual line diagrams and related services. It is not a geographic map, an automatic network layout engine, a route planner, or a general vector drawing editor.

## Five-minute first map

Requirements: Node.js 22 or newer and npm. From a Linear Maps source checkout:

```sh
npm ci
npm run init -- my-first-map
npm run diagnose -- --root my-first-map
npm run generate -- --root my-first-map
```

The generated SVG is:

```text
my-first-map/dist/svg/Example Transit/Blue Line.svg
```

Open it in a browser or vector editor. Edit `data/lines/demo/stations.json` for station names, connections, and icons, and `data/lines/demo/line.json` for station order, line identity, colour, and presentation. Run generation again after editing.

If you have installed the CLI package locally, use `linear-maps` in place of the npm scripts:

```sh
linear-maps init my-first-map
linear-maps diagnose --root my-first-map
linear-maps generate --root my-first-map
```

## User guides

- [Getting started](docs/getting-started.md): the five-minute workflow and output-safety behavior.
- [First-map tutorial](docs/tutorial.md): labels, station order, interchanges, and a branch.
- [Configuration](docs/configuration.md): project layout, presentation fields, precedence, and diagnostics.
- [Advanced geometry](docs/advanced-geometry.md): branches, merges, shared stations, and continuity.
- [Visual showcase](docs/showcase.md): reviewed example images and acceptance limits.
- [Runnable samples](samples/README.md): complete small projects for basic lines, branching, and network extensions.

## Commands

| Command | Purpose |
|---|---|
| `npm run init -- NAME` | Create an independent starter map in `NAME/`. |
| `npm run validate -- --root DIR` | Validate JSON and station references without rendering. |
| `npm run diagnose -- --root DIR` | Check configuration, fonts, icons, and potential visual collisions. |
| `npm run generate -- --root DIR` | Render selected lines to standalone SVG files. |
| `npm run preview -- --root DIR` | Alias for `generate`. |
| `npm run typecheck` | Run strict TypeScript checking. |
| `npm test` | Run unit and integration tests. |
| `npm run build` | Compile TypeScript and copy bundled font assets. |
| `npm run visual:samples` | Generate and inspect the visual review samples with Playwright Chromium. |
| `npm run package:smoke` | Verify a locally packed CLI installation without publishing it. |

Filters can be combined:

```sh
npm run validate -- --system "OC Transpo"
npm run validate -- --region Ottawa
npm run generate -- --system Metrolinx --out /tmp/linear-maps-preview
```

`--system`, `--region`, and `--line` use case-insensitive substring matching. A line must match all supplied filters. `--line` matches either the line ID or `line_name`.

## Output safety

Generation writes SVG files and a manifest in the output directory. It preserves unrelated files and refuses to overwrite an untracked or modified file with the same generated name. Filtered generation retains other generated maps by default. Use `--clean` only when you want to prune unchanged generated SVG files omitted from the current run.

The output directory cannot contain the project root, `data/`, `assets/`, `rfc-maps/`, source code, tests, or other protected project paths. See [Getting started](docs/getting-started.md) for the complete workflow.

## Data model

A system folder has this structure:

```text
data/lines/
  <system-folder>/
    stations.json       Required station and network registry
    <line-file>.json    One or more line definitions
    geometry.json       Optional route geometry
```

The registry supplies station labels, connections, icons, and network definitions. Line JSON owns station order, route topology, geometry selection, presentation, and line-specific label overrides.

For multilingual or multiline labels, use `label`, `label2`, an explicit `labels` array, or `~` row breaks. Automatic balanced wrapping is opt-in with `presentation.autoWrap` and `presentation.maxLabelLines`; explicit rows and overrides are preserved.

See [Configuration](docs/configuration.md) for common presentation fields and [Advanced geometry](docs/advanced-geometry.md) for route geometry.

## Shared infrastructure and continuity

Shared identical segments render once as a neutral trunk by default. With `layout.trunkStyle: "stacked"`, each route retains its colour and shared interiors remain separated while station anchors stay fixed. Each colored route should remain one connected polyline through shared and branch-only sections.

`diagnose` reports disconnected colored route IDs and potential label, marker, station, route, and canvas collisions. These checks supplement, rather than replace, visual review at full size.

## Optional network extensions

A line can explicitly reference a network extension with `networkExtension`. The referenced definitions live in `network/extensions.json` and are loaded only with `--network-extensions`.

Extensions can add services, interchange connections, and badges. Line presentation and station overrides take precedence. Extensions do not change route topology or geometry. `neutral` and `stacked` extension `sharedTrack.mode` values are reserved; use line `geometry.json` for shared-track geometry. See [NETWORK.md](NETWORK.md) and the [network-extension sample](samples/network-extension/).

## Visual review and production assets

The curated [showcase](docs/showcase.md) links to reviewed PNG examples. The ten-scenario review collection is under `samples/visual-review/` and can be regenerated with:

```sh
npx playwright install chromium
npm run visual:samples
```

`rfc-maps/` contains original production Illustrator exports. Their paths, filenames, contents, and public URLs are compatibility surfaces and immutable regression references. Do not replace an original SVG with a generated preview without explicit visual review and a separate publication decision.

The bundled Liberation Sans fonts are unmodified and distributed under the SIL Open Font License. See `assets/fonts/Liberation-LICENSE.txt`.

## Current limits

- No geographic map projection or automatic general transit network layout.
- No general editorial collision avoidance for every label, marker, or station combination.
- `terminalPadding` is accepted by the schema but is not currently used.
- Some archived template tokens are not implemented.
- Automatic text wrapping is opt-in rather than a universal wrapping policy.
- Missing icon assets are warned about and skipped.
- Intermediate Bézier control points and arbitrary marker placement remain planned capabilities.

See [CAPABILITY_MATRIX.md](CAPABILITY_MATRIX.md) for current configuration support and [DATASPEC.md](DATASPEC.md) for the complete schema and reserved fields.

## Engineering references

- [ARCHITECTURE.md](ARCHITECTURE.md): implementation flow and module boundaries.
- [DESIGN.md](DESIGN.md): transit diagram and editorial design principles.
- [ROADMAP.md](ROADMAP.md): product milestones and remaining work.
- [AGENTS.md](AGENTS.md): durable engineering principles and repository constraints.

## Verification

From a clean source checkout:

```sh
npm ci
npm run typecheck
npm test
npm run validate
npm run build
npm run package:smoke
npx playwright install chromium
npm run visual:samples
```

The production integration tests render all 23 lines and compare canvas and route geometry with the immutable references. Browser checks inspect element bounds; they are not a pixel comparison or proof of visual parity. Editorial visual review remains necessary for publication decisions.
