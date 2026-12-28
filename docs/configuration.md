# Configuration guide

## Project layout

```text
project/
  data/lines/<system-folder>/
    stations.json
    line.json
    geometry.json       optional
  assets/fonts/         optional overrides
  assets/icons/         optional icons
  network/extensions.json  optional network extensions
```

Each system folder needs `stations.json`. Other JSON files in that folder are line definitions, except `geometry.json`. Line IDs must be unique across the loaded project.

## Ownership and precedence

The station registry supplies labels, connections, icons, and network definitions. Line JSON owns station order, line identity, colour, geometry selection, presentation, and line-specific label overrides.

For presentation values, an explicit line value wins over an extension default. A station label override wins over the registry label for that line. Network extensions are optional and are applied only with `--network-extensions`.

## Common presentation fields

| Field | Purpose |
|---|---|
| `width`, `minHeight` | Canvas width and minimum height in SVG units. |
| `paddingX`, `baselineY` | Horizontal padding and initial trunk position. |
| `lineStroke`, `stationRadius`, `stationStroke` | Route and station marker styling. |
| `labelMode` | `horizontal`, `vertical`, or `angled`. |
| `labelRotation`, `labelTilt` | Explicit rotation or tilt for angled labels. |
| `labelFontSize`, `labelLineHeight`, `labelClearance` | Label typography and spacing. |
| `labelXOffset`, `labelYOffset` | Line-level label offsets. |
| `labels` | Per-station label and placement overrides. |
| `autoWrap`, `maxLabelLines` | Opt-in balanced wrapping for a single unwrapped source label. |
| `showTitle`, `showSubtitle`, `showFooter` | Optional header and footer visibility. |
| `showConnections`, `showIcons` | Optional marker visibility. |
| `connectionSize`, `iconSize` | Marker dimensions. |
| `maxIconsPerRow`, `iconXGap`, `iconYGap`, `iconYOffset` | Icon row layout. |

A per-station override can set `labels`, `position`, `rotation`, `xOffset`, and `yOffset`:

```jsonc
"presentation": {
  "labelMode": "horizontal",
  "labels": {
    "central": {
      "position": "below",
      "yOffset": -12
    }
  }
}
```

Use explicit rows with `~` when the editorial break is known. Automatic wrapping is opt-in and does not rewrite explicit rows or overrides.

## Defaults and minimal configuration

A line with no `presentation` object uses simple defaults: horizontal labels, a 1200 by 240 minimum canvas, and only the line-name title. No subtitle or footer is added automatically. A populated presentation retains the established legacy defaults, so existing production configurations do not change appearance.

For a minimal map, the line definition can be just:

```json
{
  "id": "blue-line",
  "line_name": "Blue Line",
  "color": "#2563EB",
  "stations": ["central", "museum"]
}
```

The starter project created by `init` makes the common settings explicit and provides a usable canvas configuration. Use `labelMode: "horizontal"` when you want to override another default. Existing production configurations retain their established defaults; changing renderer defaults would change existing output, so custom presentations should name the fields they need.

## Reserved and unsupported fields

`terminalPadding` is accepted by the schema but is not currently used by layout. Some archived template tokens are not implemented. See `DATASPEC.md` and `CAPABILITY_MATRIX.md` for the complete compatibility record.

Network extension `sharedTrack.mode` values `neutral` and `stacked` are reserved for future rendering behavior. Use line `geometry.json` and its `layout.trunkStyle` for shared-track geometry. Badge mode is implemented.

## Validate, diagnose, and generate

```sh
linear-maps validate --root .
linear-maps diagnose --root .
linear-maps generate --root . --out /tmp/linear-maps-preview
```

Filters can be combined:

```sh
linear-maps generate --root . --system "OC Transpo" --region Ottawa --line "Confederation"
```

Filters use case-insensitive substrings. `--line` matches a line ID or line name. `--out` selects a different output directory.

Generation preserves unrelated files and refuses conflicting untracked or modified outputs. `--clean` prunes only unchanged generated SVG files omitted from the current run. See [Getting started](getting-started.md) for the complete output-safety workflow.

## Fonts and icons

Bundled Liberation Sans fonts are used when project overrides are absent. Project overrides belong in `assets/fonts/` and must be licensed Liberation Sans Regular and Bold TTFs. Text is converted to SVG paths during generation.

Icons belong in `assets/icons/`. The filename without its extension is the icon key. SVG is preferred when multiple formats share a key. Missing icons produce a warning and are skipped during generation; correct the source reference or add the asset.
