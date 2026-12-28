# Data specification

## Scope and status

The active TypeScript renderer reads line JSON from `data/lines/`. With the explicit `--network-extensions` flag, it also reads the project-level `network/extensions.json` file. It does not read CSV, the archived Illustrator configuration, or production SVGs while generating a map.

The schema and the renderer are documented separately where they differ. In particular, a field can be accepted by Zod but still be reserved for a future renderer. The tables below identify those fields rather than implying that every accepted field currently changes the SVG.

The active renderer supports straight linear routes and optional geometry-driven branching with shared trunks, colored paths, angled splits, parallel lanes, and automatic artboard expansion.

## Directory layout and discovery

```text
data/lines/
  <system-folder>/
    stations.json       Required system registry
    <line-file>.json    One or more line definitions
```

- System folders are discovered in sorted order. Each folder must contain `stations.json`.
- Every other `.json` file in a system folder is treated as a line file, except `geometry.json`.
- `geometry.json` is validated and loaded when it targets a line explicitly by `line` or unambiguously by its station set. Lines without geometry retain the linear renderer.
- A line may include an optional `networkExtension` string. This is only a reference; network files are not implicitly loaded or merged.
- Network extension configuration belongs in a separate project-level `network/extensions.json` file. It is loaded only when the CLI is invoked with `--network-extensions`.
- Line IDs must be unique across the loaded dataset.
- A line must reference at least two station IDs, and a station ID cannot occur more than once in one line.
- Station and network IDs use the identifier rules below.

### Identifiers and colours

Identifiers are trimmed strings of 1 to 160 characters. They must start with an ASCII letter or number and may then contain ASCII letters, numbers, dots, underscores, and hyphens. For example, `line-1`, `station.a`, and `bus_rapid` are valid; labels containing spaces are not valid IDs.

Colours must match `#RRGGBB`, with six hexadecimal digits. The loader normalizes line colours to uppercase for rendering.

Unknown fields are rejected by the strict Zod schemas. JSON parse errors and schema errors include the source filename and field path.

## Optional network extension reference

Line JSON remains the primary definition of station order, topology, geometry, presentation, and labels. The optional top-level `networkExtension` field names an extension in the separate network file:

```json
{
  "id": "combined-line",
  "line_name": "Combined Line",
  "color": "#2563EB",
  "stations": ["west", "central", "east"],
  "networkExtension": "shared-services"
}
```

The separate file has this shape:

```json
{
  "version": 1,
  "extensions": {
    "shared-services": {
      "id": "shared-services",
      "interchanges": { "central": ["line-1", "line-3"] },
      "sharedTrack": {
        "mode": "badges",
        "services": ["line-1", "line-3"],
        "badgeStations": ["central"]
      }
    }
  }
}
```

Network extensions can add service and interchange context. They do not replace line topology or geometry. Line presentation and station overrides take precedence over extension defaults. In `badges` mode, `services` and `badgeStations` are required. The `neutral` and `stacked` modes are accepted but do not change rendering yet. See [NETWORK.md](NETWORK.md) and [samples/README.md](samples/README.md) for runnable examples.

## `stations.json`

Each system registry has this shape:

```json
{
  "system": "OC Transpo",
  "region": "Ottawa",
  "network": {
    "line-1": {
      "label": "Line 1",
      "short_label": "1",
      "color": "#D30F1D"
    }
  },
  "stations": {
    "bayview": {
      "label": "Bayview",
      "label2": "Bayview station",
      "connections": ["line-1"],
      "icons": ["bus", { "key": "airport", "scale": 1.5 }]
    }
  }
}
```

### Registry fields

| Field | Type | Required | Meaning |
|---|---|---|---|
| `system` | non-empty string | yes | System or operator name used in templates and output grouping |
| `region` | non-empty string | yes | Region or city name used in templates |
| `network` | object | no | Connection definitions keyed by network ID; defaults to `{}` |
| `stations` | object | yes | Station definitions keyed by stable station ID |

### Network entries

Each `network` value is a strict object:

| Field | Type | Required | Meaning |
|---|---|---|---|
| `label` | non-empty string | yes | Full label for a connection pill |
| `short_label` | string, at most 2 characters | no | Short label for a circular connection marker |
| `color` | `#RRGGBB` string | yes | Marker fill colour |

A connection with a non-empty `short_label` is rendered as a circle. Without one, it is rendered as a rounded pill using `label`. The current line's own ID is removed from its station connection list at layout time. Other unknown connection IDs are rejected while loading.

### Station definitions

Each station value is a strict object:

| Field | Type | Required | Meaning |
|---|---|---|---|
| `label` | non-empty string | yes | Primary station name |
| `label2` | non-empty string | no | Secondary name, normally a bilingual or secondary row |
| `labels` | non-empty array of non-empty strings | no | Explicit source rows; takes precedence over `label2` |
| `connections` | array of network IDs | no | Transfer targets shown below the station |
| `icons` | array of icon entries | no | Pictograms shown below connections or the station |

#### Label rows

Without `labels`, the source rows are `label` followed by `label2` when present. When `labels` is present, its first entry must equal `label` after trimming; `label2` is not appended in that form.

For registry labels, each source string is split on `~`. The pieces are trimmed and empty pieces are discarded. This provides manual row breaks:

```json
{
  "label": "Parliament~Parlement",
  "label2": "Central~Station"
}
```

This produces four rows: `Parliament`, `Parlement`, `Central`, and `Station`. Raw carriage returns and newlines in the effective registry label rows are rejected; use `~` or the `labels` array instead.

Editors choose rows explicitly with `~` or `labels`. Automatic balanced wrapping is opt-in with `presentation.autoWrap` and `presentation.maxLabelLines`; explicit rows and overrides are preserved. Per-line overrides can replace rows with `presentation.labels.<station-id>.labels`, and `~` breaks in overrides are also supported.

#### Icon entries

An icon is either a non-empty string or a strict object:

```json
[
  "bus",
  { "key": "airport", "scale": 1.5 },
  { "key": "ferry" }
]
```

`scale` must be a positive finite number and defaults to `1`. The active loader also accepts pipe-delimited station tokens with `~` label rows and `{key:scale,other}` icon suffixes.

Icon files are read from `assets/icons/` with extensions `.svg`, `.png`, `.jpg`, and `.jpeg`. The filename without its extension is the asset key. Files are embedded as base64 data URLs, so generated SVGs do not need to fetch icon files at runtime.

When multiple extensions share a key, SVG is selected before PNG and JPEG. Missing referenced assets produce a warning, are skipped during layout, and do not stop generation.

### Archived format boundary

The files in `references/illustrator/` describe the inactive Illustrator/JSON implementation. They are reference material, not additional active input formats. In particular:

- The active loader requires `stations.json` for every system folder; it does not implement the archived flat-folder or no-registry legacy mode.
- Active line `stations` values are arrays of registry IDs or pipe-delimited inline station tokens.
- Active icon metadata uses the JSON string/object forms above, not the legacy `StationName{icon:scale}` syntax.
- The archived template tokens `{id}` and `{years_paren}` are not implemented in the active title or subtitle templates. Use `{name}` and `{years}` as documented above.
- The archived global configuration file and its CSV-based workflow are not read by the TypeScript renderer.

## Line files

A line file has this shape:

```json
{
  "id": "line-1",
  "line_name": "Line 1 - Confederation Line",
  "years": "2019",
  "color": "#D30F1D",
  "stations": ["tunneys-pasture", "bayview", "pimisi"],
  "system": "OC Transpo",
  "region": "Ottawa",
  "presentation": {
    "width": 1500,
    "minHeight": 263,
    "baselineY": 228,
    "paddingX": 95
  }
}
```

| Field | Type | Required | Meaning |
|---|---|---|---|
| `id` | identifier | yes | Stable line identifier and default connection ID |
| `line_name` | non-empty string | yes | Display name and default filename stem |
| `years` | string | no | Years, a range, or `TBD`; defaults to an empty string |
| `color` | `#RRGGBB` string | yes | Route stroke colour |
| `stations` | array of station IDs | yes | Ordered route; at least two unique IDs |
| `system` | string | no | Must exactly match the registry `system` when present |
| `region` | string | no | Must exactly match the registry `region` when present |
| `presentation` | object | no | Per-line rendering settings |

`system` and `region` are inherited from the registry when omitted. The registry, rather than the line file, supplies station labels, connections, icons, and network definitions.

## `presentation`

All presentation fields are optional and the object is strict. Numeric values must be finite; the table below states additional positivity or non-negativity constraints.

Defaults depend on whether a line declares a `presentation` object. A line with no `presentation` at all uses simple defaults: `width` `1200`, `minHeight` `240`, `paddingX` `120`, `baselineY` `150`, horizontal labels, a smaller title, no automatic subtitle, and no automatic footer. A line with any populated `presentation` object keeps the established legacy defaults shown in the tables below, so existing production configurations do not change appearance. The tables state the legacy defaults.

### Canvas and route

| Field | Type | Default | Current behavior |
|---|---|---:|---|
| `width` | positive number | `1500` | SVG width and viewBox width |
| `minHeight` | positive number | `263` | Minimum SVG height; content can increase it |
| `paddingX` | non-negative number | `95` | Horizontal space before the first and after the last station |
| `baselineY` | number | `228` | Provisional route Y coordinate; the layout may shift content vertically |
| `lineStroke` | positive number | `8` | Route stroke width |
| `stationRadius` | positive number | `10` | Station circle radius |
| `stationStroke` | non-negative number | `3` | Station circle stroke width |
| `terminalPadding` | non-negative number | no effect | **Reserved:** accepted by the schema but not currently used |

The usable route must be at least 200 SVG units wide after applying `paddingX`. Stations are evenly spaced. The first and last station may move inward only when their label bounds would cross a 12-unit canvas margin; this is automatic terminal adjustment, not `terminalPadding`.

### Labels

| Field | Type | Default | Current behavior |
|---|---|---:|---|
| `labelMode` | `angled`, `vertical`, or `horizontal` | `angled` | Selects the default label rotation |
| `labelTilt` | number | `0` | Tilts the default angled rotation |
| `labelRotation` | number | mode-derived: `-75` angled, `90` vertical, `0` horizontal | Explicit rotation; takes precedence over the mode-derived rotation |
| `labelFontSize` | positive number | `17` | Station label font size |
| `labelLineHeight` | positive number | `20` | Vertical distance between label rows before the renderer's vertical scale |
| `labelClearance` | non-negative number | `5` | Space between the station marker and the label anchor |
| `labelXOffset` | number | `0` | Added to the base horizontal adjustment of `-9` |
| `labelYOffset` | number | `0` | Added to the base vertical adjustment |

Station-specific overrides are stored at `presentation.labels.<station-id>`:

| Override | Type | Current behavior |
|---|---|---|
| `labels` | non-empty array of strings | Replaces the station's resolved rows for this line |
| `rotation` | number | Overrides the line's label rotation |
| `xOffset` | number | Adds a station-specific horizontal adjustment |
| `yOffset` | number | Adds a station-specific vertical adjustment |
| `position` | `above` or `below` | Places the complete label block above or below the station |

Labels are converted to outlines and rotated as a group. The layout calculates their bounds. Linear layout applies a deterministic adjustment when multiline or below-station label bounds intersect; this is not a general editorial collision-avoidance system for every label, marker, or station combination.

### Title, subtitle, and footer

| Field | Type | Default | Current behavior |
|---|---|---|---|
| `titleTemplate` | string | `line_name` | Title text template |
| `subtitleTemplate` | string | system, region, and optional years | Subtitle text template |
| `footerText` | string | `Rail Fans Canada — 2026` | Footer text |
| `showTitle` | boolean | `true` | `false` omits the title |
| `showSubtitle` | boolean | `true` | `false` omits the subtitle |
| `showFooter` | boolean | `true` | `false` omits the footer |

Both title and subtitle templates support `{name}`, `{id}`, `{system}`, `{region}`, `{years}`, and `{years_paren}`. `{years_paren}` expands to the years in parentheses when years are non-empty. Other tokens are left unchanged. `footerText` is literal text and does not expand template tokens. The SVG document title is separately set by the CLI to `<system> — <line_name>`.

The title, subtitle, station labels, connection labels, and footer are converted to paths using the bundled Liberation Sans fonts. There is no live `<text>` element or external font dependency in generated SVGs.

### Connections and icons

| Field | Type | Default | Current behavior |
|---|---|---:|---|
| `showConnections` | boolean | `true` | `false` omits connection markers |
| `connectionSize` | positive number | `18` | Circle diameter or pill height |
| `showIcons` | boolean | `true` | `false` omits icon markers |
| `iconSize` | positive number | `18` | Base square icon size before per-icon scale |

Connections are stacked below the station marker. Icons follow the connection block. Icons are arranged row-major, with at most three per row by default, and each row is centered independently under the station. Per-icon scale is clamped to `0.5` through `3` during layout.

Icon layout defaults are defined in `src/config/defaults.ts` and can be overridden in JSON:

| Constant | Default |
|---|---:|
| Connection gap from station | `6` |
| Connection vertical spacing | `3` |
| Icon horizontal gap | `4` |
| Icon gap after connections or station | `6` |
| Icon row spacing | `4` |
| Maximum icons per row | `3` |
| Minimum and maximum icon scale | `0.5` and `3` |

The JSON schema exposes `maxIconsPerRow`, `iconXGap`, `iconYGap`, `iconYOffset`, `iconBaseScale`, `iconMinScale`, `iconMaxScale`, and `iconSizeRatio`. Gap, offset, and size ratios are multiplied by the resolved base icon size.

## Advanced branching geometry

Optional `geometry.json` files support multiple splits, explicit lane changes, branch merges, and shared station placement. Existing geometry files without the advanced fields continue through the original branching renderer unchanged.

Each path may define `lanes`, an integer signed lane for every station. Lane `0` is the trunk; negative values move above it and positive values move below it. `splits[]` accepts an optional `lane` for the station immediately after the split and an optional `angle`. `merges[]` accepts `at`, optional `angle`, and optional `lane` for the shared merge station. A station cannot be both a split and a merge on the same path.

`stationPositions[]` optionally sets a shared station's zero-based global `column` and common `lane`. Every route through a shared station must resolve to the same coordinates. Routes may contain different numbers of stations; set columns on their intermediate and terminal stations when they rejoin at different path-local indices. Distinct stations may not overlap.

```json
{
  "line": "advanced",
  "stationPositions": [
    { "station": "join", "column": 4, "lane": 0 }
  ],
  "paths": [
    {
      "id": "trunk",
      "color": "#2563EB",
      "stations": ["a", "b", "c", "join", "f"],
      "lanes": [0, 0, 0, 0, 0]
    },
    {
      "id": "branch",
      "color": "#DC2626",
      "stations": ["a", "b", "upper", "join", "g"],
      "lanes": [0, 0, -2, 0, 2],
      "splits": [{ "at": "b", "lane": -2, "angle": 45 }],
      "merges": [{ "at": "join", "lane": 0, "angle": 45 }]
    }
  ]
}
```

Shared identical segments render once as a neutral trunk. `layout.trunkStyle` may be `neutral` or `stacked`; stacked routes retain their individual path colours with endpoint-preserving offsets in the shared interiors. Station anchors remain fixed, so each colored route remains one continuous polyline through shared and branch-only sections. Adjacent stacked routes are separated by more than the route stroke width. A route split into disconnected SVG paths is a continuity defect and is reported by `diagnose`.

## Validation and renderer boundaries

Validation covers JSON syntax, strict object shapes, required fields, identifier and colour formats, label consistency, duplicate route stations, missing station references, unknown connection references, duplicate line IDs, and registry/line metadata mismatches. It does not prove visual quality or detect every label collision.

The checked-in dataset currently uses only `label` in station registries and `width`, `minHeight`, `baselineY`, and `paddingX` in presentations. It has no icons, connections, network entries, multi-row labels, label overrides, or `geometry.json` files. Feature fixtures in the test suite exercise those paths without changing production data.

The dimensions in the checked-in presentations are calibration values derived from the immutable reference SVGs. They are data inputs, not a runtime dependency on Illustrator or on reading `rfc-maps/`.
