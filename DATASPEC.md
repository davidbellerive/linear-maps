# Data specification

## Layout

`data/lines/<system>/stations.json` defines `system`, `region`, `network`, and `stations`. Other JSON files in that directory define lines. A line contains:

| Field | Type | Required | Meaning |
|---|---|---|---|
| `id` | string | yes | Stable unique line identifier |
| `line_name` | string | yes | Display name and default filename stem |
| `years` | string | no | Years or `TBD`; defaults to empty |
| `color` | string | yes | Six-digit `#RRGGBB` route colour |
| `stations` | array of IDs | yes | Ordered station IDs; at least two, no duplicates |
| `system`, `region` | string | no | Must match the registry when present |
| `presentation` | object | no | Per-line rendering overrides |

Station definitions support `label`, optional `label2`, optional `labels`, `connections`, and `icons`. Use `labels` for explicit lines or `~` for manual line breaks. Connection IDs must exist in the registry `network`; each network entry has `label`, `color`, and optional `short_label` (at most two characters).

Icons are strings or `{ "key": "...", "scale": 1 }` objects. Assets, when used, live in `assets/icons/` and are embedded as data URLs.

## Presentation

Supported overrides include `width`, `minHeight`, `baselineY`, `paddingX`, `labelMode` (`angled`, `vertical`, `horizontal`), `labelTilt`, `labelRotation`, `labelFontSize`, `labelLineHeight`, `labelClearance`, `labelXOffset`, `labelYOffset`, `lineStroke`, `stationRadius`, `stationStroke`, `connectionSize`, `iconSize`, `titleTemplate`, `subtitleTemplate`, `footerText`, `showTitle`, `showSubtitle`, `showFooter`, `showConnections`, and `showIcons`.

Templates support `{system}`, `{region}`, `{name}`, and `{years}`. Station-specific overrides live at `presentation.labels.<station-id>` and support `labels`, `rotation`, `xOffset`, and `yOffset`.

The checked-in presentation dimensions are calibration values from the immutable reference SVGs. They are data, not a dependency on Illustrator or on reading `rfc-maps` at render time.
