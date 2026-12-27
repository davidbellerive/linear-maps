# Line maps and network extensions

Line JSON is the primary map definition. It owns station order, topology, geometry, presentation, and label overrides.

Network configuration is an **optional extension**, not a replacement for line configuration. A line opts in explicitly:

```json
{
  "id": "line-1-line-3-future",
  "line_name": "Ottawa O-Train: Lines 1 + 3",
  "color": "#D30F1D",
  "stations": ["algonquin", "iris", "lincoln-fields", "trim"],
  "networkExtension": "ottawa-lines-1-3",
  "presentation": {
    "width": 3200,
    "labelRotation": 0
  }
}
```

Without `networkExtension`, the line loads and renders exactly as before. Network files are not implicitly applied.

## File layout and loading

Extension definitions live in a separate project-level file:

```text
network/extensions.json
```

Load and apply extensions only when the CLI flag is present:

```sh
npm run generate -- --network-extensions --out /tmp/network-preview
```

Without `--network-extensions`, `network/extensions.json` is not loaded or applied. The line loader in `src/data/load.ts` retains the reference but does not merge network configuration into the line.

The extension API is in `src/network/extensions.ts` and is deliberately separate from `loadNetwork`.

## Extension file

```json
{
  "version": 1,
  "extensions": {
    "shared-services": {
      "id": "shared-services",
      "services": {
        "gold-line": {
          "label": "Gold Line",
          "short_label": "G",
          "color": "#8F7200"
        }
      },
      "interchanges": {
        "central": ["red-line", "gold-line"]
      },
      "sharedTrack": {
        "mode": "badges",
        "services": ["red-line", "gold-line"],
        "badgeStations": ["central", "east"]
      },
      "presentation": {
        "width": 1200,
        "labelRotation": -45
      }
    }
  }
}
```

The file version must be `1`. Extension, service, station, and connection identifiers follow the same identifier rules as line data. Unknown fields are rejected by strict schemas.

| Field | Purpose |
|---|---|
| `services` | Adds or overrides network service definitions used by connection markers. |
| `interchanges` | Adds connection IDs to selected station IDs. |
| `sharedTrack.mode` | `badges` adds service badges; `neutral` and `stacked` are reserved for future rendering behavior. |
| `sharedTrack.services` | Service IDs available to badge mode. Required when `mode` is `badges`. |
| `sharedTrack.badgeStations` | Stations that receive the shared service badges. Required when `mode` is `badges`. |
| `presentation` | Supplies default presentation values for participating lines. |

## Precedence and limits

`applyNetworkExtension` runs after the ordinary line has loaded. It can add service definitions and station connection IDs, then deduplicates those IDs.

Line presentation and station-specific label overrides take precedence over extension presentation defaults. Extensions do not change route topology, station order, or geometry.

Shared-track geometry belongs in the line's `geometry.json`. Network extensions provide service and interchange context only. The `neutral` and `stacked` modes are accepted by the schema but do not change rendering yet.

## Runnable samples

See [samples/README.md](samples/README.md) for three complete examples:

- `samples/line-basic/`: a line with no network extension.
- `samples/line-branching/`: line-owned advanced split and merge geometry.
- `samples/network-extension/`: two lines with an explicitly referenced shared extension.

The network sample uses the explicit CLI flag:

```sh
npm run generate -- --root samples/network-extension \
  --out /tmp/map-preview \
  --network-extensions
```

Without that flag, the lines render without the added badges.

Validate and generate ordinary previews with the existing commands:

```sh
npm run validate
npm run generate -- --out /tmp/map-preview
```

Visual review is still required before publishing a generated SVG.
