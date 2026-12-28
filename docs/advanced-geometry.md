# Advanced geometry

Add `geometry.json` beside a line definition when a route needs branches, merges, shared stations, or non-uniform station spacing. Geometry is line-owned. It does not replace the station order in `line.json`.

## Basic shape

```json
{
  "line": "blue-line",
  "layout": {
    "baseAngle": 45,
    "laneOffset": 2,
    "trunkStyle": "neutral"
  },
  "paths": [
    {
      "id": "main",
      "color": "#2563EB",
      "stations": ["west", "junction", "east"],
      "lanes": [0, 0, 0]
    },
    {
      "id": "branch",
      "color": "#DC2626",
      "stations": ["west", "junction", "south", "east"],
      "lanes": [0, 0, 2, 0],
      "splits": [{ "at": "junction", "lane": 2, "angle": 45 }],
      "merges": [{ "at": "east", "lane": 0, "angle": 45 }]
    }
  ]
}
```

Every station ID in a path must exist in that line's resolved registry. Paths must advance horizontally between stations. A station cannot occur twice in one path.

## Lanes and stations

Lane `0` is the trunk. Negative lanes are above it and positive lanes are below it. `lanes` contains one signed lane per station.

`stationPositions` provides a shared global column and, optionally, a shared lane for stations that occur at different positions in different paths:

```jsonc
"stationPositions": [
  { "station": "join", "column": 4, "lane": 0 },
  { "station": "upper", "column": 2, "lane": -2 }
]
```

Every entry includes the `station` property plus its global column and optional shared lane.

Distinct stations may not overlap. A shared station must resolve to the same coordinates in every path that uses it.

## Splits and merges

A split declares where a path leaves its current lane:

```jsonc
"splits": [{ "at": "junction", "lane": 2, "angle": 45 }]
```

A merge declares where a path returns to a shared lane:

```jsonc
"merges": [{ "at": "east", "lane": 0, "angle": 45 }]
```

The `at` station must be in the path. A split must occur before the final station. A merge must occur after the first station. A station cannot be both a split and a merge on the same path.

## Shared-route continuity

Shared identical segments render once as a neutral trunk by default. With `trunkStyle: "stacked"`, each route keeps its colour and the shared interiors are separated while station anchors remain fixed. Each colored route should remain one connected polyline through shared and branch-only sections.

Stacked offsets are computed per contiguous shared-section run. A route keeps one stable offset across intermediate shared stations and turns, and tapers back to the station only where its shared section starts or ends. Routes that continue through a station together therefore stay separated there instead of converging.

`diagnose` reports disconnected colored route IDs and potential label, marker, station, route, and canvas collisions. These checks do not replace reviewing the rendered image at full size.

## Try the included example

From the repository root:

```sh
npm run validate -- --root samples/line-branching
npm run generate -- --root samples/line-branching --out /tmp/linear-map-branching
```

For a denser editorial example, see [the showcase](showcase.md) and `samples/visual-review/`.

## Current limits

The geometry model does not provide geographic projection, arbitrary Bézier control points, arbitrary marker coordinates, or a general automatic layout optimizer. Evaluate a concrete editorial need before extending the schema. Intermediate control points and arbitrary marker placement remain planned capabilities, not features to infer from generic route points.
