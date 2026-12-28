# First-map tutorial

This tutorial uses the project created by `linear-maps init my-first-map`. Run the commands from the Linear Maps source checkout unless you have installed the CLI package.

## 1. Create and render

```sh
linear-maps init my-first-map
linear-maps diagnose --root my-first-map
linear-maps generate --root my-first-map
```

From a source checkout, the equivalent commands are:

```sh
npm run init -- my-first-map
npm run diagnose -- --root my-first-map
npm run generate -- --root my-first-map
```

The starter project contains one four-station line. Its `NEXT-STEPS.md` file repeats the essential commands.

## 2. Change station labels

Open `my-first-map/data/lines/demo/stations.json` and change:

```jsonc
"central": { "label": "Central", "connections": ["red-line"] }
```

to:

```jsonc
"central": {
  "label": "Central Station~Gare centrale",
  "connections": ["red-line"]
}
```

The first row is the primary label. The second row is an explicit secondary row. A labels array can be used when more than two rows are needed.

Regenerate and diagnose:

```sh
linear-maps generate --root my-first-map
linear-maps diagnose --root my-first-map
```

## 3. Change the line and station order

Open `my-first-map/data/lines/demo/line.json`. The important fields are:

```json
{
  "id": "blue-line",
  "line_name": "Blue Line",
  "color": "#2563EB",
  "stations": ["central", "museum", "park", "university"],
  "presentation": {
    "labelMode": "horizontal",
    "showFooter": false
  }
}
```

Change the colour to `#D30F1D`, or move `airport` between `park` and `university`:

```jsonc
"stations": ["central", "museum", "park", "airport", "university"]
```

The `airport` station already exists in the starter registry. A station ID in the line array must exist in `stations.json` unless you are using the documented inline station form.

Generate again:

```sh
linear-maps generate --root my-first-map
```

## 4. Add an interchange

Add a service to `network` in `stations.json`:

```jsonc
"green-line": {
  "label": "Green Line",
  "short_label": "G",
  "color": "#059669"
}
```

Then add that service to the station's `connections` array:

```jsonc
"airport": {
  "label": "Airport",
  "connections": ["green-line"]
}
```

A connection with a short label of at most two characters renders as a circle. Longer labels render as a rounded pill. Run `diagnose` to check the result.

## 5. Add a branch

Create `my-first-map/data/lines/demo/geometry.json`. A small branch can declare two paths, a split, and a merge:

```json
{
  "line": "blue-line",
  "layout": { "centerTrunk": true },
  "stationPositions": [
    { "station": "central", "column": 0, "lane": 0 },
    { "station": "museum", "column": 1, "lane": 0 },
    { "station": "north", "column": 2, "lane": -2 },
    { "station": "park", "column": 3, "lane": 0 },
    { "station": "university", "column": 4, "lane": 0 }
  ],
  "paths": [
    {
      "id": "main",
      "color": "#2563EB",
      "stations": ["central", "museum", "park", "university"],
      "lanes": [0, 0, 0, 0]
    },
    {
      "id": "branch",
      "color": "#059669",
      "stations": ["central", "museum", "north", "park", "university"],
      "lanes": [0, 0, -2, 0, 0],
      "splits": [{ "at": "museum", "lane": -2, "angle": 45 }],
      "merges": [{ "at": "park", "lane": 0, "angle": 45 }]
    }
  ]
}
```

Add `north` to the registry before using it:

```jsonc
"north": { "label": "North Terminal" }
```

Generate with:

```sh
linear-maps generate --root my-first-map
```

See [Advanced geometry](advanced-geometry.md) for lane semantics, shared stations, and continuity requirements.

## 6. Review the output

The default output is `my-first-map/dist/svg/Example Transit/Blue Line.svg`. Use a browser, image viewer, or vector editor to inspect station labels, branch transitions, markers, and whitespace.

Run:

```sh
linear-maps diagnose --root my-first-map
```

Diagnostics supplement visual review. They do not prove optical alignment or publication quality. See [the showcase](showcase.md) for reviewed examples and their remaining limitations.
