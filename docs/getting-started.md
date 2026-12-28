# Getting started with Linear Maps

Linear Maps turns station JSON into standalone SVG transit diagrams. It runs locally with Node.js 22 or newer. You do not need Adobe Illustrator, a server, a browser at runtime, or font files installed on your system.

## Five-minute first map

From a Linear Maps source checkout:

```sh
npm ci
npm run init -- my-first-map
npm run diagnose -- --root my-first-map
npm run generate -- --root my-first-map
```

If you have installed the CLI package locally, the equivalent commands are:

```sh
linear-maps init my-first-map
linear-maps diagnose --root my-first-map
linear-maps generate --root my-first-map
```

The generated SVG is:

```text
my-first-map/dist/svg/Example Transit/Blue Line.svg
```

Open that file in a browser or vector editor. The text is outlined as SVG paths, so the diagram does not depend on a live font or a runtime service.

## Edit the map

Edit these two files in `my-first-map/data/lines/demo/`:

1. `stations.json` owns station names, interchange connections, and icons.
2. `line.json` owns station order, line name, colour, and presentation.

Change `central` to `Central Station~Gare centrale` in `stations.json`. Use `~` for an explicit second row. Then change the line colour in `line.json` to `#D30F1D` and run generation again:

```sh
linear-maps generate --root .
```

To insert the existing `airport` station, add `"airport"` to the `stations` array in `line.json`. Add a new station by adding its ID to `stations.json` and adding that ID to the line array.

Run diagnostics after editing:

```sh
linear-maps diagnose --root .
linear-maps validate --root .
```

`validate` checks JSON and references. `diagnose` also checks fonts, icons, and potential visual collisions. A warning about a missing icon means generation skips that icon; it does not silently repair the source data.

## Output safety

Generation writes SVG files and a manifest in the output directory. It preserves unrelated files and refuses to overwrite an untracked or modified file with the same generated name. Filtered generation retains other generated maps by default. Use `--clean` only when you want to prune unchanged generated SVG files omitted from the current run.

The output directory cannot contain the project root, `data/`, `assets/`, `rfc-maps/`, source code, tests, or other protected project paths.

## Next steps

- [First-map tutorial](tutorial.md) for a complete editing walkthrough.
- [Configuration guide](configuration.md) for presentation fields and precedence.
- [Advanced geometry](advanced-geometry.md) for branches, merges, and shared stations.
- [Curated showcase](showcase.md) for reviewed example images.
