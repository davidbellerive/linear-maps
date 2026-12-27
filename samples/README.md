# Runnable map samples

These are complete, small project roots for trying the renderer. They are examples only; they do not change the production dataset or `rfc-maps/`.

## 1. Basic line map

`line-basic/` contains one line, its station registry, and no network extension.

From the repository root:

```sh
npm run validate -- --root samples/line-basic
npm run generate -- --root samples/line-basic --out /tmp/linear-map-samples/line-basic
```

Output:

```text
/tmp/linear-map-samples/line-basic/Demo Transit/Demo Line Example.svg
```

The SVG uses a 1400×360 viewBox.

## 2. Line-owned branching geometry

`line-branching/` keeps both the route and advanced split/merge geometry in line JSON.

```sh
npm run validate -- --root samples/line-branching
npm run generate -- --root samples/line-branching --out /tmp/linear-map-samples/line-branching
```

Output:

```text
/tmp/linear-map-samples/line-branching/Demo Transit/Branch Line Example.svg
```

The important files are:

- `data/lines/demo/line.json`: line stations and presentation.
- `data/lines/demo/geometry.json`: branches, lanes, splits, and merges.

The shared West–Junction section uses a neutral trunk so the two colored branches remain distinct.

## 3. Optional network extension

`network-extension/` contains two line definitions and a separate `network/extensions.json` file. Each line explicitly references `shared-services` through `networkExtension`.

The extension flag is required to load and apply network context:

```sh
npm run validate -- --root samples/network-extension
npm run generate -- --root samples/network-extension --out /tmp/linear-map-samples/network-extension --network-extensions
```

Outputs:

```text
/tmp/linear-map-samples/network-extension/Demo Transit/Red Line Example.svg
/tmp/linear-map-samples/network-extension/Demo Transit/Gold Line Example.svg
```

The extension adds the other line's service badge at Central and East. The lines' own presentation still wins over extension defaults. Without `--network-extensions`, the lines render without those added badges.

## Files

Each sample includes its own copy of the bundled fonts so it can be used as an independent project root. No icon assets are required.

| Sample | Demonstrates |
|---|---|
| `line-basic/` | Minimal line registry, route, and presentation |
| `line-branching/` | Line-owned advanced branching and merge geometry |
| `network-extension/` | Explicit opt-in network services and interchange badges |

Run the sample regression test with:

```sh
npx vitest run tests/integration/samples.test.ts
```

For the progressively harder editorial acceptance collection, see [visual-review/README.md](visual-review/README.md). It includes ten scenarios, actual PNG previews, and a reproducible `npm run visual:samples` command.

Generated SVGs are previews and still require visual review before publication.
