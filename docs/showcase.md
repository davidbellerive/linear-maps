# Linear Maps showcase

This is a curated visual review, not a replacement for the production assets in `rfc-maps/`. The images below are generated from independent sample projects and reviewed at full size. They demonstrate the renderer's current capabilities and the remaining editorial limits.

## Simple and conventional lines

### Minimal line

![Minimal two-station line](../samples/visual-review/previews/01-Minimal-Line.png)

The minimal example establishes a clear station-to-station baseline. Review station labels, whitespace, and the relationship between the route and markers before using this configuration as a template.

### Dense multilingual labels

![Dense multilingual labels](../samples/visual-review/previews/03-Dense-Multilingual-Labels.png)

Explicit rows preserve the intended language breaks. This example is useful for checking label association and density rather than relying on automatic wrapping.

## Markers and interchanges

### Interchanges and icons

![Interchanges and icons](../samples/visual-review/previews/04-Interchanges-and-Icons.png)

Stacked service badges and centered icon rows are visible without canvas clipping. Review marker spacing and colour-independent identification at publication size.

## Branches and shared infrastructure

### Simple fork

![Simple fork](../samples/visual-review/previews/05-Simple-Fork.png)

The fork keeps branch departures associated with their stations. Review the transition into each branch at full size.

### Branch merge

![Branch merge](../samples/visual-review/previews/07-Branch-Merge.png)

The merge example checks that connectors arrive at the declared station rather than flattening early. The station transition is an editorial acceptance point, not only a coordinate test.

### Shared red route

![Shared red route](../samples/visual-review/previews/08-Shared-Red-Route.png)

This stacked shared-route example checks route continuity, parallel shared interiors, and the blue branch's transition at Central. Small transition geometry may be covered by the interchange marker, but disconnected route geometry is not acceptable.

### Combined editorial study

![Combined editorial study](../samples/visual-review/previews/10-Combined-Editorial-Study.png)

This intentionally dense stress test combines labels, markers, branches, and shared sections. It is useful for finding remaining editorial problems and must not be treated as publication-ready merely because automated checks pass.

## Reproduce the review

From the repository root:

```sh
npm ci
npx playwright install chromium
npm run visual:samples
```

The command regenerates SVGs, browser reports, and PNG previews under `samples/visual-review/`. It does not modify production `data/` or `rfc-maps/`.

Run geometry diagnostics separately:

```sh
npm run diagnose -- --root samples/visual-review
```

## Acceptance limits

Browser checks report element clipping and detected label intersections. Geometry diagnostics report potential route, label, marker, station, continuity, and canvas problems. Neither proves optical alignment, colour-independent readability, or publication quality.

The checked-in PNGs are the visual acceptance record. Review dense examples and station transitions in an image viewer before using them as production references. Generated SVGs remain previews until a separate publication decision is made.
