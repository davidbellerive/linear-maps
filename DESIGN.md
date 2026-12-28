# Design philosophy

Linear Maps should produce clear, calm, editorially controlled transit diagrams. The aim is not to imitate a particular historical map. The aim is to apply durable design principles while preserving the author's control over the result.

## Product boundary

This project is primarily a generator for individual line diagrams and related services. It is not primarily a geographic map, an automatic network layout engine, a route planner, or a replacement for a vector graphics editor.

Simple line diagrams are the baseline experience. Complex line diagrams can use explicit branches, shared sections, lanes, and non-uniform geometry. Optional network capabilities should support coordination without changing the ordinary line workflow.

## Established principles

### Topology before geography

A schematic diagram should communicate connections clearly rather than reproduce physical distance or direction. Harry Beck's London Underground diagram is an important historical example of this approach. Geographic fidelity is not the primary acceptance criterion.

### Straight-line and restrained geometry

The New York Transit Museum describes Vignelli's 1972 map as using straight lines and omitting details that did not convey customer information. The useful lesson is restraint: geometry should remove ambiguity, not add decoration.

### Information hierarchy

Readers should first understand where they are and how to reach another station. Routes, stations, interchange information, labels, and secondary detail should have a deliberate hierarchy. Decorative detail should not compete with navigational information.

### Shared infrastructure must be legible

A shared section should be visually distinct from a branch without losing the identities of the services using it. Neutral shared trunks, stacked colours, and explicit badges each make different trade-offs. The choice should be intentional and reviewed at full size.

Line continuity is a first-class requirement. A colored route must remain one connected polyline through its stations, including transitions between shared and branch-only sections. Shared interiors remain parallel and separated when stacked, while station anchors stay fixed so branches join or leave at their declared stations. Station markers may cover small transition geometry at interchanges, but they must not conceal disconnected route geometry. Visual acceptance includes reviewing the rendered station transitions as well as checking SVG clipping.

### Labels and typography support reading

Station labels should remain associated with their stations across long names, multilingual rows, and dense layouts. Explicit line breaks are often more reliable than automatic wrapping. Whitespace and consistent alignment matter as much as mathematical positioning.

### Differentiation must not depend only on colour

Service names, short labels, badges, marker conventions, and geometry should remain understandable when colours are difficult to distinguish. Colour can reinforce identity, but it should not be the only carrier of meaning.

### Optical judgment matters

Mathematically equal spacing is not always visually equal. Editorial review should consider optical balance, density, whitespace, and the relationship between labels and geometry.

Sources consulted for these principles:

- [London Transport Museum: Transforming the Tube map](https://www.ltmuseum.co.uk/collections/stories/design/transforming-tube-map-harry-becks-iconic-design)
- [New York Transit Museum: Towards a Better Way, The Vignelli Map at 50](https://www.nytransitmuseum.org/vignelli/)

These sources inform principles; they do not define a required visual style for Linear Maps.

## Project-specific editorial decisions

The following are product choices for this repository, not universal transit-design laws:

- Default to simple horizontal linear routes when no geometry is supplied.
- Use neutral shared trunks by default when branches need clear separation.
- Prefer explicit multilingual label rows over automatic wrapping unless the author opts in.
- Use short service labels and interchange badges to reduce dependence on colour alone.
- Keep titles, subtitles, and footers subordinate to the route and station information.
- Preserve author control over canvas dimensions, station columns, lanes, angles, label offsets, and presentation overrides.
- Use actual rendered-image inspection to judge optical quality, not only SVG coordinates or bounds.

## Editorial control

Automatic defaults should make ordinary maps easy to create. Complex diagrams should remain configurable without changing the renderer. The author should be able to control:

- Individual station columns and shared lanes.
- Branch departure and merge arrival geometry.
- Route colours and shared-track presentation.
- Station markers and interchange symbols.
- Label rows, orientation, position, and offsets.
- Icon rows and scaling.
- Canvas dimensions and whitespace.
- Per-line presentation and station-specific overrides.

Current limitations are documented in `CAPABILITY_MATRIX.md`. Intermediate Bézier control points, arbitrary marker placement, arbitrary icon coordinates, and unrestricted station marker styles are not currently supported. They should be evaluated as targeted editorial needs rather than added as a general drawing framework.

## Visual acceptance

A successful diagram should be technically valid and visually convincing. Use the scenarios in `samples/visual-review/` to review:

1. Minimal two-station clarity.
2. Conventional station rhythm.
3. Dense multilingual labels.
4. Interchanges and multiple icons.
5. Simple fork legibility.
6. Opposing branch directions.
7. Branch merge arrival geometry.
8. Partial shared routes and service identity.
9. Deliberately non-uniform editorial geometry.
10. Combined labels, markers, branches, and shared sections.

Browser bounds checks can detect clipping, but they cannot prove editorial quality. Record actual image observations and remaining limitations in `samples/visual-review/README.md`.
