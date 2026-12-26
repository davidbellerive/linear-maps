# Architecture

The pipeline is deliberately small and deterministic:

1. `src/data/load.ts` discovers sorted system folders, validates JSON with Zod, resolves station registries, and rejects missing or inconsistent references.
2. `src/layout/linear.ts` is a pure geometry/layout function. It receives text metrics from the caller and uses SVG's downward-positive Y coordinates.
3. `src/renderers/svg/fonts.ts` loads only bundled fonts and converts text to outlines with opentype.js.
4. `src/renderers/svg/svg.ts` serializes deterministic SVG primitives. No live text, external fonts, scripts, or Illustrator APIs are required.
5. `src/cli/index.ts` validates, filters, and writes previews. It never targets `rfc-maps/`.

`src/geometry/` contains reusable pure geometry helpers. Future branching geometry can be added without changing the JSON schema or SVG serializer, but is not part of this linear-route migration.

The archived ExtendScript implementation and its tests are under `references/illustrator/`; they are not active dependencies. Original production SVGs remain in `rfc-maps/` as immutable regression references.
