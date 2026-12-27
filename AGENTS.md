# Engineering principles

These principles apply to implementation work in this repository. They supplement the setup and validation commands in `README.md`.

## Product identity

Linear Maps generates editorially controlled, schematic transit line diagrams from structured JSON. It is not a geographic mapping application, automatic network optimizer, route planner, or general-purpose vector editor.

Keep simple line maps exceptionally simple. Add complexity only when a concrete diagram requires it. Network-wide coordination remains an optional extension and must not become a prerequisite for ordinary line rendering.

## Architecture and scope

- Preserve the separation between loading and validation, layout, and SVG serialization.
- Treat data, topology, geometry, presentation, and rendering as conceptual concerns without introducing duplicate configuration systems.
- Line JSON remains the primary source for station order, topology, geometry, and presentation.
- Network extensions must remain explicitly referenced and opt-in through `--network-extensions`.
- Do not undertake a major architecture or data-model change without first presenting alternatives, compatibility impact, and rationale.
- Prefer incremental fixes supported by a failing example or regression test.

## Configuration and validation

- Distinguish fields that are implemented and tested, implemented with limitations, accepted but not rendered, planned, or obsolete.
- Never describe a schema-accepted field as supported merely because validation passes.
- Preserve explicit precedence: defaults, optional network extension presentation, line presentation, then station-specific label overrides.
- Validate impossible or misleading configurations where possible. Do not silently generate an apparently valid but incorrect diagram.
- Keep deterministic ordering and output.
- Update `DATASPEC.md`, `CAPABILITY_MATRIX.md`, and relevant tests when behavior or documented support changes.

## Visual quality and geometry

- Treat actual rendered-image inspection as part of visual acceptance, alongside tests and browser bounds checks.
- Topology before geography; geometry should communicate connectivity rather than reproduce geography.
- Preserve clear branch departure and merge arrival geometry. A merge should arrive at its declared station, not appear to occur early.
- Use octilinear or intentionally controlled angles as editorial tools, not as an unconditional requirement.
- Preserve readable label hierarchy, explicit multilingual rows, consistent marker conventions, and colour-independent service identification.
- Simple maps should use sensible defaults without sacrificing author control.
- Do not add a general layout optimizer without a demonstrated use case.

## Samples and production safety

- Keep representative samples under `samples/`; do not experiment by modifying production `data/` or immutable `rfc-maps/` files.
- Generated SVGs and PNGs are reproducible review artifacts, not automatic production replacements.
- Record visual findings and remaining limitations rather than claiming that bounds checks prove visual quality.
- Preserve existing public SVG paths and production assets.

## Repository stewardship

- `main` is the authoritative implementation.
- Inspect branches, outstanding changes, issues, and pull requests before starting substantial work.
- Preserve valuable work and remove branches only after verifying integration or archival.
- Use focused development branches for substantial changes and avoid overlapping experimental implementations.
- Merge and clean up source branches deliberately; a merged pull request does not automatically delete its branch.
- Do not measure product maturity by the number of closed issues.

## Verification

Before committing substantial work, run the relevant commands:

```sh
npm run typecheck
npm test
npm run validate
git diff --check
```

For generated visual work, also render and inspect the actual images. Confirm that production data and `rfc-maps/` remain unchanged. A successful test, bounds check, or schema validation alone is not evidence of publication-quality visual output.
