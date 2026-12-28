# Development roadmap

The roadmap is organized around product outcomes, not issue counts. The immediate priority is reliable simple and complex line diagrams. Optional network extensions remain additive.

## Milestone 1: Correctness and reliability

Goal: ensure that valid configurations produce deterministic, predictable diagrams and that invalid configurations fail meaningfully.

Completed foundations:

- Strict JSON schemas and source-aware validation errors.
- Deterministic loading, layout, and SVG serialization.
- Production dataset validation and immutable reference checks.
- Explicit line and station presentation precedence.
- Optional network extension loading with line-primary behavior.

Next work:

- Audit every schema field against `CAPABILITY_MATRIX.md` and remove or clarify unsupported documentation.
- Add validation for configurations that are syntactically valid but visually impossible or misleading.
- Preserve regression coverage for advanced geometry, including connector arrival at declared merge stations and stacked offsets that stay stable across intermediate shared stations.
- Keep generation deterministic and protected output paths unchanged.

Definition of done: the active implementation, schema, tests, and capability matrix agree; production data and `rfc-maps/` remain unchanged.

## Milestone 2: Complex line diagram expressiveness

Goal: support difficult editorial line diagrams without requiring renderer modifications.

Already supported:

- Ordered linear routes.
- Multiple paths, explicit lanes, splits, merges, shared stations, and global station columns.
- Shared-track neutral or stacked presentation in geometry.
- Per-path colours and explicit branch angles.
- Non-uniform station spacing through `stationPositions`.

Next work, in priority order:

1. Expand visual samples until they represent real editorial scenarios rather than only schema fixtures.
2. Evaluate intermediate path control points only when a concrete diagram needs them.
3. Clarify or implement station marker style controls where a demonstrated use case requires them.
4. Improve validation for overlapping geometry, impossible spacing, and ambiguous shared-track presentation.
5. Avoid a general automatic layout optimizer unless a real use case demonstrates its value.

Architectural dependency: keep geometry configuration line-owned. Do not move shared infrastructure into a network-only model merely because several services use it.

## Milestone 3: Editorial presentation

Goal: make labels, markers, typography, and whitespace visually controlled and accessible.

Already supported:

- Explicit multilingual and multiline labels.
- Opt-in balanced wrapping.
- Per-line and per-station label rotation, position, and offsets.
- Connection circles and pills with short or full labels.
- SVG-first icons, PNG/JPEG fallback, scaling, and centered rows.
- Standalone SVG output with outlined text and embedded icons.

Next work:

- Review dense labels and marker stacks at rendered size.
- Improve label and marker collision behavior only where samples demonstrate a reproducible problem.
- Evaluate icon and marker placement controls without duplicating existing presentation configuration.
- Document optical alignment and colour-independent differentiation in editorial reviews.

Definition of done: representative samples are visually inspected, limitations are explicit, and automated checks cover the technical invariants.

## Milestone 4: Authoring and usability

Goal: keep simple maps simple while making complex configuration approachable.

Completed:

- Five-minute first-map workflow with `init`, `diagnose`, and `generate`, including in-project commands in the starter guide.
- Simple horizontal defaults for a line with no `presentation` object; populated configurations keep legacy defaults.
- Runnable sample library with per-scenario explanations and a reproducible ten-scenario visual review command.
- Source-aware validation and diagnostic errors.

Next work:

- Review dense labels and marker stacks at rendered size and record findings in the visual review notes.
- Improve label and marker collision behavior only where samples demonstrate a reproducible problem.
- Evaluate icon and marker placement controls without duplicating existing presentation configuration.
- Document optical alignment and colour-independent differentiation in editorial reviews.

Do not add authoring interfaces or a general drawing editor unless a separate product requirement justifies them.

## Milestone 5: Optional network extensions

Goal: add coordinated network context without weakening line-primary rendering.

Current behavior:

- Lines explicitly reference an extension with `networkExtension`.
- `network/extensions.json` is loaded only with `--network-extensions`.
- Extensions can add services, interchange connections, and badges.
- Line presentation and station overrides take precedence.
- Geometry remains line-owned.

Next work:

- Review extension validation and service reference errors against real network examples.
- Keep `neutral` and `stacked` extension modes clearly marked as reserved until they have defined rendering behavior.
- Do not introduce coordinated network layout as a dependency of simple line maps.

## Architectural decisions before implementation

Before adding intermediate path control points, arbitrary marker placement, or a general layout engine, evaluate:

- Whether the current station columns, lanes, angles, and presentation overrides already express the need.
- Whether the feature belongs to line geometry, presentation, or a genuinely optional network model.
- How it affects existing JSON compatibility and deterministic output.
- Whether a small targeted extension is sufficient instead of a major data-model change.

Present alternatives and compatibility implications before committing to a major architectural direction.

## Repository stewardship

- Maintain one authoritative implementation on `main`.
- Use focused branches for substantial work.
- Verify integration before deleting branches; merged PRs do not automatically remove source branches.
- Preserve production datasets, public SVG paths, and `rfc-maps/` references.
- Use product milestones and rendered quality, not closed issue counts, to judge maturity.
