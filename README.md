# Linear Maps

Deterministic SVG generation for editorial linear transit diagrams. TypeScript is the active renderer; JSON under `data/lines/` is the only source of line and station data. Adobe Illustrator is not required.

## Use

Requirements: Node.js 22 or newer.

```sh
npm ci
npm run typecheck
npm test
npm run validate
npm run generate
npm run visual
```

Generated previews go to `dist/svg/`; reports go to `dist/reports/`. Use `--out DIR`, `--system NAME`, `--region NAME`, or `--line ID` to filter or redirect output. The visual command uses Playwright Chromium (`npx playwright install chromium` if needed).

## Production assets

`rfc-maps/` contains the original Illustrator exports. Their paths and filenames are public embedding compatibility surfaces and are immutable regression references. Generation never writes to that directory. Do not replace an original SVG with a preview without an explicit visual review and a separate publication decision.

The bundled Liberation Sans fonts are unmodified and distributed under the SIL Open Font License; see `assets/fonts/Liberation-LICENSE.txt`. Text is converted to SVG paths, so published SVGs do not need font files or JavaScript.

## Data and layout

See `DATASPEC.md` for the JSON schema and `ARCHITECTURE.md` for the renderer design. Per-line `presentation.width`, `minHeight`, `baselineY`, and `paddingX` values preserve the established reference canvas geometry. The archived Illustrator implementation is under `references/illustrator/` and remains available in Git history.

## Verification status

CI checks strict types, schema validation, deterministic generation, browser bounds, and unchanged production assets. Visual review is still required before making any generated SVG a production replacement; successful generation alone does not establish typographic parity.
