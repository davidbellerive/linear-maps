# Capability matrix

This matrix compares the data specification with actual renderer behavior. It distinguishes implemented behavior from schema acceptance and planned work.

Status meanings:

- **Implemented:** rendered or otherwise used by the active pipeline and covered by tests or samples.
- **Limited:** active, but with explicit constraints or incomplete editorial control.
- **Reserved:** accepted by the schema but not currently rendered or consumed.
- **Planned:** not implemented in the active pipeline.

| Area | Configuration or behavior | Status | Actual behavior and limitations |
|---|---|---|---|
| Product | Simple ordered line diagrams | Implemented | Stations are spaced on a horizontal route when no geometry is supplied. |
| Product | Branching and merges | Implemented, with geometry constraints | Multiple paths, lanes, splits, merges, and shared stations are supported. Advanced routes must advance horizontally between stations. |
| Product | Optional network extensions | Implemented, limited | Explicit line references and `--network-extensions` add service and interchange context. They do not create a general network layout. |
| Data | `stations.json` system registry | Implemented | Supplies system, region, network services, station labels, connections, and icons. |
| Data | Ordered line `stations` array | Implemented | Station order is preserved and duplicates are rejected for linear routes. |
| Data | Inline station tokens | Implemented, limited | Supports IDs, `~` label rows, and icon lists in the pipe-delimited station string form. Complex authoring should prefer registry data. |
| Topology | Station connections | Implemented | Registry connection IDs are resolved and rendered as markers; unknown connections are rejected. |
| Geometry | Linear spacing | Implemented | Even station spacing between horizontal padding values. No general non-uniform spacing without geometry. |
| Geometry | `geometry.json` path selection | Implemented | Geometry targets a line explicitly or by an unambiguous station set. |
| Geometry | `paths[].stations` and `color` | Implemented | Defines route order and colour for each geometry path. |
| Geometry | `paths[].lanes` | Implemented | Signed lanes control vertical separation. Lane arrays must match station counts. |
| Geometry | `splits[].direction` and `lane` | Implemented | Declares automatic or explicit branch departure. |
| Geometry | `merges[].lane` and `angle` | Implemented, corrected | Merge connectors arrive at the declared station using the requested angle where horizontal space permits. |
| Geometry | `stationPositions[].column` | Implemented, limited | Provides global horizontal station placement. Routes must remain monotonic in columns. |
| Geometry | `stationPositions[].lane` | Implemented | Resolves shared station lanes and rejects conflicting placements. |
| Geometry | `layout.baseAngle` | Implemented | Controls split and merge connector angles. |
| Geometry | `layout.laneOffset` | Implemented | Controls lane separation within geometry constraints. |
| Geometry | `layout.laneXJoinLength` | Implemented | Controls the horizontal lead after a split. |
| Geometry | `layout.centerTrunk` | Implemented | Controls trunk-centering behavior in geometry layout. |
| Geometry | `layout.trunkStyle` | Implemented | `neutral` uses a neutral shared trunk; `stacked` retains separate coloured paths with endpoint-preserving interior offsets. |
| Geometry | Route continuity | Implemented | Each colored route remains one connected polyline through shared and branch-only sections; disconnected route IDs are reported by `diagnose`. |
| Geometry | Intermediate Bézier control points | Planned | Not in the current schema or renderer. Do not infer support from the presence of generic route points. |
| Presentation | Canvas `width`, `minHeight`, `baselineY`, `paddingX` | Implemented | Used by layout configuration and final artboard calculation. |
| Presentation | `lineStroke`, `stationRadius`, `stationStroke` | Implemented | Controls route and station marker styling. |
| Presentation | Arbitrary station marker styles | Planned | Radius and stroke are configurable, but marker shape and arbitrary per-station styles are not. |
| Presentation | `labelMode`, `labelRotation`, `labelTilt` | Implemented, limited | Horizontal, vertical, and tilted label modes affect resolved rotation. Editorial placement still requires review. |
| Presentation | `labelFontSize`, `labelLineHeight`, `labelClearance` | Implemented | Controls label typography, row spacing, and station clearance. |
| Presentation | `labelXOffset`, `labelYOffset`, `terminalPadding` | Limited / reserved | `labelXOffset` and `labelYOffset` are used. `terminalPadding` is accepted but not consumed by the active layout. |
| Presentation | `presentation.labels` | Implemented | Per-station label rows, position, rotation, and offsets override line defaults for that line. |
| Presentation | `labels` and `label2` registry rows | Implemented | Explicit rows preserve multilingual and secondary names. |
| Presentation | `~` label row breaks | Implemented | Creates explicit rows without relying on automatic wrapping. |
| Presentation | `autoWrap` and `maxLabelLines` | Implemented, limited | Balanced wrapping occurs only when enabled and within the configured limits. |
| Presentation | `showTitle`, `showSubtitle`, `showFooter` | Implemented | Boolean fields control optional header and footer output. |
| Presentation | Title and subtitle templates | Implemented, limited | `{name}`, `{id}`, `{system}`, `{region}`, `{years}`, and `{years_paren}` are replaced in both templates. Unknown tokens remain literal. |
| Presentation | `footerText` | Implemented, limited | Footer text is literal and does not expand template tokens. |
| Presentation | Arbitrary per-element presentation overrides | Limited | Station label overrides exist. There is no general per-route, per-icon, or arbitrary element override system. |
| Markers | Connection circles and pills | Implemented | A short label of at most two characters produces a circle; other labels produce pills. |
| Markers | `showConnections` and `connectionSize` | Implemented | Controls connection visibility and marker sizing. |
| Icons | SVG, PNG, JPEG assets | Implemented | Assets are embedded as data URLs; SVG is preferred over other formats. |
| Icons | Per-icon scale and scale bounds | Implemented | Scale is multiplied by the base scale and clamped to configured limits. |
| Icons | `showIcons`, `iconSize`, `iconSizeRatio` | Implemented | Controls icon visibility and base size. |
| Icons | `maxIconsPerRow`, gap and offset fields | Implemented | Controls centered row layout and spacing. |
| Icons | Arbitrary icon coordinates or per-icon placement | Planned | Icons are placed in rows below connections or stations, not at arbitrary coordinates. |
| Network | `networkExtension` line reference | Implemented | Retains an explicit extension ID without implicitly merging network files. |
| Network | `network/extensions.json` | Implemented, opt-in | Loaded only with `--network-extensions`; schema and service references are validated. |
| Network | Extension `services` and `interchanges` | Implemented | Adds service definitions and station connection IDs. |
| Network | Extension `sharedTrack.mode: badges` | Implemented | Adds service badges at configured stations and validates required services. |
| Network | Extension `sharedTrack.mode: neutral|stacked` | Reserved | Accepted by schema but does not change rendering yet. Use line geometry for shared-track rendering. |
| Network | Coordinated network-wide automatic layout | Planned | Not implemented and not a prerequisite for simple line rendering. |
| Rendering | Standalone deterministic SVG | Implemented | Text is outlined, icons embedded, coordinates rounded, and output ordering deterministic. |
| Rendering | Geographic projection | Planned | Not implemented. |
| Rendering | General vector editor replacement | Planned / out of scope | The product is a transit diagram generator, not a general SVG editor. |

## Configuration precedence

For presentation values, the effective order from lowest to highest precedence is:

1. Built-in defaults in `src/config/defaults.ts`.
2. Optional network extension `presentation`, only when extension loading is enabled and the line references it.
3. Line `presentation`.
4. Station-specific `presentation.labels.<station-id>` for that station's label properties.

For topology, line station order and geometry remain authoritative. Network extensions add service and interchange context but do not replace route topology or geometry.

## Audit notes

- A field passing Zod validation does not imply that it affects SVG output.
- `terminalPadding` is reserved in the current implementation.
- `neutral` and `stacked` network extension modes are reserved; geometry `layout.trunkStyle` is implemented separately.
- Visual quality is not fully determined by schema validity or browser bounds checks.
- The matrix should be updated whenever a field becomes implemented, reserved, removed, or changes behavior.
