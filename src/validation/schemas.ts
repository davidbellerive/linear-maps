import { z } from 'zod';

export const colorSchema = z.string().regex(/^#[0-9a-fA-F]{6}$/, 'Expected a six-digit HEX colour such as #D30F1D');
export const identifierSchema = z.string().trim().min(1).max(160).regex(/^[A-Za-z0-9][A-Za-z0-9._-]*$/, 'IDs may contain letters, numbers, dots, underscores and hyphens');

export const iconSchema = z.union([
  z.string().trim().min(1),
  z.object({ key: z.string().trim().min(1), scale: z.number().positive().finite().optional() }).strict(),
]).transform((icon) => typeof icon === 'string' ? { key: icon.trim(), scale: 1 } : { key: icon.key.trim(), scale: icon.scale ?? 1 });

export const stationDefinitionSchema = z.object({
  label: z.string().trim().min(1),
  label2: z.string().trim().min(1).optional(),
  labels: z.array(z.string().trim().min(1)).min(1).optional(),
  connections: z.array(identifierSchema).optional(),
  icons: z.array(iconSchema).optional(),
}).strict();

export const stationRegistrySchema = z.object({
  system: z.string().trim().min(1),
  region: z.string().trim().min(1),
  network: z.record(identifierSchema, z.object({
    label: z.string().trim().min(1),
    short_label: z.string().trim().max(2).optional(),
    color: colorSchema,
  }).strict()).default({}),
  stations: z.record(identifierSchema, stationDefinitionSchema),
}).strict().superRefine((registry, context) => {
  for (const [id, station] of Object.entries(registry.stations)) {
    const labels = station.labels ?? [station.label, ...(station.label2 ? [station.label2] : [])];
    if (labels.some((label) => label.includes('\n') || label.includes('\r'))) {
      context.addIssue({ code: 'custom', path: ['stations', id, 'labels'], message: 'Use labels or ~ for line breaks, not raw newlines' });
    }
    if (station.labels && station.labels[0] !== station.label) {
      context.addIssue({ code: 'custom', path: ['stations', id, 'labels'], message: 'The first labels entry must match label' });
    }
  }
});

export const labelOverrideSchema = z.object({
  labels: z.array(z.string().trim().min(1)).min(1).optional(),
  position: z.enum(['above', 'below']).optional(),
  rotation: z.number().finite().optional(),
  xOffset: z.number().finite().optional(),
  yOffset: z.number().finite().optional(),
}).strict();

const angleSchema = z.number().finite().positive().max(179);
export const geometryLayoutSchema = z.object({
  baseAngle: angleSchema.optional(),
  laneOffset: z.number().positive().finite().optional(),
  laneXJoinLength: z.number().nonnegative().finite().optional(),
  centerTrunk: z.boolean().optional(),
  clearanceLabel: z.number().nonnegative().finite().optional(),
  clearanceIcon: z.number().nonnegative().finite().optional(),
  trunkStyle: z.enum(['neutral', 'stacked']).optional(),
}).strict();
export const geometrySplitSchema = z.object({
  at: identifierSchema,
  direction: z.enum(['up', 'down']).optional(),
  angle: angleSchema.optional(),
  /** Explicit signed lane for the station immediately after this split. */
  lane: z.number().int().finite().optional(),
}).strict();
export const geometryMergeSchema = z.object({
  at: identifierSchema,
  angle: angleSchema.optional(),
  /** Explicit signed lane at the merge station. Defaults to the trunk lane 0. */
  lane: z.number().int().finite().optional(),
}).strict();
export const geometryStationPositionSchema = z.object({
  station: identifierSchema,
  /** Optional global zero-based horizontal column for this shared station. */
  column: z.number().int().nonnegative().optional(),
  /** Optional signed lane shared by every route through this station. */
  lane: z.number().int().finite().optional(),
}).strict();
export const geometryPathSchema = z.object({
  id: identifierSchema,
  color: colorSchema,
  stations: z.array(identifierSchema).min(2),
  splits: z.array(geometrySplitSchema).optional(),
  merges: z.array(geometryMergeSchema).optional(),
  /** Optional explicit signed lane for every station on this path. */
  lanes: z.array(z.number().int().finite()).optional(),
}).strict().superRefine((path, context) => {
  const seen = new Set<string>();
  for (const [index, id] of path.stations.entries()) {
    if (seen.has(id)) context.addIssue({ code: 'custom', path: ['stations', index], message: `Duplicate station ID '${id}' in geometry path` });
    seen.add(id);
  }
  if (path.lanes && path.lanes.length !== path.stations.length) {
    context.addIssue({ code: 'custom', path: ['lanes'], message: 'lanes must have one entry per station' });
  }
  const splitStations = new Set<string>();
  for (const [index, split] of (path.splits ?? []).entries()) {
    const stationIndex = path.stations.indexOf(split.at);
    if (stationIndex < 0 || stationIndex === path.stations.length - 1) {
      context.addIssue({ code: 'custom', path: ['splits', index, 'at'], message: `Split station '${split.at}' must occur before the final station` });
    }
    if (splitStations.has(split.at)) context.addIssue({ code: 'custom', path: ['splits', index, 'at'], message: `Duplicate split at station '${split.at}'` });
    splitStations.add(split.at);
  }
  const mergeStations = new Set<string>();
  for (const [index, merge] of (path.merges ?? []).entries()) {
    const stationIndex = path.stations.indexOf(merge.at);
    if (stationIndex <= 0) {
      context.addIssue({ code: 'custom', path: ['merges', index, 'at'], message: `Merge station '${merge.at}' must occur after the first station` });
    }
    if (mergeStations.has(merge.at)) {
      context.addIssue({ code: 'custom', path: ['merges', index, 'at'], message: `Duplicate merge at station '${merge.at}'` });
    }
    mergeStations.add(merge.at);
  }
});
export const geometrySchema = z.object({
  line: identifierSchema.optional(),
  layout: geometryLayoutSchema.optional(),
  /** Optional station placement overrides for shared or non-aligned stations. */
  stationPositions: z.array(geometryStationPositionSchema).optional(),
  paths: z.array(geometryPathSchema).min(2),
}).strict().superRefine((geometry, context) => {
  const ids = new Set<string>();
  const stationIds = new Set<string>();
  for (const [index, path] of geometry.paths.entries()) {
    if (ids.has(path.id)) context.addIssue({ code: 'custom', path: ['paths', index, 'id'], message: `Duplicate geometry path ID '${path.id}'` });
    ids.add(path.id);
    for (const station of path.stations) stationIds.add(station);
  }
  const positionedStations = new Set<string>();
  for (const [index, position] of (geometry.stationPositions ?? []).entries()) {
    if (!stationIds.has(position.station)) {
      context.addIssue({ code: 'custom', path: ['stationPositions', index, 'station'], message: `Unknown station '${position.station}'` });
    }
    if (positionedStations.has(position.station)) {
      context.addIssue({ code: 'custom', path: ['stationPositions', index], message: `Duplicate station position for '${position.station}'` });
    }
    positionedStations.add(position.station);
  }
});

export const linePresentationSchema = z.object({
  labels: z.record(identifierSchema, labelOverrideSchema).optional(),
  labelMode: z.enum(['angled', 'vertical', 'horizontal']).optional(),
  labelTilt: z.number().finite().optional(),
  labelClearance: z.number().nonnegative().finite().optional(),
  labelXOffset: z.number().finite().optional(),
  labelYOffset: z.number().finite().optional(),
  labelFontSize: z.number().positive().finite().optional(),
  labelLineHeight: z.number().positive().finite().optional(),
  labelRotation: z.number().finite().optional(),
  autoWrap: z.boolean().optional(),
  maxLabelLines: z.number().int().min(2).max(6).optional(),
  lineStroke: z.number().positive().finite().optional(),
  stationRadius: z.number().positive().finite().optional(),
  stationStroke: z.number().nonnegative().finite().optional(),
  paddingX: z.number().nonnegative().finite().optional(),
  baselineY: z.number().finite().optional(),
  width: z.number().positive().finite().optional(),
  minHeight: z.number().positive().finite().optional(),
  terminalPadding: z.number().nonnegative().finite().optional(),
  iconBaseScale: z.number().positive().finite().optional(),
  iconMinScale: z.number().positive().finite().optional(),
  iconMaxScale: z.number().positive().finite().optional(),
  maxIconsPerRow: z.number().int().positive().optional(),
  iconXGap: z.number().nonnegative().finite().optional(),
  iconYGap: z.number().nonnegative().finite().optional(),
  iconYOffset: z.number().nonnegative().finite().optional(),
  iconSizeRatio: z.number().positive().finite().optional(),
  titleTemplate: z.string().optional(),
  subtitleTemplate: z.string().optional(),
  footerText: z.string().optional(),
  showTitle: z.boolean().optional(),
  showSubtitle: z.boolean().optional(),
  showFooter: z.boolean().optional(),
  showConnections: z.boolean().optional(),
  showIcons: z.boolean().optional(),
  connectionSize: z.number().positive().finite().optional(),
  iconSize: z.number().positive().finite().optional(),
}).strict().superRefine((presentation, context) => {
  const min = presentation.iconMinScale ?? 0.5;
  const max = presentation.iconMaxScale ?? 3;
  if (min > max) context.addIssue({ code: 'custom', path: ['iconMinScale'], message: 'iconMinScale cannot exceed iconMaxScale' });
});

export const lineSchema = z.object({
  id: identifierSchema,
  line_name: z.string().trim().min(1),
  years: z.string().trim().optional().default(''),
  color: colorSchema,
  stations: z.union([z.array(identifierSchema).min(2), z.string().trim().min(1)]),
  system: z.string().trim().min(1).optional(),
  region: z.string().trim().min(1).optional(),
  /** Optional reference to a network-level extension. Line configuration remains primary. */
  networkExtension: identifierSchema.optional(),
  presentation: linePresentationSchema.optional(),
}).strict().superRefine((line, context) => {
  if (!Array.isArray(line.stations)) return;
  const seen = new Set<string>();
  for (const [index, id] of line.stations.entries()) {
    if (seen.has(id)) context.addIssue({ code: 'custom', path: ['stations', index], message: `Duplicate station ID '${id}' in a linear route` });
    seen.add(id);
  }
});

export const networkExtensionDefinitionSchema = z.object({
  id: identifierSchema,
  services: z.record(identifierSchema, z.object({
    label: z.string().trim().min(1),
    short_label: z.string().trim().max(2).optional(),
    color: colorSchema,
  }).strict()).optional(),
  interchanges: z.record(identifierSchema, z.array(identifierSchema)).optional(),
  sharedTrack: z.object({
    mode: z.enum(['neutral', 'stacked', 'badges']),
    services: z.array(identifierSchema).min(2).optional(),
    badgeStations: z.array(identifierSchema).min(1).optional(),
  }).strict().superRefine((shared, context) => {
    if (shared.mode === 'badges') {
      if (!shared.services?.length) context.addIssue({ code: 'custom', path: ['services'], message: 'Badge mode requires at least two services' });
      if (!shared.badgeStations?.length) context.addIssue({ code: 'custom', path: ['badgeStations'], message: 'Badge mode requires at least one badge station' });
    }
  }).optional(),
  presentation: linePresentationSchema.optional(),
}).strict();

export const networkExtensionFileSchema = z.object({
  version: z.literal(1),
  extensions: z.record(identifierSchema, networkExtensionDefinitionSchema),
}).strict().superRefine((file, context) => {
  const entries = Object.entries(file.extensions);
  if (entries.length === 0) {
    context.addIssue({ code: 'custom', path: ['extensions'], message: 'At least one network extension is required' });
  }
  for (const [key, extension] of entries) {
    if (key !== extension.id) {
      context.addIssue({ code: 'custom', path: ['extensions', key, 'id'], message: `Extension ID '${extension.id}' must match its key '${key}'` });
    }
  }
});

export const sourceSchemas = { stationRegistry: stationRegistrySchema, line: lineSchema, geometry: geometrySchema, networkExtensionFile: networkExtensionFileSchema } as const;

export type StationDefinition = z.infer<typeof stationDefinitionSchema>;
export type StationRegistry = z.infer<typeof stationRegistrySchema>;
export type Line = z.infer<typeof lineSchema>;
export type LinePresentation = z.infer<typeof linePresentationSchema>;
export type Icon = z.infer<typeof iconSchema>;
export type LabelOverride = z.infer<typeof labelOverrideSchema>;
export type Geometry = z.infer<typeof geometrySchema>;
export type GeometryPathDefinition = z.infer<typeof geometryPathSchema>;
export type GeometrySplit = z.infer<typeof geometrySplitSchema>;
export type GeometryMerge = z.infer<typeof geometryMergeSchema>;
export type GeometryStationPosition = z.infer<typeof geometryStationPositionSchema>;
export type NetworkExtensionFile = z.infer<typeof networkExtensionFileSchema>;
export type NetworkExtensionDefinition = z.infer<typeof networkExtensionDefinitionSchema>;
