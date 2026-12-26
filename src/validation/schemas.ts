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
  lineStroke: z.number().positive().finite().optional(),
  stationRadius: z.number().positive().finite().optional(),
  stationStroke: z.number().nonnegative().finite().optional(),
  paddingX: z.number().nonnegative().finite().optional(),
  baselineY: z.number().finite().optional(),
  width: z.number().positive().finite().optional(),
  minHeight: z.number().positive().finite().optional(),
  terminalPadding: z.number().nonnegative().finite().optional(),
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
}).strict();

export const lineSchema = z.object({
  id: identifierSchema,
  line_name: z.string().trim().min(1),
  years: z.string().trim().optional().default(''),
  color: colorSchema,
  stations: z.array(identifierSchema).min(2),
  system: z.string().trim().min(1).optional(),
  region: z.string().trim().min(1).optional(),
  presentation: linePresentationSchema.optional(),
}).strict().superRefine((line, context) => {
  const seen = new Set<string>();
  for (const [index, id] of line.stations.entries()) {
    if (seen.has(id)) context.addIssue({ code: 'custom', path: ['stations', index], message: `Duplicate station ID '${id}' in a linear route` });
    seen.add(id);
  }
});

export const sourceSchemas = { stationRegistry: stationRegistrySchema, line: lineSchema } as const;

export type StationDefinition = z.infer<typeof stationDefinitionSchema>;
export type StationRegistry = z.infer<typeof stationRegistrySchema>;
export type Line = z.infer<typeof lineSchema>;
export type LinePresentation = z.infer<typeof linePresentationSchema>;
export type Icon = z.infer<typeof iconSchema>;
export type LabelOverride = z.infer<typeof labelOverrideSchema>;
