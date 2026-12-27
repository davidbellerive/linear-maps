import { readFile, readdir } from 'node:fs/promises';
import path from 'node:path';
import {
  parseJson,
  stationRegistrySchema,
  lineSchema,
  geometrySchema,
  iconSchema,
  type Line,
  type StationRegistry,
  type StationDefinition,
  type Geometry,
  type Icon,
} from '../validation/index.js';
import type { Network, ResolvedLine, ResolvedStation } from './types.js';

export interface LoadOptions {
  readonly rootDir?: string;
  readonly region?: string;
  readonly system?: string;
  readonly line?: string;
}

export interface InlineStation {
  readonly id: string;
  readonly labels: readonly string[];
  readonly icons: readonly Icon[];
  readonly hasIconList: boolean;
}

function matches(value: string, filter: string | undefined): boolean {
  if (!filter) return true;
  const normalized = filter.toLocaleLowerCase();
  return value.toLocaleLowerCase() === normalized || value.toLocaleLowerCase().includes(normalized);
}

function slugify(value: string): string {
  return value.normalize('NFKD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

function normalizedName(value: string): string {
  return slugify(value.split('~')[0] ?? value);
}

function splitLabelLines(station: StationDefinition): string[] {
  const labels = station.labels ?? [station.label, ...(station.label2 ? [station.label2] : [])];
  const rows = labels.flatMap((label) => label.split('~').map((part) => part.trim()).filter(Boolean));
  if (!rows.length) throw new Error(`Station '${station.label}' has no label rows`);
  return rows;
}

function resolveStation(
  id: string,
  station: StationDefinition,
  overrides: ResolvedStation['overrides'],
): ResolvedStation {
  const labels = overrides.labels
    ? overrides.labels.flatMap((label) => label.split('~').map((part) => part.trim()).filter(Boolean))
    : splitLabelLines(station);
  if (!labels.length) throw new Error(`Station '${id}' has no label rows`);
  return {
    id,
    labels,
    connections: [...new Set(station.connections ?? [])],
    icons: [...(station.icons ?? [])],
    overrides: overrides.labels ? { ...overrides, labels: [...labels] } : overrides,
  };
}

function inlineDefinition(inline: InlineStation): StationDefinition {
  return {
    label: inline.labels[0]!,
    labels: [...inline.labels],
    icons: [...inline.icons],
  };
}

/** Parse Station~Secondary{icon:scale,other} without modifying source data. */
export function parseInlineStation(token: string): InlineStation {
  const source = token.trim();
  const match = source.match(/^(.*)\{([^{}]*)\}$/);
  if (!match && /[{}]/.test(source)) throw new Error(`Invalid inline station token '${token}'`);
  const base = (match?.[1] ?? source).trim();
  const labels = base.split('~').map((part) => part.trim()).filter(Boolean);
  if (!labels.length) throw new Error(`Station token '${token}' has no label`);
  const hasIconList = match !== null;
  const icons = hasIconList && match[2] ? match[2]!.split(',').map((entry) => {
    const [rawKey, scaleText, ...rest] = entry.trim().split(':');
    const key = rawKey?.trim();
    if (!key || rest.length || (scaleText !== undefined && (!Number.isFinite(Number(scaleText)) || Number(scaleText) <= 0))) {
      throw new Error(`Invalid icon entry '${entry}' for station '${base}'`);
    }
    return iconSchema.parse({ key, ...(scaleText === undefined ? {} : { scale: Number(scaleText) }) });
  }) : [];
  return { id: labels[0]!, labels, icons, hasIconList };
}

function stationIdForToken(token: string, registry: StationRegistry): string {
  const inline = parseInlineStation(token);
  if (registry.stations[inline.id]) return inline.id;
  const slug = slugify(inline.id);
  if (registry.stations[slug]) return slug;
  const name = normalizedName(inline.id);
  const candidates = Object.entries(registry.stations).filter(([id, station]) =>
    normalizedName(id) === name || normalizedName(station.label) === name,
  );
  if (candidates.length === 1) return candidates[0]![0];
  if (candidates.length > 1) throw new Error(`Inline station '${inline.id}' matches more than one registry station`);
  return slug || inline.id;
}

function rawTokens(raw: Line): string[] {
  const tokens = Array.isArray(raw.stations)
    ? raw.stations
    : raw.stations.split('|').map((token) => token.trim()).filter(Boolean);
  if (tokens.length < 2) throw new Error(`Line '${raw.id}' requires at least two stations`);
  return tokens;
}

function sameSet(a: ReadonlySet<string>, b: ReadonlySet<string>): boolean {
  return a.size === b.size && [...a].every((value) => b.has(value));
}

function isSubset(a: ReadonlySet<string>, b: ReadonlySet<string>): boolean {
  return [...a].every((value) => b.has(value));
}

export async function loadNetwork(options: LoadOptions = {}): Promise<Network> {
  const rootDir = path.resolve(options.rootDir ?? process.cwd());
  const linesRoot = path.join(rootDir, 'data', 'lines');
  const entries = await readdir(linesRoot, { withFileTypes: true });
  const systemFolders = entries.filter((entry) => entry.isDirectory()).map((entry) => entry.name).sort((a, b) => a.localeCompare(b));
  if (systemFolders.length === 0) throw new Error(`No system folders found in ${linesRoot}`);

  const lines: ResolvedLine[] = [];
  const registries = new Map<string, StationRegistry>();
  const lineIds = new Set<string>();

  for (const folder of systemFolders) {
    const folderPath = path.join(linesRoot, folder);
    const registryPath = path.join(folderPath, 'stations.json');
    const registry = parseJson(await readFile(registryPath, 'utf8'), stationRegistrySchema, registryPath);
    if (!matches(registry.system, options.system) || !matches(registry.region, options.region)) continue;
    registries.set(folder, registry);

    const geometryPath = path.join(folderPath, 'geometry.json');
    let geometry: Geometry | undefined;
    try {
      geometry = parseJson(await readFile(geometryPath, 'utf8'), geometrySchema, geometryPath);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
    const geometryStationIds = new Set(geometry?.paths.flatMap((route) => route.stations) ?? []);
    const files = (await readdir(folderPath, { withFileTypes: true }))
      .filter((entry) => entry.isFile() && entry.name.endsWith('.json') && entry.name !== 'stations.json' && entry.name !== 'geometry.json')
      .map((entry) => entry.name)
      .sort((a, b) => a.localeCompare(b));
    let geometryMatched = false;
    let geometryMatchCount = 0;

    for (const file of files) {
      const filePath = path.join(folderPath, file);
      const raw = parseJson(await readFile(filePath, 'utf8'), lineSchema, filePath);
      if (!matches(raw.id, options.line) && !matches(raw.line_name, options.line)) continue;
      if (lineIds.has(raw.id)) throw new Error(`Duplicate line ID '${raw.id}' in ${filePath}`);
      lineIds.add(raw.id);
      if (raw.system && raw.system !== registry.system) throw new Error(`System mismatch in ${filePath}: ${raw.system} != ${registry.system}`);
      if (raw.region && raw.region !== registry.region) throw new Error(`Region mismatch in ${filePath}: ${raw.region} != ${registry.region}`);

      const tokens = rawTokens(raw);
      const inlineMode = typeof raw.stations === 'string';
      const stations: ResolvedStation[] = [];
      const stationMap = new Map<string, ResolvedStation>();
      for (const token of tokens) {
        const inline = inlineMode ? parseInlineStation(token) : undefined;
        const id = inline ? stationIdForToken(token, registry) : token;
        const registered = registry.stations[id];
        if (!registered && !inline) throw new Error(`${filePath}: station ID '${token}' is missing from ${registryPath}`);
        let definition = registered ?? inlineDefinition(inline!);
        if (registered && inline) {
          // Inline metadata augments the registry: connections remain intact,
          // while an explicit icon list replaces the registry icon list.
          definition = {
            ...registered,
            ...(inline.labels.length > 1
              ? { label: inline.labels[0]!, labels: [...inline.labels] }
              : {}),
            ...(inline.hasIconList ? { icons: [...inline.icons] } : {}),
          };
        }
        const resolved = resolveStation(
          id,
          definition,
          raw.presentation?.labels?.[id]
            ?? (inline ? raw.presentation?.labels?.[inline.id] : undefined)
            ?? {},
        );
        if (stationMap.has(id)) throw new Error(`${filePath}: duplicate station ID '${id}' in a linear route`);
        stations.push(resolved);
        stationMap.set(id, resolved);
      }

      let lineGeometry: Geometry | undefined;
      if (geometry) {
        const routeIds = new Set(stations.map((station) => station.id));
        const matchesGeometry = geometry.line === raw.id
          || (geometry.line === undefined && (
            sameSet(routeIds, geometryStationIds)
            || (files.length === 1 && isSubset(routeIds, geometryStationIds))
          ));
        if (matchesGeometry) {
          lineGeometry = geometry;
          geometryMatched = true;
          geometryMatchCount++;
          for (const id of geometryStationIds) {
            if (!stationMap.has(id)) {
              const station = registry.stations[id];
              if (!station) throw new Error(`${geometryPath}: station ID '${id}' is missing from ${registryPath}`);
              stationMap.set(id, resolveStation(id, station, raw.presentation?.labels?.[id] ?? {}));
            }
          }
        }
      }

      const routeStationIds = new Set(stations.map((station) => station.id));
      const stationsToValidate = lineGeometry
        ? [...stationMap.values()].filter((station) => routeStationIds.has(station.id) || geometryStationIds.has(station.id))
        : stations;
      for (const station of stationsToValidate) {
        for (const connection of station.connections) {
          if (connection !== raw.id && !registry.network[connection]) {
            throw new Error(`${filePath}: station '${station.id}' references unknown connection '${connection}' in ${registryPath}`);
          }
        }
      }

      lines.push({
        id: raw.id,
        system: registry.system,
        region: registry.region,
        name: raw.line_name,
        years: raw.years,
        color: raw.color.toUpperCase(),
        stations,
        presentation: raw.presentation ?? {},
        network: registry.network,
        sourceFile: filePath,
        registryFile: registryPath,
        ...(raw.networkExtension ? { networkExtension: raw.networkExtension } : {}),
        ...(lineGeometry ? { geometry: lineGeometry } : {}),
        ...(lineGeometry ? { registryStations: [...stationMap.values()] } : {}),
      });
    }
    if (geometryMatchCount > 1) throw new Error(`${geometryPath}: geometry matches more than one line; set geometry.line explicitly`);
    if (geometry && files.length > 0 && !geometryMatched && !options.line) {
      const target = geometry.line ? `line '${geometry.line}'` : 'a line with the same station IDs';
      throw new Error(`${geometryPath}: geometry must target ${target} in ${folderPath}`);
    }
  }

  if (lines.length === 0) throw new Error('No lines matched the requested filters');
  lines.sort((a, b) => `${a.system}/${a.region}/${a.id}`.localeCompare(`${b.system}/${b.region}/${b.id}`));
  return { lines, registries };
}
