import { readFile, readdir } from 'node:fs/promises';
import path from 'node:path';
import { parseJson, stationRegistrySchema, lineSchema, type Line, type StationRegistry } from '../validation/index.js';
import type { Network, ResolvedLine, ResolvedStation } from './types.js';

export interface LoadOptions {
  readonly rootDir?: string;
  readonly region?: string;
  readonly system?: string;
  readonly line?: string;
}

function matches(value: string, filter: string | undefined): boolean {
  if (!filter) return true;
  const normalized = filter.toLocaleLowerCase();
  return value.toLocaleLowerCase() === normalized || value.toLocaleLowerCase().includes(normalized);
}

function splitLabelLines(station: { label: string; label2?: string | undefined; labels?: string[] | undefined }): string[] {
  const labels = station.labels ?? [station.label, ...(station.label2 ? [station.label2] : [])];
  return labels.flatMap((label) => label.split('~').map((part) => part.trim()).filter(Boolean));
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

    const files = (await readdir(folderPath, { withFileTypes: true }))
      .filter((entry) => entry.isFile() && entry.name.endsWith('.json') && entry.name !== 'stations.json' && entry.name !== 'geometry.json')
      .map((entry) => entry.name)
      .sort((a, b) => a.localeCompare(b));

    for (const file of files) {
      const filePath = path.join(folderPath, file);
      const raw = parseJson(await readFile(filePath, 'utf8'), lineSchema, filePath);
      if (!matches(raw.id, options.line) && !matches(raw.line_name, options.line)) continue;
      if (lineIds.has(raw.id)) throw new Error(`Duplicate line ID '${raw.id}' in ${filePath}`);
      lineIds.add(raw.id);
      if (raw.system && raw.system !== registry.system) throw new Error(`System mismatch in ${filePath}: ${raw.system} != ${registry.system}`);
      if (raw.region && raw.region !== registry.region) throw new Error(`Region mismatch in ${filePath}: ${raw.region} != ${registry.region}`);

      const stations: ResolvedStation[] = raw.stations.map((id) => {
        const station = registry.stations[id];
        if (!station) throw new Error(`${filePath}: station ID '${id}' is missing from ${registryPath}`);
        return {
          id,
          labels: splitLabelLines(station),
          connections: [...new Set(station.connections ?? [])],
          icons: [...(station.icons ?? [])],
          overrides: raw.presentation?.labels?.[id] ?? {},
        };
      });
      for (const station of stations) {
        for (const connection of station.connections) {
          if (connection !== raw.id && !registry.network[connection]) {
            throw new Error(`${filePath}: station '${station.id}' references unknown connection '${connection}' in ${registryPath}`);
          }
        }
      }
      const line: Line = raw;
      lines.push({
        id: line.id,
        system: registry.system,
        region: registry.region,
        name: line.line_name,
        years: line.years,
        color: line.color.toUpperCase(),
        stations,
        presentation: line.presentation ?? {},
        network: registry.network,
        sourceFile: filePath,
        registryFile: registryPath,
      });
    }
  }

  if (lines.length === 0) throw new Error('No lines matched the requested filters');
  lines.sort((a, b) => `${a.system}/${a.region}/${a.id}`.localeCompare(`${b.system}/${b.region}/${b.id}`));
  return { lines, registries };
}
