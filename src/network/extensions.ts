import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { networkExtensionFileSchema, parseJson } from '../validation/index.js';
import type { NetworkExtensionDefinition, NetworkExtensionFile, StationRegistry } from '../validation/schemas.js';
import type { ResolvedLine, ResolvedStation } from '../data/types.js';

export type { NetworkExtensionDefinition, NetworkExtensionFile };

export async function loadNetworkExtensions(rootDir: string): Promise<NetworkExtensionFile | undefined> {
  const filePath = path.join(rootDir, 'network', 'extensions.json');
  try {
    return parseJson(await readFile(filePath, 'utf8'), networkExtensionFileSchema, filePath);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined;
    throw error;
  }
}

/**
 * Apply an explicitly referenced network extension after the line has loaded.
 * Line presentation and station overrides always take precedence.
 */
export function applyNetworkExtension(
  line: ResolvedLine,
  registry: StationRegistry,
  extension: NetworkExtensionDefinition | undefined,
): ResolvedLine {
  if (!line.networkExtension || !extension) return line;
  const stations = (line.registryStations ?? line.stations).map((station): ResolvedStation => {
    const connections = [...station.connections];
    connections.push(...(extension.interchanges?.[station.id] ?? []));
    if (extension.sharedTrack?.mode === 'badges' && extension.sharedTrack.badgeStations?.includes(station.id)) {
      connections.push(...(extension.sharedTrack.services ?? []));
    }
    return {
      ...station,
      connections: [...new Set(connections)],
    };
  });
  const network = { ...registry.network, ...(extension.services ?? {}) };
  const routeStationIds = new Set(line.stations.map((station) => station.id));
  const geometryStationIds = new Set(line.geometry?.paths.flatMap((route) => route.stations) ?? []);
  for (const station of stations) {
    if (!routeStationIds.has(station.id) && !geometryStationIds.has(station.id)) continue;
    for (const connection of station.connections) {
      if (connection !== line.id && !network[connection]) {
        throw new Error(`Network extension '${extension.id}' adds unknown connection '${connection}' for station '${station.id}' on line '${line.id}'`);
      }
    }
  }
  if (extension.sharedTrack?.mode === 'badges') {
    for (const service of extension.sharedTrack.services ?? []) {
      if (!network[service]) {
        throw new Error(`Network extension '${extension.id}' references unknown shared service '${service}'`);
      }
    }
  }
  const presentation = {
    ...extension.presentation,
    ...line.presentation,
    ...(extension.presentation?.labels || line.presentation?.labels
      ? { labels: { ...extension.presentation?.labels, ...line.presentation?.labels } }
      : {}),
  };
  return {
    ...line,
    stations: line.registryStations
      ? stations.filter((station) => line.stations.some((routeStation) => routeStation.id === station.id))
      : stations,
    ...(line.registryStations ? { registryStations: stations } : {}),
    presentation,
    network,
  };
}
