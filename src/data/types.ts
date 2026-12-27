import type { Geometry, Icon, LabelOverride, LinePresentation, StationRegistry } from '../validation/schemas.js';

export interface ResolvedStation {
  readonly id: string;
  readonly labels: readonly string[];
  readonly connections: readonly string[];
  readonly icons: readonly Icon[];
  readonly overrides: Readonly<LabelOverride>;
}

export interface ResolvedLine {
  readonly id: string;
  readonly system: string;
  readonly region: string;
  readonly name: string;
  readonly years: string;
  readonly color: string;
  readonly stations: readonly ResolvedStation[];
  readonly presentation: LinePresentation;
  readonly network: StationRegistry['network'];
  readonly sourceFile: string;
  readonly registryFile: string;
  readonly networkExtension?: string;
  readonly geometry?: Geometry;
  readonly registryStations?: readonly ResolvedStation[];
}

export interface Network {
  readonly lines: readonly ResolvedLine[];
  readonly registries: ReadonlyMap<string, StationRegistry>;
}
