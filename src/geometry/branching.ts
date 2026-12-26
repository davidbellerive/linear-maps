import type { Geometry, GeometryPathDefinition } from '../validation/schemas.js';
import type { ResolvedLine, ResolvedStation } from '../data/types.js';
import type { Bounds, Point } from './types.js';
import { unionBounds } from './types.js';
import { avoidLabelCollisions, layoutStationLabel } from '../layout/labels.js';
import { layoutStationMarkers } from '../layout/markers.js';
import { finalizeLayout } from '../layout/common.js';
import type {
  LabelLayout,
  LayoutOptions,
  LinearLayout,
  LinearLayoutConfig,
  MarkerLayout,
  RoutePath,
  TextMeasurer,
} from '../layout/types.js';

interface Segment {
  readonly pathIndex: number;
  readonly key: string;
  readonly points: readonly Point[];
  readonly color: string;
  readonly shared: boolean;
  readonly groupId: string;
  readonly order: number;
}

interface BuiltGeometry {
  readonly segments: readonly Segment[];
  readonly stationPoints: ReadonlyMap<string, Point>;
  readonly stationOrder: readonly string[];
  readonly routeBounds: Bounds;
  readonly trunkY: number;
  readonly centerTrunk: boolean;
}

const DEFAULT_LAYOUT = {
  baseAngle: 45,
  laneOffset: 1.2,
  laneXJoinLength: 1,
  centerTrunk: true,
  clearanceLabel: 1,
  clearanceIcon: 1,
  trunkStyle: 'neutral',
} as const;

const round = (value: number): number => Math.round(value * 100) / 100;
const samePoint = (a: Point, b: Point): boolean => Math.abs(a.x - b.x) < 0.001 && Math.abs(a.y - b.y) < 0.001;
const segmentKey = (a: string, b: string): string => [a, b].sort().join('::');

/** Assign a new lane in each direction after each declared split. */
export function allocatePathLanes(
  paths: readonly GeometryPathDefinition[],
): readonly (readonly number[])[] {
  let nextUp = 1;
  let nextDown = 1;
  return paths.map((path) => {
    const lanes = Array.from({ length: path.stations.length }, () => 0);
    let lane = 0;
    for (let index = 0; index < path.stations.length; index++) {
      lanes[index] = lane;
      const split = path.splits?.find((candidate) => candidate.at === path.stations[index]);
      if (!split) continue;
      const direction = split.direction ?? 'up';
      lane = direction === 'up' ? -nextUp++ : nextDown++;
      if (index + 1 < lanes.length) lanes[index + 1] = lane;
    }
    return lanes;
  });
}

function validateGeometry(geometry: Geometry): void {
  const pathIds = new Set<string>();
  for (const path of geometry.paths) {
    if (pathIds.has(path.id)) throw new Error(`Duplicate geometry path ID '${path.id}'`);
    pathIds.add(path.id);
    const seen = new Set<string>();
    for (const id of path.stations) {
      if (seen.has(id)) throw new Error(`Duplicate station ID '${id}' in geometry path '${path.id}'`);
      seen.add(id);
    }
    const splitStations = new Set<string>();
    for (const split of path.splits ?? []) {
      const index = path.stations.indexOf(split.at);
      if (index < 0 || index === path.stations.length - 1) {
        throw new Error(`Split station '${split.at}' in path '${path.id}' must occur before the final station`);
      }
      if (splitStations.has(split.at)) throw new Error(`Duplicate split at station '${split.at}' in path '${path.id}'`);
      splitStations.add(split.at);
    }
  }
}

function buildGeometry(line: ResolvedLine, config: LinearLayoutConfig): BuiltGeometry {
  const geometry = line.geometry!;
  validateGeometry(geometry);
  const layout = {
    baseAngle: geometry.layout?.baseAngle ?? DEFAULT_LAYOUT.baseAngle,
    laneOffset: geometry.layout?.laneOffset ?? DEFAULT_LAYOUT.laneOffset,
    laneXJoinLength: geometry.layout?.laneXJoinLength ?? DEFAULT_LAYOUT.laneXJoinLength,
    centerTrunk: geometry.layout?.centerTrunk ?? DEFAULT_LAYOUT.centerTrunk,
    trunkStyle: geometry.layout?.trunkStyle ?? DEFAULT_LAYOUT.trunkStyle,
  };
  const paths = geometry.paths;
  const left = config.paddingX;
  const right = config.width - config.paddingX;
  if (right - left < 200) throw new Error(`Line '${line.id}' has insufficient horizontal space`);
  const maxStations = Math.max(...paths.map((path) => path.stations.length));
  const spacing = (right - left) / (maxStations - 1);
  // Keep the configured lane ratio as a minimum, but reserve enough vertical
  // space for multiline labels and icon rows on adjacent lanes.
  const laneGap = Math.max(
    config.stationRadius * 2 * layout.laneOffset,
    config.labelFontSize * 2 + config.iconSize * 2 + config.contentGap * 2,
  );
  const minJoin = config.stationRadius * 2 * layout.laneXJoinLength;
  const lanesByPath = allocatePathLanes(paths);
  const stationIndices = new Map<string, number>();
  const stationOrder: string[] = [];
  for (const path of paths) {
    path.stations.forEach((id, index) => {
      const previous = stationIndices.get(id);
      if (previous !== undefined && previous !== index) {
        throw new Error(`Station '${id}' occurs at different path indices in geometry for line '${line.id}'`);
      }
      if (previous === undefined) {
        stationIndices.set(id, index);
        stationOrder.push(id);
      }
    });
  }

  const stationPoints = new Map<string, Point>();
  const usesBySegment = new Map<string, { pathIndex: number; points: Point[] }[]>();
  paths.forEach((path, pathIndex) => {
    const lanes = lanesByPath[pathIndex]!;
    const points = path.stations.map((_, index) => ({
      x: left + index * spacing,
      y: round(config.baselineY + lanes[index]! * laneGap),
    }));
    points.forEach((point, index) => {
      const id = path.stations[index]!;
      const previous = stationPoints.get(id);
      if (previous && !samePoint(previous, point)) {
        throw new Error(`Station '${id}' has conflicting lane positions in geometry for line '${line.id}'`);
      }
      stationPoints.set(id, point);
    });
    for (let index = 0; index < points.length - 1; index++) {
      const start = points[index]!;
      const end = points[index + 1]!;
      const split = path.splits?.find((candidate) => candidate.at === path.stations[index]);
      let segmentPoints = [start, end];
      if (split) {
        const vertical = Math.abs(lanes[index + 1]!) * laneGap;
        const angle = split.angle ?? layout.baseAngle;
        const available = end.x - start.x;
        const lead = Math.min(minJoin, available * 0.2);
        const connectorRun = Math.min(
          vertical / Math.tan(angle * Math.PI / 180),
          Math.max(0, available - lead),
        );
        // Keep the split station on the trunk briefly, change lanes over the
        // requested angle, then continue parallel to the trunk on the new lane.
        segmentPoints = [
          start,
          { x: round(start.x + lead), y: start.y },
          { x: round(start.x + lead + connectorRun), y: end.y },
          end,
        ];
      }
      const key = segmentKey(path.stations[index]!, path.stations[index + 1]!);
      const uses = usesBySegment.get(key) ?? [];
      uses.push({ pathIndex, points: segmentPoints });
      usesBySegment.set(key, uses);
    }
  });

  const segments: Segment[] = [];
  paths.forEach((path, pathIndex) => {
    for (let index = 0; index < path.stations.length - 1; index++) {
      const key = segmentKey(path.stations[index]!, path.stations[index + 1]!);
      const uses = usesBySegment.get(key)!;
      const use = uses.find((candidate) => candidate.pathIndex === pathIndex)!;
      const shared = uses.length > 1;
      const sameGeometry = uses.every((candidate) => candidate.points.length === use.points.length
        && candidate.points.every((point, pointIndex) => samePoint(point, use.points[pointIndex]!)));
      const neutral = shared && sameGeometry && layout.trunkStyle !== 'stacked';
      if (neutral && uses[0]!.pathIndex !== pathIndex) continue;
      let points = use.points;
      let color = neutral ? '#000000' : path.color.toUpperCase();
      let groupId = neutral ? `trunk-${key}` : `path-${pathIndex}`;
      if (shared && layout.trunkStyle === 'stacked') {
        const amount = (uses.findIndex((candidate) => candidate.pathIndex === pathIndex) - (uses.length - 1) / 2)
          * config.lineStroke * 0.75;
        const first = points[0]!;
        const last = points[points.length - 1]!;
        const length = Math.hypot(last.x - first.x, last.y - first.y) || 1;
        const offset = {
          x: -((last.y - first.y) / length) * amount,
          y: ((last.x - first.x) / length) * amount,
        };
        points = points.map((point) => ({ x: round(point.x + offset.x), y: round(point.y + offset.y) }));
        groupId = `path-${pathIndex}`;
      }
      segments.push({ pathIndex, key, points, color, shared, groupId, order: pathIndex * 10000 + index });
    }
  });
  segments.sort((a, b) => a.order - b.order);
  const routeBounds = unionBounds(segments.flatMap((segment) => segment.points.map((point): Bounds => ({
    left: point.x - config.lineStroke / 2,
    top: point.y - config.lineStroke / 2,
    right: point.x + config.lineStroke / 2,
    bottom: point.y + config.lineStroke / 2,
  }))))!;
  return {
    segments,
    stationPoints,
    stationOrder,
    routeBounds,
    trunkY: config.baselineY,
    centerTrunk: layout.centerTrunk,
  };
}

function makeRoutePaths(segments: readonly Segment[], paths: readonly GeometryPathDefinition[]): RoutePath[] {
  const result: RoutePath[] = [];
  const grouped = new Map<string, Segment[]>();
  for (const segment of segments) {
    const group = grouped.get(segment.groupId) ?? [];
    group.push(segment);
    grouped.set(segment.groupId, group);
  }
  for (const group of grouped.values()) {
    group.sort((a, b) => a.order - b.order);
    const first = group[0]!;
    let current: { id: string; color: string; points: Point[]; shared: boolean } | undefined;
    for (const segment of group) {
      if (!current || !samePoint(current.points[current.points.length - 1]!, segment.points[0]!)) {
        if (current) result.push(current);
        current = {
          id: segment.groupId.startsWith('trunk-') ? segment.groupId : paths[segment.pathIndex]!.id,
          color: segment.color,
          points: [...segment.points],
          shared: segment.shared,
        };
      } else {
        current.points.push(...segment.points.slice(1));
      }
    }
    if (current) result.push(current);
  }
  return result;
}

function registryForLine(line: ResolvedLine): readonly ResolvedStation[] {
  const registry = line.registryStations ?? line.stations;
  const byId = new Map(registry.map((station) => [station.id, station]));
  for (const id of line.geometry?.paths.flatMap((path) => path.stations) ?? []) {
    if (!byId.has(id)) throw new Error(`Station '${id}' is missing from resolved registry`);
  }
  return registry;
}

export function calculateBranchingLayout(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  options: LayoutOptions = {},
): LinearLayout {
  const geometry = line.geometry;
  if (!geometry) throw new Error(`Line '${line.id}' has no geometry`);
  const built = buildGeometry(line, config);
  const registry = registryForLine(line);
  const stationById = new Map(registry.map((station) => [station.id, station]));
  const stationIds = [...built.stationOrder].sort((a, b) => {
    const pointA = built.stationPoints.get(a)!;
    const pointB = built.stationPoints.get(b)!;
    return pointA.x - pointB.x || pointA.y - pointB.y || a.localeCompare(b);
  });
  const stations = stationIds.map((id) => built.stationPoints.get(id)!);
  const labelClearance = ((geometry.layout?.clearanceLabel ?? 1) - 1) * config.labelClearance;
  const iconClearance = ((geometry.layout?.clearanceIcon ?? 1) - 1) * config.iconGapY;

  let labels: LabelLayout[] = stationIds.map((id, index) => {
    const station = stationById.get(id);
    if (!station) throw new Error(`Station '${id}' is missing from registry`);
    const lane = stations[index]!.y - config.baselineY;
    return layoutStationLabel(station, stations[index]!, line, measure, config, {
      defaultSide: lane < 0 ? 'above' : lane > 0 ? 'below' : 'above',
      clearance: labelClearance,
      spacing: config.width / Math.max(2, stationIds.length),
    });
  });
  labels = avoidLabelCollisions(labels);
  const markers: MarkerLayout[] = stationIds.flatMap((id, index) => {
    const station = stationById.get(id)!;
    const lane = stations[index]!.y - config.baselineY;
    return layoutStationMarkers(station, stations[index]!, labels[index]!, line, config, {
      ...options,
      markerSide: lane < 0 ? 'above' : 'below',
      iconClearance,
    });
  });
  const base = finalizeLayout(line, measure, config, {
    stations,
    labels,
    markers,
    routeBounds: built.routeBounds,
    trunkY: built.trunkY,
    lineStart: { x: config.paddingX, y: built.trunkY },
    lineEnd: { x: config.width - config.paddingX, y: built.trunkY },
    centerTrunk: built.centerTrunk,
  });
  const dy = base.baseline.y - built.trunkY;
  const routePaths = makeRoutePaths(built.segments, geometry.paths).map((route) => ({
    ...route,
    points: route.points.map((point) => ({ x: point.x, y: round(point.y + dy) })),
  }));
  return { ...base, routePaths, stationIds };
}

export function hasBranchingGeometry(line: ResolvedLine): boolean {
  return Boolean(line.geometry);
}
