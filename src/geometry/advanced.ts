import type { Geometry } from '../validation/schemas.js';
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

interface AdvancedSegment {
  readonly pathIndex: number;
  readonly key: string;
  readonly points: readonly Point[];
  readonly color: string;
  readonly shared: boolean;
  readonly groupId: string;
  readonly order: number;
}

interface AdvancedGeometry {
  readonly routes: readonly RoutePath[];
  readonly stations: ReadonlyMap<string, Point>;
  readonly stationOrder: readonly string[];
  readonly bounds: Bounds;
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
const segmentKey = (a: string, b: string): string => `${a}->${b}`;

export function hasAdvancedGeometry(geometry: Geometry): boolean {
  return (geometry.stationPositions?.length ?? 0) > 0 || geometry.paths.some((path) =>
    (path.lanes?.length ?? 0) > 0
    || (path.merges?.length ?? 0) > 0
    || path.splits?.some((split) => split.lane !== undefined));
}

function validateGeometry(geometry: Geometry): void {
  const pathIds = new Set<string>();
  const stationIds = new Set<string>();
  for (const path of geometry.paths) {
    if (pathIds.has(path.id)) throw new Error(`Duplicate geometry path ID '${path.id}'`);
    pathIds.add(path.id);
    if (path.lanes && path.lanes.length !== path.stations.length) {
      throw new Error(`Path '${path.id}' must provide one lane per station`);
    }
    const seen = new Set<string>();
    for (const id of path.stations) {
      if (seen.has(id)) throw new Error(`Duplicate station ID '${id}' in geometry path '${path.id}'`);
      seen.add(id);
      stationIds.add(id);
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
    const mergeStations = new Set<string>();
    for (const merge of path.merges ?? []) {
      const index = path.stations.indexOf(merge.at);
      if (index <= 0) throw new Error(`Merge station '${merge.at}' in path '${path.id}' must occur after the first station`);
      if (mergeStations.has(merge.at)) throw new Error(`Duplicate merge at station '${merge.at}' in path '${path.id}'`);
      if (splitStations.has(merge.at)) throw new Error(`Station '${merge.at}' cannot be both a split and a merge in path '${path.id}'`);
      mergeStations.add(merge.at);
    }
  }
  const positioned = new Set<string>();
  for (const position of geometry.stationPositions ?? []) {
    if (!stationIds.has(position.station)) throw new Error(`Station position references unknown station '${position.station}'`);
    if (positioned.has(position.station)) throw new Error(`Duplicate station position for '${position.station}'`);
    positioned.add(position.station);
  }
}

/** A shared station has one global column and lane; branches may have different lengths. */
function resolveStationPositions(
  geometry: Geometry,
  lanesByPath: readonly (readonly number[])[],
): ReadonlyMap<string, { column: number; lane: number }> {
  const positions = new Map<string, { column: number; lane: number }>();
  const columnByStation = new Map<string, number>();
  const laneByStation = new Map<string, number>();
  geometry.paths.forEach((path, pathIndex) => {
    path.stations.forEach((id, index) => {
      const explicit = geometry.stationPositions?.find((position) => position.station === id);
      const previousColumn = columnByStation.get(id);
      const column = explicit?.column ?? index;
      if (previousColumn !== undefined && previousColumn !== column) {
        throw new Error(`Station '${id}' has conflicting columns ${previousColumn} and ${column}`);
      }
      columnByStation.set(id, column);
      const previousLane = laneByStation.get(id);
      const lane = explicit?.lane ?? lanesByPath[pathIndex]![index]!;
      if (previousLane !== undefined && previousLane !== lane) {
        throw new Error(`Station '${id}' has conflicting lanes ${previousLane} and ${lane}; use stationPositions[].lane`);
      }
      laneByStation.set(id, lane);
    });
  });
  for (const [id, column] of columnByStation) positions.set(id, { column, lane: laneByStation.get(id)! });
  return positions;
}

function resolvePathLanes(geometry: Geometry): readonly (readonly number[])[] {
  let nextUp = 1;
  let nextDown = 1;
  return geometry.paths.map((path) => {
    const lanes = path.lanes ? [...path.lanes] : Array.from({ length: path.stations.length }, () => 0);
    if (!path.lanes) {
      let lane = 0;
      for (let index = 0; index < path.stations.length; index++) {
        const merge = path.merges?.find((merge) => merge.at === path.stations[index]);
        if (merge) lane = merge.lane ?? 0;
        lanes[index] = lane;
        const split = path.splits?.find((split) => split.at === path.stations[index]);
        if (!split) continue;
        if (split.lane !== undefined) lane = split.lane;
        else lane = (split.direction ?? 'up') === 'up' ? -nextUp++ : nextDown++;
        if (index + 1 < lanes.length) lanes[index + 1] = lane;
      }
    }
    for (const position of geometry.stationPositions ?? []) {
      if (position.lane === undefined) continue;
      path.stations.forEach((id, index) => {
        if (id === position.station) lanes[index] = position.lane!;
      });
    }
    for (const split of path.splits ?? []) {
      const index = path.stations.indexOf(split.at);
      if (split.lane !== undefined && lanes[index + 1] !== split.lane) {
        throw new Error(`Split lane at '${split.at}' conflicts with resolved lanes in path '${path.id}'`);
      }
    }
    for (const merge of path.merges ?? []) {
      const index = path.stations.indexOf(merge.at);
      if (merge.lane !== undefined && lanes[index] !== merge.lane) {
        throw new Error(`Merge lane at '${merge.at}' conflicts with resolved lanes in path '${path.id}'`);
      }
    }
    return lanes;
  });
}

function connectorPoints(start: Point, end: Point, angle: number, minJoin: number, fromSplit: boolean): Point[] {
  const available = end.x - start.x;
  if (available <= 0) throw new Error('Advanced route stations must advance horizontally');
  const vertical = Math.abs(end.y - start.y);
  if (vertical < 0.001) return [start, end];
  const tangent = Math.abs(Math.tan(angle * Math.PI / 180));
  if (fromSplit) {
    const lead = Math.min(minJoin, available * 0.2);
    const run = Math.min(vertical / Math.max(tangent, 0.0001), Math.max(0, available - lead));
    return [
      start,
      ...(lead > 0 ? [{ x: round(start.x + lead), y: start.y }] : []),
      { x: round(start.x + lead + run), y: end.y },
      end,
    ];
  }
  // A merge must arrive at its station on the diagonal. Flattening at the
  // start of the connector makes the junction appear to happen early.
  const run = Math.min(vertical / Math.max(tangent, 0.0001), available);
  const diagonalStartX = end.x - run;
  return [
    start,
    ...(diagonalStartX > start.x + 0.001 ? [{ x: round(diagonalStartX), y: start.y }] : []),
    end,
  ];
}

function buildAdvancedGeometry(line: ResolvedLine, config: LinearLayoutConfig): AdvancedGeometry {
  const geometry = line.geometry!;
  validateGeometry(geometry);
  const layout = {
    baseAngle: geometry.layout?.baseAngle ?? DEFAULT_LAYOUT.baseAngle,
    laneOffset: geometry.layout?.laneOffset ?? DEFAULT_LAYOUT.laneOffset,
    laneXJoinLength: geometry.layout?.laneXJoinLength ?? DEFAULT_LAYOUT.laneXJoinLength,
  };
  const left = config.paddingX;
  const right = config.width - config.paddingX;
  if (right - left < 200) throw new Error(`Line '${line.id}' has insufficient horizontal space`);
  const lanesByPath = resolvePathLanes(geometry);
  const positions = resolveStationPositions(geometry, lanesByPath);
  const maxColumn = Math.max(...[...positions.values()].map((position) => position.column));
  if (maxColumn < 1) throw new Error(`Line '${line.id}' advanced geometry has no horizontal route span`);
  const spacing = (right - left) / maxColumn;
  const laneGap = Math.max(
    config.stationRadius * 2 * layout.laneOffset,
    config.labelFontSize * 2 + config.iconSize * 2 + config.contentGap * 2,
  );
  const minJoin = config.stationRadius * 2 * layout.laneXJoinLength;
  const pointsByPath = geometry.paths.map((path, pathIndex) => path.stations.map((id, index) => {
    const position = positions.get(id)!;
    return {
      x: round(left + position.column * spacing),
      y: round(config.baselineY + (position.lane ?? lanesByPath[pathIndex]![index]!) * laneGap),
    };
  }));
  const occupied = new Map<string, string>();
  for (const [pathIndex, points] of pointsByPath.entries()) {
    points.forEach((point, index) => {
      const id = geometry.paths[pathIndex]!.stations[index]!;
      const key = `${point.x},${point.y}`;
      const owner = occupied.get(key);
      if (owner && owner !== id) throw new Error(`Stations '${owner}' and '${id}' overlap`);
      occupied.set(key, id);
    });
  }

  const usesBySegment = new Map<string, { pathIndex: number; points: Point[] }[]>();
  const stationOrder: string[] = [];
  const seenStations = new Set<string>();
  geometry.paths.forEach((path, pathIndex) => {
    const points = pointsByPath[pathIndex]!;
    path.stations.forEach((id) => {
      if (!seenStations.has(id)) {
        seenStations.add(id);
        stationOrder.push(id);
      }
    });
    for (let index = 0; index < points.length - 1; index++) {
      const start = points[index]!;
      const end = points[index + 1]!;
      if (end.x <= start.x) throw new Error(`Advanced route stations must advance horizontally from '${path.stations[index]}' to '${path.stations[index + 1]}'`);
      const split = path.splits?.find((split) => split.at === path.stations[index]);
      const merge = path.merges?.find((merge) => merge.at === path.stations[index + 1]);
      let segmentPoints = [start, end];
      if (split || merge || Math.abs(start.y - end.y) > 0.001) {
        const angle = split?.angle ?? merge?.angle ?? layout.baseAngle;
        segmentPoints = connectorPoints(start, end, angle, minJoin, Boolean(split));
      }
      const key = segmentKey(path.stations[index]!, path.stations[index + 1]!);
      const uses = usesBySegment.get(key) ?? [];
      uses.push({ pathIndex, points: segmentPoints });
      usesBySegment.set(key, uses);
    }
  });
  const renderedSegments: AdvancedSegment[] = [];
  geometry.paths.forEach((path, pathIndex) => {
    for (let index = 0; index < path.stations.length - 1; index++) {
      const key = segmentKey(path.stations[index]!, path.stations[index + 1]!);
      const uses = usesBySegment.get(key)!;
      const use = uses.find((candidate) => candidate.pathIndex === pathIndex)!;
      const shared = uses.length > 1;
      const sameGeometry = uses.every((candidate) => candidate.points.length === use.points.length
        && candidate.points.every((point, pointIndex) => samePoint(point, use.points[pointIndex]!)));
      const neutral = shared && sameGeometry && geometry.layout?.trunkStyle !== 'stacked';
      if (neutral && uses[0]!.pathIndex !== pathIndex) continue;
      let points = use.points;
      let color = neutral ? '#000000' : path.color.toUpperCase();
      let groupId = neutral ? `trunk-${key}` : `path-${pathIndex}`;
      if (shared && geometry.layout?.trunkStyle === 'stacked') {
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
      renderedSegments.push({
        pathIndex,
        key,
        points,
        color,
        shared,
        groupId,
        order: pathIndex * 10000 + index,
      });
    }
  });
  renderedSegments.sort((a, b) => a.order - b.order);
  const routes: RoutePath[] = [];
  const groups = new Map<string, AdvancedSegment[]>();
  for (const segment of renderedSegments) {
    const group = groups.get(segment.groupId) ?? [];
    group.push(segment);
    groups.set(segment.groupId, group);
  }
  for (const group of groups.values()) {
    group.sort((a, b) => a.order - b.order);
    let current: { id: string; color: string; points: Point[]; shared: boolean } | undefined;
    for (const segment of group) {
      if (!current || !samePoint(current.points[current.points.length - 1]!, segment.points[0]!)) {
        if (current) routes.push(current);
        current = {
          id: segment.groupId.startsWith('trunk-') ? segment.groupId : geometry.paths[segment.pathIndex]!.id,
          color: segment.color,
          points: [...segment.points],
          shared: segment.shared,
        };
      } else {
        current.points.push(...segment.points.slice(1));
      }
    }
    if (current) routes.push(current);
  }
  const bounds = unionBounds(renderedSegments.flatMap((segment) => segment.points.map((point): Bounds => ({
    left: point.x - config.lineStroke / 2,
    top: point.y - config.lineStroke / 2,
    right: point.x + config.lineStroke / 2,
    bottom: point.y + config.lineStroke / 2,
  }))))!;
  const stations = new Map<string, Point>();
  geometry.paths.forEach((path, pathIndex) => {
    path.stations.forEach((id, stationIndex) => stations.set(id, pointsByPath[pathIndex]![stationIndex]!));
  });
  return { routes, stations, stationOrder, bounds };
}

function registryForLine(line: ResolvedLine): readonly ResolvedStation[] {
  const registry = line.registryStations ?? line.stations;
  const byId = new Map(registry.map((station) => [station.id, station]));
  for (const id of line.geometry?.paths.flatMap((path) => path.stations) ?? []) {
    if (!byId.has(id)) throw new Error(`Station '${id}' is missing from resolved registry`);
  }
  return registry;
}

export function calculateAdvancedLayout(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  options: LayoutOptions = {},
): LinearLayout {
  const geometry = line.geometry;
  if (!geometry) throw new Error(`Line '${line.id}' has no geometry`);
  const built = buildAdvancedGeometry(line, config);
  const registry = registryForLine(line);
  const stationById = new Map(registry.map((station) => [station.id, station]));
  const stationIds = [...built.stationOrder].sort((a, b) => {
    const pointA = built.stations.get(a)!;
    const pointB = built.stations.get(b)!;
    return pointA.x - pointB.x || pointA.y - pointB.y || a.localeCompare(b);
  });
  const stations = stationIds.map((id) => built.stations.get(id)!);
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
    routeBounds: built.bounds,
    trunkY: config.baselineY,
    lineStart: { x: config.paddingX, y: config.baselineY },
    lineEnd: { x: config.width - config.paddingX, y: config.baselineY },
    centerTrunk: geometry.layout?.centerTrunk ?? DEFAULT_LAYOUT.centerTrunk,
  });
  const dy = base.baseline.y - config.baselineY;
  const routePaths = built.routes.map((route) => ({
    ...route,
    points: route.points.map((point) => ({ x: point.x, y: round(point.y + dy) })),
  }));
  return { ...base, routePaths, stationIds };
}
