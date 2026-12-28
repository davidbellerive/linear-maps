import type { Point } from './types.js';

export interface SegmentUse {
  readonly pathIndex: number;
  readonly points: readonly Point[];
}

export interface StackedPath {
  readonly stations: readonly string[];
}

export type SegmentUses = ReadonlyMap<string, readonly SegmentUse[]>;
export type StackedSegmentPoints = ReadonlyMap<number, ReadonlyMap<string, readonly Point[]>>;

interface OffsetPoint {
  readonly point: Point;
  readonly target: number;
}

const round = (value: number): number => Math.round(value * 100) / 100;
const samePoint = (a: Point, b: Point): boolean => Math.abs(a.x - b.x) < 0.001 && Math.abs(a.y - b.y) < 0.001;
const clamp = (value: number): number => Math.max(0, Math.min(1, value));

function addOffset(point: Point, offset: Point): Point {
  return { x: round(point.x + offset.x), y: round(point.y + offset.y) };
}

function distance(a: Point, b: Point): number {
  return Math.hypot(b.x - a.x, b.y - a.y);
}

function cumulativeDistances(points: readonly Point[]): number[] {
  const result = [0];
  for (let index = 1; index < points.length; index++) {
    result.push(result[index - 1]! + distance(points[index - 1]!, points[index]!));
  }
  return result;
}

function pointAt(points: readonly Point[], cumulative: readonly number[], target: number): Point {
  if (target <= 0) return points[0]!;
  const total = cumulative[cumulative.length - 1]!;
  if (target >= total) return points[points.length - 1]!;
  let index = 1;
  while (index < cumulative.length && cumulative[index]! < target) index++;
  const start = points[index - 1]!;
  const end = points[index]!;
  const startDistance = cumulative[index - 1]!;
  const length = cumulative[index]! - startDistance;
  const t = length < 0.001 ? 0 : (target - startDistance) / length;
  return { x: start.x + (end.x - start.x) * t, y: start.y + (end.y - start.y) * t };
}

/** Offset a polyline, tapering only at shared-section boundaries. */
function offsetPolyline(
  points: readonly Point[],
  amount: number,
  startTransition: boolean,
  endTransition: boolean,
  minJoin: number,
): OffsetPoint[] {
  const cumulative = cumulativeDistances(points);
  if (points.length < 2 || Math.abs(amount) < 0.001) {
    return points.map((point, index) => ({ point, target: cumulative[index]! }));
  }
  const start = points[0]!;
  const end = points[points.length - 1]!;
  const length = distance(start, end);
  if (length < 0.001) return points.map((point, index) => ({ point, target: cumulative[index]! }));
  const normal = {
    x: -(end.y - start.y) / length * amount,
    y: (end.x - start.x) / length * amount,
  };
  const total = cumulative[cumulative.length - 1]!;
  const lead = Math.min(minJoin, total * 0.2);
  const samples = new Set<number>(cumulative);
  samples.add(0);
  samples.add(total);
  if (startTransition && lead > 0) samples.add(lead);
  if (endTransition && lead > 0) samples.add(total - lead);
  return [...samples].sort((a, b) => a - b).map((target) => {
    const startFactor = startTransition && lead > 0 ? clamp(target / lead) : 1;
    const endFactor = endTransition && lead > 0 ? clamp((total - target) / lead) : 1;
    const factor = Math.min(startFactor, endFactor);
    return {
      point: addOffset(pointAt(points, cumulative, target), { x: normal.x * factor, y: normal.y * factor }),
      target,
    };
  });
}

/** Offset one shared segment while retaining its station anchors at boundaries. */
export function offsetSharedSegment(
  points: readonly Point[],
  amount: number,
  startTransition: boolean,
  endTransition: boolean,
  minJoin: number,
): Point[] {
  const result = offsetPolyline(points, amount, startTransition, endTransition, minJoin).map((entry) => entry.point);
  return result.filter((point, index) => index === 0 || !samePoint(point, result[index - 1]!));
}

/**
 * Build stacked geometry for contiguous shared-section runs.
 *
 * A connected group of paths has one stable offset. Each run is offset as a
 * complete polyline, so turns and intermediate shared stations cannot reset
 * the offset. Only the first and last boundaries of a run taper to stations,
 * which is where a route leaves or joins the shared section.
 */
export function stackedSegmentPoints(
  paths: readonly StackedPath[],
  usesBySegment: SegmentUses,
  segmentKey: (start: string, end: string) => string,
  lineStroke: number,
  minJoin: number,
): StackedSegmentPoints {
  const parent = new Map<number, number>();
  const sharedByPath = new Map<number, Set<string>>();
  const ensure = (pathIndex: number): void => {
    if (!parent.has(pathIndex)) parent.set(pathIndex, pathIndex);
  };
  const find = (pathIndex: number): number => {
    const current = parent.get(pathIndex)!;
    if (current === pathIndex) return pathIndex;
    const root = find(current);
    parent.set(pathIndex, root);
    return root;
  };
  const union = (a: number, b: number): void => {
    ensure(a);
    ensure(b);
    const rootA = find(a);
    const rootB = find(b);
    if (rootA !== rootB) parent.set(rootB, rootA);
  };
  const addShared = (pathIndex: number, key: string): void => {
    ensure(pathIndex);
    const shared = sharedByPath.get(pathIndex) ?? new Set<string>();
    shared.add(key);
    sharedByPath.set(pathIndex, shared);
  };

  for (const [key, uses] of usesBySegment) {
    if (uses.length < 2) continue;
    const first = uses[0]!.pathIndex;
    addShared(first, key);
    for (const use of uses.slice(1)) {
      union(first, use.pathIndex);
      addShared(use.pathIndex, key);
    }
  }

  const components = new Map<number, number[]>();
  for (const pathIndex of parent.keys()) {
    const root = find(pathIndex);
    const component = components.get(root) ?? [];
    component.push(pathIndex);
    components.set(root, component);
  }
  const amountByPath = new Map<number, number>();
  for (const component of components.values()) {
    const ordered = [...component].sort((a, b) => a - b);
    ordered.forEach((pathIndex, rank) => {
      amountByPath.set(pathIndex, (rank - (ordered.length - 1) / 2) * lineStroke * 1.25);
    });
  }

  const result: Map<number, Map<string, readonly Point[]>> = new Map();
  paths.forEach((path, pathIndex) => {
    const byKey = new Map<string, readonly Point[]>();
    const shared = sharedByPath.get(pathIndex) ?? new Set<string>();
    const amount = amountByPath.get(pathIndex) ?? 0;
    const isShared = (index: number): boolean => {
      if (index < 0 || index >= path.stations.length - 1) return false;
      return shared.has(segmentKey(path.stations[index]!, path.stations[index + 1]!));
    };

    for (let runStart = 0; runStart < path.stations.length - 1;) {
      if (!isShared(runStart)) {
        runStart++;
        continue;
      }
      let runEnd = runStart;
      while (isShared(runEnd + 1)) runEnd++;
      const runPoints: Point[] = [];
      const ranges: { start: number; end: number }[] = [];
      for (let index = runStart; index <= runEnd; index++) {
        const key = segmentKey(path.stations[index]!, path.stations[index + 1]!);
        const use = usesBySegment.get(key)!.find((candidate) => candidate.pathIndex === pathIndex)!;
        runPoints.push(...(runPoints.length === 0 ? use.points : use.points.slice(1)));
        ranges.push({ start: runPoints.length - use.points.length, end: runPoints.length - 1 });
      }
      const offset = offsetPolyline(runPoints, amount, !isShared(runStart - 1), !isShared(runEnd + 1), minJoin);
      const cumulative = cumulativeDistances(runPoints);
      ranges.forEach((range, rangeIndex) => {
        const stationIndex = runStart + rangeIndex;
        const key = segmentKey(path.stations[stationIndex]!, path.stations[stationIndex + 1]!);
        const startTarget = cumulative[range.start]!;
        const endTarget = cumulative[range.end]!;
        const points = offset
          .filter((entry) => entry.target >= startTarget - 0.001 && entry.target <= endTarget + 0.001)
          .map((entry) => entry.point);
        byKey.set(key, points.filter((point, index) => index === 0 || !samePoint(point, points[index - 1]!)));
      });
      runStart = runEnd + 1;
    }
    result.set(pathIndex, byKey);
  });
  return result;
}
