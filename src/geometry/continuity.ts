import type { Point } from './types.js';

export interface SegmentUse {
  readonly pathIndex: number;
  readonly points: readonly Point[];
}

export type SegmentUses = ReadonlyMap<string, readonly SegmentUse[]>;

const round = (value: number): number => Math.round(value * 100) / 100;
const samePoint = (a: Point, b: Point): boolean => Math.abs(a.x - b.x) < 0.001 && Math.abs(a.y - b.y) < 0.001;

function addOffset(point: Point, offset: Point): Point {
  return { x: round(point.x + offset.x), y: round(point.y + offset.y) };
}

/** Offset only the interior of a shared segment, retaining station anchors. */
export function offsetSharedSegment(
  points: readonly Point[],
  amount: number,
  minJoin: number,
): Point[] {
  if (points.length < 2) return [...points];
  const start = points[0]!;
  const end = points[points.length - 1]!;
  const dx = end.x - start.x;
  const dy = end.y - start.y;
  const length = Math.hypot(dx, dy);
  if (length < 0.001) return [...points];
  const normal = { x: -dy / length * amount, y: dx / length * amount };
  const interior = points.slice(1, -1).map((point) => addOffset(point, normal));

  if (interior.length === 0) {
    // A straight shared segment needs explicit transition points. The middle
    // stays parallel to the other stacked routes; the endpoints remain at the
    // stations so adjacent segments and branch connectors cannot jump.
    const lead = Math.min(minJoin, length * 0.2);
    const along = { x: dx / length * lead, y: dy / length * lead };
    interior.push(
      addOffset({ x: start.x + along.x, y: start.y + along.y }, normal),
      addOffset({ x: end.x - along.x, y: end.y - along.y }, normal),
    );
  }

  const result = [start, ...interior, end];
  return result.filter((point, index) => index === 0 || !samePoint(point, result[index - 1]!));
}

export function stackedSegmentAmount(
  pathIndex: number,
  uses: readonly SegmentUse[],
  lineStroke: number,
): number {
  const rank = uses.findIndex((use) => use.pathIndex === pathIndex);
  return (rank - (uses.length - 1) / 2) * lineStroke * 1.25;
}
