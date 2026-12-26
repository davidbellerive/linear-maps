import type { Point } from './types.js';

export interface LinearGeometryConfig {
  readonly width: number;
  readonly paddingX: number;
  readonly baselineY: number;
}

export interface LinearGeometry {
  readonly stations: readonly Point[];
  readonly lineStart: Point;
  readonly lineEnd: Point;
  readonly spacing: number;
}

export function calculateLinearGeometry(stationCount: number, config: LinearGeometryConfig): LinearGeometry {
  if (!Number.isInteger(stationCount) || stationCount < 2) throw new Error('A linear route requires at least two stations');
  const left = config.paddingX;
  const right = config.width - config.paddingX;
  if (!Number.isFinite(left) || !Number.isFinite(right) || right - left < 200) throw new Error('Insufficient horizontal space for the linear route');
  const spacing = (right - left) / (stationCount - 1);
  const stations = Array.from({ length: stationCount }, (_, index) => ({ x: left + index * spacing, y: config.baselineY }));
  return { stations, lineStart: { x: left, y: config.baselineY }, lineEnd: { x: right, y: config.baselineY }, spacing };
}
