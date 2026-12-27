import { describe, expect, it } from 'vitest';
import type { ResolvedLine, ResolvedStation } from '../../src/data/types.js';
import type { Geometry } from '../../src/validation/schemas.js';
import { calculateLinearLayout } from '../../src/layout/linear.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
import type { TextMeasurer } from '../../src/layout/types.js';

const measure: TextMeasurer = {
  measure(text, fontSize) {
    return { width: text.length * fontSize / 2, height: fontSize, ascent: fontSize * 0.8, descent: fontSize * 0.2, left: 0 };
  },
};

function station(id: string): ResolvedStation {
  return { id, labels: [id], connections: [], icons: [], overrides: {} };
}

function lineWith(geometry: Geometry): ResolvedLine {
  const ids = [...new Set(geometry.paths.flatMap((path) => path.stations))];
  return {
    id: 'advanced', system: 'Test', region: 'Test', name: 'Advanced geometry', years: '', color: '#112233',
    stations: ids.map(station), registryStations: ids.map(station), geometry,
    presentation: { labelMode: 'horizontal', width: 1800, minHeight: 900, baselineY: 450 },
    network: {}, sourceFile: 'route.json', registryFile: 'stations.json',
  };
}

function layout(geometry: Geometry) {
  const line = lineWith(geometry);
  return calculateLinearLayout(line, measure, resolveLayoutConfig(line.presentation));
}

describe('advanced branching geometry', () => {
  it('supports multiple splits, lane changes, and an explicit rejoin', () => {
    const result = layout({
      line: 'advanced',
      layout: { laneOffset: 2, baseAngle: 45 },
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'c', 'd', 'join', 'f'], lanes: [0, 0, 0, 0, 0, 0] },
        {
          id: 'branch', color: '#DC2626',
          stations: ['a', 'b', 'upper', 'middle', 'join', 'f'],
          lanes: [0, 0, -2, -1, 0, 0],
          splits: [{ at: 'b', lane: -2, angle: 45 }, { at: 'upper', lane: -1, angle: 45 }],
          merges: [{ at: 'join', lane: 0, angle: 45 }],
        },
      ],
    });
    const branch = result.routePaths?.find((route) => route.id === 'branch');
    expect(branch).toBeDefined();
    expect(branch!.points.some((point) => point.y < result.baseline.y)).toBe(true);
    expect(branch!.points.at(-1)!.y).toBeCloseTo(result.baseline.y, 2);
    expect(result.stationIds).toEqual(expect.arrayContaining(['upper', 'middle', 'join']));
  });

  it('supports explicit lanes and a shared rejoin station', () => {
    const result = layout({
      line: 'advanced',
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'c', 'd', 'join', 'f'], lanes: [0, 0, 0, 0, 0, 0] },
        { id: 'branch', color: '#059669', stations: ['a', 'b', 'c', 'lower', 'join', 'g'], lanes: [0, 0, 0, 2, 0, 2], splits: [{ at: 'c', lane: 2 }], merges: [{ at: 'join', lane: 0 }] },
      ],
    });
    const joinIndex = result.stationIds!.indexOf('join');
    expect(joinIndex).toBeGreaterThanOrEqual(0);
    expect(result.stations[joinIndex]!.y).toBeCloseTo(result.baseline.y, 2);
    const branch = result.routePaths?.find((route) => route.id === 'branch');
    expect(branch!.points.some((point) => point.y > result.baseline.y)).toBe(true);
  });

  it('aligns a shared rejoin station at different path indices', () => {
    const result = layout({
      line: 'advanced',
      stationPositions: [
        { station: 'join', column: 4, lane: 0 },
        { station: 'f', column: 5, lane: 0 },
        { station: 'g', column: 5, lane: 2 },
      ],
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'c', 'join', 'f'], lanes: [0, 0, 0, 0, 0] },
        { id: 'branch', color: '#059669', stations: ['a', 'b', 'c', 'lower', 'join', 'g'], lanes: [0, 0, 0, 2, 0, 2], splits: [{ at: 'c', lane: 2 }], merges: [{ at: 'join', lane: 0 }] },
      ],
    });
    const joinIndex = result.stationIds!.indexOf('join');
    expect(joinIndex).toBeGreaterThanOrEqual(0);
    expect(result.stations[joinIndex]!.x).toBeCloseTo(95 + 4 * ((1800 - 190) / 5), 2);
    expect(result.stations[joinIndex]!.y).toBeCloseTo(result.baseline.y, 2);
  });

  it('renders a connector for an explicit lane change without a split declaration', () => {
    const result = layout({
      line: 'advanced',
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'c'], lanes: [0, 0, 0] },
        { id: 'branch', color: '#DC2626', stations: ['a', 'branch-stop', 'c'], lanes: [0, -1, 0], merges: [{ at: 'c', lane: 0 }] },
      ],
    });
    const branch = result.routePaths?.find((route) => route.id === 'branch');
    expect(branch!.points.length).toBeGreaterThan(3);
    expect(branch!.points.some((point) => point.y < result.baseline.y)).toBe(true);
    expect(branch!.points.at(-1)!.y).toBeCloseTo(result.baseline.y, 2);
  });

  it('arrives at a merge station diagonally instead of flattening before the junction', () => {
    const result = layout({
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['upper-start', 'join', 'east'], lanes: [-2, 0, 0], merges: [{ at: 'join', lane: 0, angle: 45 }] },
        { id: 'branch', color: '#DC2626', stations: ['lower-start', 'join', 'east'], lanes: [2, 0, 0], merges: [{ at: 'join', lane: 0, angle: 45 }] },
      ],
    });
    const joinIndex = result.stationIds!.indexOf('join');
    const join = result.stations[joinIndex]!;
    const branch = result.routePaths?.find((route) => route.id === 'branch')!;
    const joinPointIndex = branch.points.findIndex((point) => point.x === join.x && point.y === join.y);
    expect(joinPointIndex).toBeGreaterThan(0);
    const previous = branch.points[joinPointIndex - 1]!;
    expect(previous.x).toBeLessThan(join.x);
    const lowerStart = result.stations[result.stationIds!.indexOf('lower-start')]!;
    expect(previous.y).toBe(lowerStart.y);
    expect(Math.abs(join.x - previous.x)).toBeCloseTo(Math.abs(join.y - previous.y), 2);
  });

  it('retains automatic split lanes when another path uses explicit lanes', () => {
    const result = layout({
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'c'], lanes: [0, 0, 0] },
        { id: 'automatic', color: '#DC2626', stations: ['a', 'b', 'automatic-end'], splits: [{ at: 'b', direction: 'up' }] },
      ],
    });
    const branch = result.routePaths?.find((route) => route.id === 'automatic');
    expect(branch!.points.some((point) => point.y < result.baseline.y)).toBe(true);
  });

  it('rejects distinct stations at the same coordinates', () => {
    expect(() => layout({
      stationPositions: [{ station: 'other', column: 1, lane: 0 }],
      paths: [
        { id: 'a', color: '#2563EB', stations: ['a', 'join'], lanes: [0, 0] },
        { id: 'b', color: '#DC2626', stations: ['a', 'other'], lanes: [0, 0] },
      ],
    })).toThrow('overlap');
  });

  it('rejects conflicting coordinates for a shared station', () => {
    expect(() => layout({
      paths: [
        { id: 'a', color: '#2563EB', stations: ['a', 'join'], lanes: [0, 0] },
        { id: 'b', color: '#DC2626', stations: ['a', 'join'], lanes: [0, 1] },
      ],
    })).toThrow('conflicting lanes');
  });
});
