import { describe, expect, it } from 'vitest';
import type { ResolvedLine } from '../../src/data/types.js';
import { calculateLinearLayout } from '../../src/layout/linear.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
import type { TextMeasurer } from '../../src/layout/types.js';
import { inspectVisualLayout } from '../../src/validation/visual.js';

const measure: TextMeasurer = {
  measure(text, fontSize) {
    return { width: text.length * fontSize / 2, height: fontSize, ascent: fontSize * 0.8, descent: fontSize * 0.2, left: 0 };
  },
};

function lineWith(paths: ResolvedLine['geometry'] extends infer T ? T extends { paths: infer P } ? P : never : never): ResolvedLine {
  const stations = [...new Set(paths.flatMap((path) => path.stations))].map((id) => ({ id, labels: [id], connections: [], icons: [], overrides: {} }));
  return {
    id: 'continuity', system: 'Test', region: 'Test', name: 'Continuity', years: '', color: '#112233',
    stations, registryStations: stations,
    presentation: { width: 1800, minHeight: 900, baselineY: 450, labelMode: 'horizontal' },
    network: {}, sourceFile: 'route.json', registryFile: 'stations.json',
    geometry: { line: 'continuity', layout: { trunkStyle: 'stacked', baseAngle: 45 }, paths },
  };
}

function layout(paths: Parameters<typeof lineWith>[0]) {
  const line = lineWith(paths);
  return calculateLinearLayout(line, measure, resolveLayoutConfig(line.presentation));
}

describe('route continuity', () => {
  it('keeps stacked routes connected through shared and branch-only sections', () => {
    const result = layout([
      { id: 'red', color: '#D30F1D', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
      { id: 'gold', color: '#8F7200', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
      { id: 'blue', color: '#2563EB', stations: ['west', 'central', 'north'], lanes: [0, 0, -2], splits: [{ at: 'central', lane: -2, angle: 45 }] },
    ]);
    for (const id of ['red', 'gold', 'blue']) {
      expect(result.routePaths?.filter((route) => route.id === id)).toHaveLength(1);
    }
    const red = result.routePaths!.find((route) => route.id === 'red')!;
    const gold = result.routePaths!.find((route) => route.id === 'gold')!;
    const centralIndex = result.stationIds!.indexOf('central');
    const central = result.stations[centralIndex]!;
    for (const route of [red, gold]) {
      expect(route.points[0]).toEqual(result.stations[result.stationIds!.indexOf('west')]);
      expect(route.points.at(-1)).toEqual(result.stations[result.stationIds!.indexOf('east')]);
    }
    expect(red.points.length).toBeGreaterThan(2);
    // The offset routes carry transition geometry; the amount route does not.
    expect(gold.points.length).toBe(red.points.length - 2);
    expect(red.points[1]!.y).not.toBe(gold.points[1]!.y);
    expect(inspectVisualLayout(result).some((issue) => issue.kind === 'route-continuity')).toBe(false);
  });

  it('keeps a stable offset across intermediate shared stations and tapers only at section boundaries', () => {
    const result = layout([
      { id: 'red', color: '#D30F1D', stations: ['west', 'junction', 'central', 'east'], lanes: [0, 0, 0, 0] },
      { id: 'gold', color: '#8F7200', stations: ['west', 'junction', 'central', 'east'], lanes: [0, 0, 0, 0] },
    ]);
    const red = result.routePaths!.find((route) => route.id === 'red')!;
    const gold = result.routePaths!.find((route) => route.id === 'gold')!;
    const west = result.stations[result.stationIds!.indexOf('west')]!;
    const east = result.stations[result.stationIds!.indexOf('east')]!;
    // Shared-section endpoints stay at their stations.
    expect(red.points[0]).toEqual(west);
    expect(red.points.at(-1)).toEqual(east);
    expect(gold.points[0]).toEqual(west);
    expect(gold.points.at(-1)).toEqual(east);
    // Interior points keep the same vertical offset from their counterpart.
    // Section boundaries taper to the shared stations, so the endpoint deltas
    // are zero while every interior point stays exactly one offset apart.
    expect(red.points.length).toBe(gold.points.length);
    const deltas = red.points.map((point, index) => point.y - gold.points[index]!.y);
    expect(deltas[0]).toBe(0);
    expect(deltas[deltas.length - 1]).toBe(0);
    expect(deltas.slice(1, -1).every((delta) => Math.round(delta * 100) === -1000)).toBe(true);
    expect(inspectVisualLayout(result).some((issue) => issue.kind === 'route-continuity')).toBe(false);
  });

  it('anchors a branching route at its split station while continuing routes keep their offsets', () => {
    const result = layout([
      { id: 'red', color: '#D30F1D', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
      { id: 'gold', color: '#8F7200', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
      { id: 'blue', color: '#2563EB', stations: ['west', 'central', 'north'], lanes: [0, 0, -2], splits: [{ at: 'central', lane: -2, angle: 45 }] },
    ]);
    const red = result.routePaths!.find((route) => route.id === 'red')!;
    const gold = result.routePaths!.find((route) => route.id === 'gold')!;
    const blue = result.routePaths!.find((route) => route.id === 'blue')!;
    const central = result.stations[result.stationIds!.indexOf('central')]!;
    // The branching route passes through its declared split station.
    expect(blue.points).toContainEqual(central);
    // Continuing routes stay separated through Central instead of converging.
    const centralX = central.x;
    const redAtCentral = red.points.find((point) => point.x === centralX)!;
    const goldAtCentral = gold.points.find((point) => point.x === centralX)!;
    expect(redAtCentral.y).not.toBe(goldAtCentral.y);
    expect(inspectVisualLayout(result).some((issue) => issue.kind === 'route-continuity')).toBe(false);
  });

  it('reports a split colored route as a continuity defect', () => {
    const result = layout([
      { id: 'red', color: '#D30F1D', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
      { id: 'gold', color: '#8F7200', stations: ['west', 'central', 'east'], lanes: [0, 0, 0] },
    ]);
    const split = {
      ...result,
      routePaths: [
        { id: 'red', color: '#D30F1D', points: [{ x: 0, y: 0 }, { x: 1, y: 0 }] },
        { id: 'red', color: '#D30F1D', points: [{ x: 2, y: 0 }, { x: 3, y: 0 }] },
      ],
    };
    expect(inspectVisualLayout(split).some((issue) => issue.kind === 'route-continuity')).toBe(true);
  });
});
