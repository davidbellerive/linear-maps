import { describe, expect, it } from 'vitest';
import { inspectVisualLayout } from '../../src/validation/visual.js';
import type { LabelLayout, LinearLayout } from '../../src/layout/types.js';

const label: LabelLayout = {
  stationId: 'central', lines: ['Central'], fontSize: 17, lineHeight: 20,
  position: { x: 200, y: 300 }, rotation: 0, scaleX: 0.9, scaleY: 0.75,
  bounds: { left: 180, top: 280, right: 220, bottom: 300 },
  localBounds: { left: -20, top: -20, right: 20, bottom: 0 }, side: 'above',
};

function layout(overrides: Partial<LinearLayout> = {}): LinearLayout {
  return {
    width: 800, height: 500, baseline: { x: 100, y: 300 }, lineStart: { x: 100, y: 300 }, lineEnd: { x: 700, y: 300 },
    stations: [{ x: 200, y: 300 }, { x: 600, y: 300 }], stationIds: ['central', 'east'],
    labels: [label], markers: [], title: undefined, subtitle: undefined,
    footer: { text: '', position: { x: 0, y: 0 }, fontSize: 1, bold: false, color: '#000', scaleX: 1, scaleY: 1, bounds: { left: 0, top: 0, right: 0, bottom: 0 } },
    contentBounds: { left: 0, top: 0, right: 800, bottom: 500 }, lineStroke: 8, stationRadius: 10, stationStroke: 3,
    routePaths: [{ id: 'main', color: '#000', points: [{ x: 100, y: 300 }, { x: 700, y: 300 }], shared: false }],
    ...overrides,
  };
}

describe('visual geometry inspection', () => {
  it('detects a route crossing a station label with a useful remedy', () => {
    const result = inspectVisualLayout(layout());
    expect(result).toEqual(expect.arrayContaining([expect.objectContaining({ kind: 'label-route', element: 'label:central', conflict: 'route:main' })]));
    expect(result.find((issue) => issue.kind === 'label-route')?.remedy).toContain('yOffset');
  });

  it('detects label-marker collisions', () => {
    const result = inspectVisualLayout(layout({
      markers: [{ stationId: 'central', kind: 'connection', id: 'other', center: { x: 200, y: 290 }, size: 18, scale: 1, width: 18 }],
    }));
    expect(result.some((issue) => issue.kind === 'label-marker')).toBe(true);
  });

  it('detects marker-route collisions without reporting normal station connections', () => {
    const result = inspectVisualLayout(layout({
      labels: [], markers: [{ stationId: 'central', kind: 'connection', id: 'other', center: { x: 200, y: 300 }, size: 18, scale: 1, width: 18 }],
    }));
    expect(result.some((issue) => issue.kind === 'marker-route')).toBe(true);
    expect(result.some((issue) => issue.kind === 'marker-station')).toBe(false);
  });

  it('does not report ordinary labels above their own station as collisions', () => {
    const result = inspectVisualLayout(layout({
      labels: [{ ...label, position: { x: 200, y: 275 }, bounds: { left: 180, top: 255, right: 220, bottom: 275 }, localBounds: { left: -20, top: -20, right: 20, bottom: 0 } }],
      routePaths: [],
    }));
    expect(result.some((issue) => issue.kind === 'label-station')).toBe(false);
  });

  it('detects canvas overflow', () => {
    const result = inspectVisualLayout(layout({ labels: [{ ...label, position: { x: 0, y: 100 }, bounds: { left: -20, top: 80, right: 20, bottom: 100 }, localBounds: { left: -20, top: -20, right: 20, bottom: 0 } }] }));
    expect(result.some((issue) => issue.kind === 'canvas-overflow')).toBe(true);
  });
});
