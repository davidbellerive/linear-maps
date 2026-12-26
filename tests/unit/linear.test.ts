import { describe, expect, it } from 'vitest';
import { calculateLinearLayout, defaultLinearConfig, type TextMeasurer } from '../../src/layout/linear.js';
import { calculateLinearGeometry } from '../../src/geometry/linear.js';
import type { ResolvedLine } from '../../src/data/types.js';

const measure: TextMeasurer = {
  measure(text, fontSize) {
    return { width: text.length * fontSize / 2, height: fontSize, ascent: fontSize * 0.8, descent: fontSize * 0.2, left: 0 };
  },
};

const line: ResolvedLine = {
  id: 'test-line', system: 'Test', region: 'Test', name: 'Test line', years: '', color: '#112233',
  stations: [
    { id: 'a', labels: ['Alpha'], connections: [], icons: [], overrides: {} },
    { id: 'b', labels: ['Beta', 'Béta'], connections: [], icons: [], overrides: {} },
  ],
  presentation: {}, network: {}, sourceFile: 'test.json', registryFile: 'stations.json',
};

describe('linear geometry and layout', () => {
  it('spaces stations evenly and keeps labels above the baseline', () => {
    const geometry = calculateLinearGeometry(3, { width: 1000, paddingX: 100, baselineY: 200 });
    expect(geometry.stations.map((point) => point.x)).toEqual([100, 500, 900]);
    const layout = calculateLinearLayout(line, measure);
    expect(layout.labels[0]!.position.y).toBeLessThan(layout.baseline.y);
    expect(layout.labels[1]!.lines).toEqual(['Beta', 'Béta']);
  });

  it('keeps the footer below content and all vertical bounds inside the artboard', () => {
    const layout = calculateLinearLayout(line, measure);
    expect(layout.footer.bounds.top).toBeGreaterThan(layout.contentBounds.bottom);
    expect(layout.contentBounds.top).toBeGreaterThanOrEqual(0);
    expect(layout.contentBounds.bottom).toBeLessThan(layout.footer.bounds.top);
    expect(layout.footer.bounds.bottom).toBeLessThanOrEqual(layout.height);
  });

  it('is deterministic', () => {
    expect(calculateLinearLayout(line, measure)).toEqual(calculateLinearLayout(line, measure));
    expect(defaultLinearConfig.width).toBe(1500);
  });
});
