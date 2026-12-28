import { describe, expect, it } from 'vitest';
import { calculateLinearLayout, defaultLinearConfig, wrapLabel, type TextMeasurer } from '../../src/layout/linear.js';
import { calculateLinearGeometry } from '../../src/geometry/linear.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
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

function layoutStationX(layout: ReturnType<typeof calculateLinearLayout>, index: number): number {
  return layout.stations[index]!.x;
}

describe('linear geometry and layout', () => {
  it('spaces stations evenly and keeps labels above the baseline', () => {
    const geometry = calculateLinearGeometry(3, { width: 1000, paddingX: 100, baselineY: 200 });
    expect(geometry.stations.map((point) => point.x)).toEqual([100, 500, 900]);
    const layout = calculateLinearLayout(line, measure);
    expect(layout.labels[0]!.position.y).toBeLessThan(layout.baseline.y);
    expect(layout.labels.every((label) => label.rotation === 0)).toBe(true);
    expect(layout.width).toBe(1200);
    expect(layout.labels[1]!.lines).toEqual(['Beta', 'Béta']);
  });

  it('keeps the footer below content and all vertical bounds inside the artboard', () => {
    const layout = calculateLinearLayout(line, measure);
    expect(layout.footer.bounds.top).toBeGreaterThan(layout.contentBounds.bottom);
    expect(layout.contentBounds.top).toBeGreaterThanOrEqual(0);
    expect(layout.contentBounds.bottom).toBeLessThan(layout.footer.bounds.top);
    expect(layout.footer.bounds.bottom).toBeLessThanOrEqual(layout.height);
  });

  it('applies presentation offsets once and gives explicit rotation precedence', () => {
    const presented: ResolvedLine = {
      ...line,
      stations: [...line.stations, { id: 'c', labels: ['Gamma'], connections: [], icons: [], overrides: {} }],
      presentation: { labelMode: 'vertical', labelTilt: 20, labelRotation: 30, labelXOffset: 7, labelYOffset: 11 },
    };
    const layout = calculateLinearLayout(presented, measure, resolveLayoutConfig(presented.presentation));
    const label = layout.labels[1]!;
    expect(label.position.x).toBe(layout.stations[1]!.x + defaultLinearConfig.labelXOffset + 7);
    expect(label.position.y).toBe(layout.baseline.y - defaultLinearConfig.stationRadius - defaultLinearConfig.labelClearance + 11);
    expect(label.rotation).toBe(30);
  });

  it('keeps a single-row candidate when automatic wrapping cannot split it', () => {
    expect(wrapLabel('Central', 1000, 2, measure, defaultLinearConfig)).toEqual(['Central']);
  });

  it('uses simple horizontal defaults only for an empty presentation', () => {
    const simple = calculateLinearLayout(line, measure, resolveLayoutConfig({}));
    expect(simple.labels.every((label) => label.rotation === 0)).toBe(true);
    expect(simple.labels.every((label) => label.position.x >= layoutStationX(simple, 0))).toBe(true);
    expect(simple.height).toBeLessThan(300);
    expect(simple.subtitle).toBeUndefined();
    expect(simple.footerVisible).toBe(false);

    const legacyLine: ResolvedLine = { ...line, presentation: { labelMode: 'angled' } };
    const legacy = calculateLinearLayout(legacyLine, measure, resolveLayoutConfig(legacyLine.presentation));
    expect(legacy.labels[0]!.rotation).toBe(defaultLinearConfig.labelRotation);
    expect(legacy.labels[0]!.position.x).toBe(legacy.stations[0]!.x + defaultLinearConfig.labelXOffset);
    expect(legacy.footerVisible).not.toBe(false);
  });

  it('is deterministic', () => {
    expect(calculateLinearLayout(line, measure)).toEqual(calculateLinearLayout(line, measure));
    expect(defaultLinearConfig.width).toBe(1500);
  });
});
