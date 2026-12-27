import { describe, expect, it } from 'vitest';
import { parseInlineStation } from '../../src/data/load.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
import { defaultLinearConfig, layoutStationMarkers, makeHeader, wrapLabel } from '../../src/layout/linear.js';
import type { ResolvedLine, ResolvedStation } from '../../src/data/types.js';
import type { TextMeasurer } from '../../src/layout/types.js';

const measure: TextMeasurer = {
  measure(text, fontSize) {
    return { width: text.length * fontSize / 2, height: fontSize, ascent: fontSize * 0.8, descent: fontSize * 0.2, left: 0 };
  },
};

const station: ResolvedStation = {
  id: 'a',
  labels: ['Alpha'],
  connections: [],
  icons: [
    { key: 'bus', scale: 1 },
    { key: 'airport', scale: 1.5 },
    { key: 'ferry', scale: 0.1 },
    { key: 'transfer', scale: 4 },
    { key: 'tram', scale: 1 },
  ],
  overrides: {},
};
const line: ResolvedLine = {
  id: 'test', system: 'Test', region: 'Test', name: 'Test', years: '', color: '#112233',
  stations: [station], presentation: {}, network: {}, sourceFile: 'test.json', registryFile: 'stations.json',
};

describe('label and icon behavior', () => {
  it('parses inline bilingual labels and per-icon scales', () => {
    expect(parseInlineStation('MegaHub~Mega Hub{via:1.4,bus,airport:1}')).toMatchObject({
      id: 'MegaHub', labels: ['MegaHub', 'Mega Hub'],
      icons: [{ key: 'via', scale: 1.4 }, { key: 'bus', scale: 1 }, { key: 'airport', scale: 1 }],
      hasIconList: true,
    });
  });

  it('wraps only when automatic wrapping is enabled and preserves explicit rows', () => {
    const config = defaultLinearConfig;
    expect(wrapLabel('Central Station', 100, 2, measure, config)).toEqual(['Central', 'Station']);
    expect(wrapLabel('Central~Station', 10, 2, measure, config)).toEqual(['Central', 'Station']);
  });

  it('applies base scale, clamps per-icon scale, and centers configurable rows', () => {
    const config = resolveLayoutConfig({
      iconSizeRatio: 1, iconBaseScale: 1.2, iconMinScale: 0.5, iconMaxScale: 3,
      maxIconsPerRow: 3, iconXGap: 0.25, iconYGap: 0.5, iconYOffset: 0.5,
    });
    const label = {
      stationId: 'a', lines: ['Alpha'], fontSize: 17, lineHeight: 20,
      position: { x: 100, y: 200 }, rotation: 0, scaleX: 0.9, scaleY: 0.75,
      bounds: { left: 90, top: 180, right: 110, bottom: 190 }, side: 'above' as const,
    };
    const markers = layoutStationMarkers(station, { x: 100, y: 228 }, label, line, config);
    const icons = markers.filter((marker) => marker.kind === 'icon');
    expect(icons.map((marker) => marker.size)).toEqual([24, 36, 12, 72, 24]);
    expect(icons.slice(0, 3).map((marker) => marker.center.y - marker.size / 2)).toEqual([
      icons[0]!.center.y - icons[0]!.size / 2,
      icons[0]!.center.y - icons[0]!.size / 2,
      icons[0]!.center.y - icons[0]!.size / 2,
    ]);
    expect(icons[3]!.center.y).toBeGreaterThan(icons[0]!.center.y);
    for (const row of [icons.slice(0, 3), icons.slice(3)]) {
      const left = row[0]!.center.x - row[0]!.size / 2;
      const right = row[row.length - 1]!.center.x + row[row.length - 1]!.size / 2;
      expect((left + right) / 2).toBeCloseTo(100, 2);
    }
  });

  it('expands all supported title and subtitle template tokens', () => {
    const templated = {
      ...line,
      years: '2026',
      presentation: {
        titleTemplate: '{id} {name} {years_paren}',
        subtitleTemplate: '{system} {region} {name} {id} {years}',
      },
    };
    const header = makeHeader(templated, measure, defaultLinearConfig);
    expect(header.title?.text).toBe('test Test  (2026)');
    expect(header.subtitle?.text).toBe('Test Test Test test 2026');
  });

  it('validates icon scale bounds in the presentation schema', async () => {
    const { linePresentationSchema } = await import('../../src/validation/schemas.js');
    expect(linePresentationSchema.safeParse({ iconMinScale: 4, iconMaxScale: 2 }).success).toBe(false);
  });
});
