import { afterEach, describe, expect, it } from 'vitest';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { loadNetwork } from '../../src/data/load.js';
import { calculateLinearLayout } from '../../src/layout/linear.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
import { FontLibrary } from '../../src/renderers/svg/fonts.js';
import { renderSvg } from '../../src/renderers/svg/svg.js';
import { loadIconAssets } from '../../src/assets/icons.js';

const projectRoot = path.resolve(__dirname, '../..');
const temporaryRoots: string[] = [];

afterEach(async () => {
  await Promise.all(temporaryRoots.splice(0).map((root) => rm(root, { recursive: true, force: true })));
});

async function createFeatureFixture(): Promise<string> {
  const root = await mkdtemp(path.join(tmpdir(), 'linear-maps-features-'));
  temporaryRoots.push(root);
  const systemDirectory = path.join(root, 'data/lines/test');
  const iconDirectory = path.join(root, 'assets/icons');
  await mkdir(systemDirectory, { recursive: true });
  await mkdir(iconDirectory, { recursive: true });

  await writeFile(path.join(systemDirectory, 'stations.json'), JSON.stringify({
    system: 'Test', region: 'Test',
    network: {
      'test-line': { label: 'Test Line', color: '#112233' },
      other: { label: 'Other Line', short_label: '2', color: '#445566' },
      long: { label: 'Long Line', color: '#778899' },
    },
    stations: {
      a: {
        label: 'Alpha~Alpha bis', label2: 'Third row',
        connections: ['test-line', 'other', 'long', 'other'],
        icons: ['bus', { key: 'airport', scale: 1.5 }, { key: 'ferry', scale: 0.1 }, { key: 'transfer', scale: 4 }, 'tram'],
      },
      b: { label: 'Beta' },
    },
  }), 'utf8');

  await writeFile(path.join(systemDirectory, 'route.json'), JSON.stringify({
    id: 'test-line', line_name: 'Test Line', years: '2026', color: '#112233', stations: ['a', 'b'],
  }), 'utf8');
  await writeFile(path.join(systemDirectory, 'override.json'), JSON.stringify({
    id: 'override', line_name: 'Override Line', color: '#112233', stations: ['a', 'b'],
    presentation: { labels: { a: { labels: ['Override', 'Second row'], rotation: 0, xOffset: 4, yOffset: 6 } } },
  }), 'utf8');

  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="blue"/></svg>';
  for (const key of ['bus', 'airport', 'transfer', 'tram']) await writeFile(path.join(iconDirectory, `${key}.svg`), svg, 'utf8');
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64');
  await writeFile(path.join(iconDirectory, 'ferry.png'), png);
  return root;
}

async function render(line: (Awaited<ReturnType<typeof loadNetwork>>)['lines'][number], root: string) {
  const fonts = new FontLibrary(path.join(projectRoot, 'assets/fonts'));
  const icons = await loadIconAssets(root);
  const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation));
  return { layout, svg: renderSvg(layout, fonts, { title: line.name, lineColor: line.color, icons }) };
}

describe('dataspec feature fixtures', () => {
  it('loads manual label rows, per-line overrides, connections, and scaled icons', async () => {
    const root = await createFeatureFixture();
    const network = await loadNetwork({ rootDir: root });
    const route = network.lines.find((line) => line.id === 'test-line')!;
    const override = network.lines.find((line) => line.id === 'override')!;

    expect(route.stations[0]!.labels).toEqual(['Alpha', 'Alpha bis', 'Third row']);
    expect(route.stations[0]!.connections).toEqual(['test-line', 'other', 'long']);
    expect(route.stations[0]!.icons.map((icon) => [icon.key, icon.scale])).toEqual([
      ['bus', 1], ['airport', 1.5], ['ferry', 0.1], ['transfer', 4], ['tram', 1],
    ]);
    expect(override.stations[0]!.overrides.labels).toEqual(['Override', 'Second row']);
  });

  it('renders multi-row labels and their per-line overrides', async () => {
    const root = await createFeatureFixture();
    const network = await loadNetwork({ rootDir: root });
    const route = network.lines.find((line) => line.id === 'test-line')!;
    const override = network.lines.find((line) => line.id === 'override')!;
    const routeResult = await render(route, root);
    const overrideResult = await render(override, root);

    expect(routeResult.layout.labels[0]!.lines).toEqual(['Alpha', 'Alpha bis', 'Third row']);
    expect(overrideResult.layout.labels[0]!.lines).toEqual(['Override', 'Second row']);
    expect(overrideResult.layout.labels[0]!.rotation).toBe(0);
    expect(routeResult.svg).toContain('<title>Alpha bis</title>');
    expect(routeResult.svg).toContain('<title>Third row</title>');
    expect(overrideResult.svg).toContain('<title>Override</title>');
    expect(overrideResult.svg).not.toContain('<title>Alpha bis</title>');
  });

  it('stacks connection markers and wraps scaled icons into centered rows', async () => {
    const root = await createFeatureFixture();
    const network = await loadNetwork({ rootDir: root });
    const route = network.lines.find((line) => line.id === 'test-line')!;
    const { layout, svg } = await render(route, root);
    const station = layout.stations[0]!;
    const markers = layout.markers.filter((marker) => marker.stationId === 'a');
    const connections = markers.filter((marker) => marker.kind === 'connection');
    const icons = markers.filter((marker) => marker.kind === 'icon');

    expect(connections.map((marker) => marker.id)).toEqual(['other', 'long']);
    expect(connections.every((marker) => marker.center.y > station.y)).toBe(true);
    expect(icons.map((marker) => marker.id)).toEqual(['bus', 'airport', 'ferry', 'transfer', 'tram']);
    expect(icons.map((marker) => marker.size)).toEqual([18, 27, 9, 54, 18]);

    const firstRow = icons.slice(0, 3);
    const secondRow = icons.slice(3);
    const rowTop = (marker: (typeof icons)[number]) => marker.center.y - marker.size / 2;
    expect(rowTop(firstRow[0]!)).toBe(rowTop(firstRow[1]!));
    expect(rowTop(firstRow[1]!)).toBe(rowTop(firstRow[2]!));
    expect(rowTop(secondRow[0]!)).toBe(rowTop(secondRow[1]!));
    expect(rowTop(secondRow[0]!)).toBeGreaterThan(rowTop(firstRow[0]!));
    for (const row of [firstRow, secondRow]) {
      const left = row[0]!.center.x - row[0]!.size / 2;
      const right = row[row.length - 1]!.center.x + row[row.length - 1]!.size / 2;
      expect((left + right) / 2).toBeCloseTo(station.x, 2);
    }

    expect(svg.match(/<image\b/g)).toHaveLength(5);
    expect(svg).toContain('data:image/svg+xml;base64,');
    expect(svg).toContain('data:image/png;base64,');
    expect(svg).toContain('<title>2</title>');
    expect(svg).toContain('<title>Long Line</title>');
    expect(svg).not.toContain('<text');
  });
});
