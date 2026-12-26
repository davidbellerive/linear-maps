import { afterEach, describe, expect, it } from 'vitest';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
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
const fonts = new FontLibrary(path.join(projectRoot, 'assets/fonts'));
const execute = promisify(execFile);

afterEach(async () => {
  await Promise.all(temporaryRoots.splice(0).map((root) => rm(root, { recursive: true, force: true })));
});

async function fixture(withGeometry = true): Promise<string> {
  const root = await mkdtemp(path.join(tmpdir(), 'linear-maps-branching-'));
  temporaryRoots.push(root);
  const directory = path.join(root, 'data/lines/test');
  await mkdir(directory, { recursive: true });
  await mkdir(path.join(root, 'assets/icons'), { recursive: true });
  await import('node:fs/promises').then(({ cp }) => cp(path.join(projectRoot, 'assets/fonts'), path.join(root, 'assets/fonts'), { recursive: true }));
  await writeFile(path.join(directory, 'stations.json'), JSON.stringify({
    system: 'Test', region: 'Test', network: {},
    stations: {
      a: { label: 'Alpha~Alpha bis', icons: ['bus', 'missing'] },
      b: { label: 'Beta' }, c: { label: 'Gamma' }, d: { label: 'Delta' },
      e: { label: 'Epsilon' }, f: { label: 'Zeta' },
      g: { label: 'Eta~Upper', icons: ['airport'] }, h: { label: 'Theta' },
      i: { label: 'Iota~Lower' }, j: { label: 'Kappa' },
    },
  }), 'utf8');
  await writeFile(path.join(directory, 'route.json'), JSON.stringify({
    id: 'route', line_name: 'Branching route', color: '#112233',
    stations: ['a', 'b', 'c', 'd', 'e', 'f'],
    presentation: { labelMode: 'horizontal', minHeight: 700 },
  }), 'utf8');
  if (withGeometry) {
    await writeFile(path.join(directory, 'geometry.json'), JSON.stringify({
      line: 'route',
      layout: { baseAngle: 45, laneOffset: 1.2, laneXJoinLength: 1, centerTrunk: true },
      paths: [
        { id: 'A', color: '#2B6CB0', stations: ['a', 'b', 'c', 'd', 'e', 'f'] },
        { id: 'B', color: '#E53E3E', stations: ['a', 'b', 'c', 'd', 'g', 'h'], splits: [{ at: 'd', direction: 'up', angle: 30 }] },
        { id: 'C', color: '#38A169', stations: ['a', 'b', 'c', 'd', 'i', 'j'], splits: [{ at: 'd', direction: 'down', angle: 60 }] },
      ],
    }), 'utf8');
  }
  await writeFile(path.join(root, 'assets/icons/bus.svg'), '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>', 'utf8');
  await writeFile(path.join(root, 'assets/icons/airport.png'), Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64'));
  return root;
}

describe('branching geometry', () => {
  it('loads shared trunks, angled up/down splits, and branch station metadata', async () => {
    const root = await fixture();
    const network = await loadNetwork({ rootDir: root });
    const line = network.lines[0]!;
    expect(line.geometry?.paths).toHaveLength(3);
    const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation), {
      availableIcons: new Set(['bus', 'airport']),
    });
    expect(layout.routePaths?.some((route) => route.shared)).toBe(true);
    expect(layout.routePaths?.some((route) => route.id === 'B' && route.points.some((point) => point.y < layout.baseline.y))).toBe(true);
    expect(layout.routePaths?.some((route) => route.id === 'C' && route.points.some((point) => point.y > layout.baseline.y))).toBe(true);
    const branchB = layout.routePaths?.find((route) => route.id === 'B');
    const branchC = layout.routePaths?.find((route) => route.id === 'C');
    expect(branchB?.points[0]?.y).toBeCloseTo(layout.baseline.y, 2);
    expect(branchB?.points[1]?.y).toBeCloseTo(layout.baseline.y, 2);
    expect(branchB?.points[2]?.y).toBeLessThan(layout.baseline.y);
    expect(branchB?.points[3]?.y).toBe(branchB?.points[2]?.y);
    expect(branchC?.points[0]?.y).toBeCloseTo(layout.baseline.y, 2);
    expect(branchC?.points[1]?.y).toBeCloseTo(layout.baseline.y, 2);
    expect(branchC?.points[2]?.y).toBeGreaterThan(layout.baseline.y);
    expect(branchC?.points[3]?.y).toBe(branchC?.points[2]?.y);
    expect(layout.stationIds).toEqual(expect.arrayContaining(['a', 'g', 'h', 'i', 'j']));
    expect(layout.labels.find((label) => label.stationId === 'a')?.lines).toEqual(['Alpha', 'Alpha bis']);
    expect(layout.labels.find((label) => label.stationId === 'g')?.lines).toEqual(['Eta', 'Upper']);
    expect(layout.contentBounds.top).toBeGreaterThanOrEqual(0);
    expect(layout.contentBounds.bottom).toBeLessThan(layout.footer.bounds.top);
    const svg = renderSvg(layout, fonts, { title: line.name, lineColor: line.color, icons: await loadIconAssets(root) });
    expect(svg).toContain('stroke="#2B6CB0"');
    expect(svg).toContain('stroke="#E53E3E"');
    expect(svg).toContain('stroke="#38A169"');
    expect(svg).not.toContain('missing');
    await writeFile(path.join('/tmp', 'linear-branching-review.svg'), svg, 'utf8');
  });

  it('preserves the linear layout when geometry is absent', async () => {
    const root = await fixture(false);
    const network = await loadNetwork({ rootDir: root });
    const line = network.lines[0]!;
    const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation));
    expect(layout.routePaths).toBeUndefined();
    expect(layout.stations.every((station) => station.y === layout.baseline.y)).toBe(true);
  });
});

describe('inline station syntax and icon behavior', () => {
  it('parses pipe-delimited labels and icons, warns for missing assets, and uses SVG before PNG', async () => {
    const root = await fixture();
    const directory = path.join(root, 'data/lines/test');
    await writeFile(path.join(directory, 'inline.json'), JSON.stringify({
      id: 'inline', line_name: 'Inline route', color: '#112233',
      stations: 'Alpha~Alpha bis{bus:1.5,airport:1,missing}|Beta|Gamma|Delta',
    }), 'utf8');
    await writeFile(path.join(root, 'assets/icons/bus.png'), 'not-the-selected-asset', 'utf8');
    const network = await loadNetwork({ rootDir: root });
    const line = network.lines.find((candidate) => candidate.id === 'inline')!;
    expect(line.stations[0]?.labels).toEqual(['Alpha', 'Alpha bis']);
    expect(line.stations[0]?.icons.map((icon) => [icon.key, icon.scale])).toEqual([['bus', 1.5], ['airport', 1], ['missing', 1]]);
    const icons = await loadIconAssets(root);
    expect(icons.get('bus')?.contentType).toBe('image/svg+xml');
    const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation), {
      availableIcons: new Set(icons.keys()),
    });
    const svg = renderSvg(layout, fonts, { title: line.name, lineColor: line.color, icons });
    expect(svg.match(/<image\b/g)).toHaveLength(2);
    expect(svg).not.toContain('not-the-selected-asset');
    const output = path.join(root, 'generated');
    const { stderr, stdout } = await execute(process.execPath, [
      path.join(projectRoot, 'node_modules/tsx/dist/cli.mjs'),
      path.join(projectRoot, 'src/cli/index.ts'),
      'generate', '--root', root, '--line', 'inline', '--out', output,
    ]);
    expect(stderr).toContain("missing icon asset 'missing'");
    expect(stderr).toContain('skipping');
    expect(stdout).toContain('Generated 1 SVG file(s)');
    const generated = await import('node:fs/promises').then(({ readFile }) => readFile(path.join(output, 'Test', 'Inline route.svg'), 'utf8'));
    expect(generated.match(/<image\b/g)).toHaveLength(2);
  });
});
