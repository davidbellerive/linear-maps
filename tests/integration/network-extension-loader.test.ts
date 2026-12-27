import { afterEach, describe, expect, it } from 'vitest';
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { loadNetwork } from '../../src/data/load.js';
import { loadNetworkExtensions } from '../../src/network/extensions.js';

const roots: string[] = [];
afterEach(async () => { await Promise.all(roots.splice(0).map((root) => rm(root, { recursive: true, force: true }))); });

async function fixture(withExtension: boolean): Promise<string> {
  const root = await mkdtemp(path.join(tmpdir(), 'linear-maps-network-extension-'));
  roots.push(root);
  const directory = path.join(root, 'data/lines/test');
  await mkdir(directory, { recursive: true });
  await writeFile(path.join(directory, 'stations.json'), JSON.stringify({
    system: 'Test', region: 'Test', network: {}, stations: { a: { label: 'Alpha' }, b: { label: 'Beta' } },
  }));
  await writeFile(path.join(directory, 'route.json'), JSON.stringify({
    id: 'route', line_name: 'Route', color: '#112233', stations: ['a', 'b'],
    ...(withExtension ? { networkExtension: 'shared' } : {}),
    presentation: { width: 1400, labelRotation: -45 },
  }));
  await mkdir(path.join(root, 'network'), { recursive: true });
  await writeFile(path.join(root, 'network/extensions.json'), JSON.stringify({
    version: 1,
    extensions: {
      shared: {
        id: 'shared',
        presentation: { width: 900, labelRotation: 0 },
        interchanges: { a: ['line-1', 'line-3'] },
      },
    },
  }));
  return root;
}

describe('line-primary network extension loading', () => {
  it('loads a line unchanged when it has no extension reference', async () => {
    const network = await loadNetwork({ rootDir: await fixture(false) });
    const line = network.lines[0]!;
    expect(line.networkExtension).toBeUndefined();
    expect(line.presentation).toEqual({ width: 1400, labelRotation: -45 });
    expect(line.stations[0]?.connections).toEqual([]);
  });

  it('retains the explicit extension reference for the separate extension step', async () => {
    const root = await fixture(true);
    const network = await loadNetwork({ rootDir: root });
    const line = network.lines[0]!;
    expect(line.networkExtension).toBe('shared');
    expect(line.presentation.width).toBe(1400);
    expect(line.stations[0]?.connections).toEqual([]);

    const extensions = await loadNetworkExtensions(root);
    expect(extensions?.extensions.shared?.id).toBe('shared');
    expect(extensions?.extensions.shared?.presentation?.width).toBe(900);
  });
});
