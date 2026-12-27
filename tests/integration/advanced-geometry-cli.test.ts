import { afterEach, describe, expect, it } from 'vitest';
import { execFile } from 'node:child_process';
import { cp, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const projectRoot = path.resolve(__dirname, '../..');
const execute = promisify(execFile);
const temporaryRoots: string[] = [];

afterEach(async () => {
  await Promise.all(temporaryRoots.splice(0).map((root) => rm(root, { recursive: true, force: true })));
});

describe('advanced geometry JSON and CLI', () => {
  it('loads explicit lanes, merges, and station positions and generates a deterministic SVG', async () => {
    const root = await mkdtemp(path.join(tmpdir(), 'linear-advanced-cli-'));
    temporaryRoots.push(root);
    const directory = path.join(root, 'data/lines/test');
    await mkdir(directory, { recursive: true });
    await mkdir(path.join(root, 'assets/icons'), { recursive: true });
    await cp(path.join(projectRoot, 'assets/fonts'), path.join(root, 'assets/fonts'), { recursive: true });
    await writeFile(path.join(directory, 'stations.json'), JSON.stringify({
      system: 'Test', region: 'Test', network: {},
      stations: Object.fromEntries(['a', 'b', 'upper', 'join', 'f', 'lower', 'g'].map((id) => [id, { label: id.toUpperCase() }])),
    }), 'utf8');
    await writeFile(path.join(directory, 'route.json'), JSON.stringify({
      id: 'advanced', line_name: 'Advanced route', color: '#112233', stations: ['a', 'b', 'join', 'f'],
      presentation: { width: 1200, minHeight: 700, baselineY: 350, labelMode: 'horizontal' },
    }), 'utf8');
    await writeFile(path.join(directory, 'geometry.json'), JSON.stringify({
      line: 'advanced',
      stationPositions: [
        { station: 'join', column: 3, lane: 0 },
        { station: 'f', column: 4, lane: 0 },
        { station: 'g', column: 4, lane: 2 },
      ],
      paths: [
        { id: 'trunk', color: '#2563EB', stations: ['a', 'b', 'join', 'f'], lanes: [0, 0, 0, 0] },
        {
          id: 'branch', color: '#DC2626', stations: ['a', 'b', 'upper', 'join', 'g'],
          lanes: [0, 0, -2, 0, 2],
          splits: [{ at: 'b', lane: -2, angle: 45 }],
          merges: [{ at: 'join', lane: 0, angle: 45 }],
        },
      ],
    }), 'utf8');

    const output = path.join(root, 'generated');
    const cli = path.join(projectRoot, 'src/cli/index.ts');
    const tsx = path.join(projectRoot, 'node_modules/tsx/dist/cli.mjs');
    const first = await execute(process.execPath, [tsx, cli, 'generate', '--root', root, '--out', output]);
    expect(first.stdout).toContain('Generated 1 SVG file(s)');
    const svgPath = path.join(output, 'Test', 'Advanced route.svg');
    const svg = await readFile(svgPath, 'utf8');
    expect(svg).toContain('viewBox="0 0 1200');
    expect(svg).toContain('stroke="#2563EB"');
    expect(svg).toContain('stroke="#DC2626"');
    expect(svg).toContain('<title>trunk-a-&gt;b</title>');
    expect(svg).not.toContain('<text');

    const secondOutput = path.join(root, 'generated-second');
    await execute(process.execPath, [tsx, cli, 'generate', '--root', root, '--out', secondOutput]);
    expect(await readFile(path.join(secondOutput, 'Test', 'Advanced route.svg'), 'utf8')).toBe(svg);
  });
});
