import { afterEach, describe, expect, it } from 'vitest';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const projectRoot = path.resolve(__dirname, '../..');
const execute = promisify(execFile);
const cli = path.join(projectRoot, 'src/cli/index.ts');
const tsx = path.join(projectRoot, 'node_modules/tsx/dist/cli.mjs');
const roots: string[] = [];

async function run(args: readonly string[]) {
  return execute(process.execPath, [tsx, cli, ...args], { cwd: projectRoot });
}

async function temporaryRoot(): Promise<string> {
  const root = await mkdtemp(path.join(tmpdir(), 'linear-cli-onboarding-'));
  roots.push(root);
  return root;
}

async function readJson(file: string): Promise<any> {
  return JSON.parse(await readFile(file, 'utf8'));
}

async function writeJson(file: string, value: unknown): Promise<void> {
  await writeFile(file, `${JSON.stringify(value, null, 2)}\n`);
}

afterEach(async () => {
  await Promise.all(roots.splice(0).map((root) => rm(root, { recursive: true, force: true })));
});

describe('CLI onboarding', () => {
  it('provides global and command help and rejects unknown options actionably', async () => {
    const general = await run(['--help']);
    expect(general.stdout).toContain('init NAME');
    expect(general.stdout).toContain('diagnose');
    for (const command of ['init', 'generate', 'preview', 'validate', 'diagnose']) {
      const result = await run([command, '--help']);
      expect(result.stdout).toContain(command === 'init' ? 'linear-maps init NAME' : 'Usage:');
      if (command !== 'init') expect(result.stdout).toContain('--root');
    }
    await expect(run(['generate', '--unknown'])).rejects.toMatchObject({
      stderr: expect.stringContaining("Unrecognized option '--unknown'"),
    });
  });

  it('creates an independent project and completes the first-map editing walkthrough', async () => {
    const root = await temporaryRoot();
    const project = path.join(root, 'my-first-map');
    const output = path.join(root, 'output');
    const initialized = await run(['init', project]);
    expect(initialized.stdout).toContain('Created starter project');
    await expect(run(['init', project])).rejects.toMatchObject({ stderr: expect.stringContaining('will not overwrite') });

    const registryPath = path.join(project, 'data/lines/demo/stations.json');
    const linePath = path.join(project, 'data/lines/demo/line.json');
    const registry = await readJson(registryPath);
    const line = await readJson(linePath);
    expect(registry.stations.central.label).toBe('Central');
    expect(line.stations).toHaveLength(4);

    const generate = async () => {
      const result = await run(['generate', '--root', project, '--out', output]);
      expect(result.stdout).toContain('Generated 1 SVG file(s)');
      return readFile(path.join(output, 'Example Transit/Blue Line.svg'), 'utf8');
    };
    const initial = await generate();
    expect(initial).toContain('<title>Station central</title>');
    expect(initial).not.toContain('assets/fonts');
    const local = await execute(process.execPath, [tsx, cli, 'generate', '--root', '.'], { cwd: project });
    expect(local.stdout).toContain('Generated 1 SVG file(s)');
    expect(await readFile(path.join(project, 'dist/svg/Example Transit/Blue Line.svg'), 'utf8')).toContain('<title>Station central</title>');
    const nextSteps = await readFile(path.join(project, 'NEXT-STEPS.md'), 'utf8');
    expect(nextSteps).toContain('cd /path/to/my-first-map');

    registry.stations.central.label = 'Central Station~Gare centrale';
    registry.stations.airport.label = 'Airport';
    await writeJson(registryPath, registry);
    line.color = '#D30F1D';
    line.presentation.labelFontSize = 20;
    line.presentation.autoWrap = true;
    line.presentation.maxLabelLines = 2;
    line.stations.splice(3, 0, 'airport');
    await writeJson(linePath, line);
    const edited = await generate();
    expect(edited).toContain('<title>Central Station</title>');
    expect(edited).toContain('<title>Gare centrale</title>');
    expect(edited).toContain('<title>Station airport</title>');
    expect(edited).toContain('stroke="#D30F1D"');

    registry.network['green-line'] = { label: 'Green Line', short_label: 'G', color: '#059669' };
    registry.stations.airport.connections = ['green-line'];
    await writeJson(registryPath, registry);
    const interchange = await generate();
    expect(interchange).toContain('<title>G</title>');

    registry.stations.north = { label: 'North Terminal' };
    await writeJson(registryPath, registry);
    line.stations = ['central', 'museum', 'park', 'university'];
    line.presentation = {
      ...line.presentation,
      width: 1400,
      minHeight: 620,
      baselineY: 310,
      paddingX: 100,
      labelMode: 'horizontal',
    };
    await writeJson(linePath, line);
    await writeJson(path.join(project, 'data/lines/demo/geometry.json'), {
      line: 'blue-line',
      layout: { centerTrunk: true },
      stationPositions: [
        { station: 'central', column: 0, lane: 0 },
        { station: 'museum', column: 1, lane: 0 },
        { station: 'north', column: 2, lane: -2 },
        { station: 'park', column: 3, lane: 0 },
        { station: 'university', column: 4, lane: 0 },
      ],
      paths: [
        { id: 'main', color: '#2563EB', stations: ['central', 'museum', 'park', 'university'], lanes: [0, 0, 0, 0] },
        { id: 'branch', color: '#059669', stations: ['central', 'museum', 'north', 'park', 'university'], lanes: [0, 0, -2, 0, 0], splits: [{ at: 'museum', lane: -2, angle: 45 }], merges: [{ at: 'park', lane: 0, angle: 45 }] },
      ],
    });
    const branched = await generate();
    expect(branched).toContain('<title>Station north</title>');
    expect(branched).toContain('stroke="#059669"');
    expect(branched).toContain('stroke="#2563EB"');

    const unrelated = path.join(output, 'notes.txt');
    await writeFile(unrelated, 'keep me');
    await generate();
    expect(await readFile(unrelated, 'utf8')).toBe('keep me');
  });

  it('distinguishes configuration validation from render readiness', async () => {
    const temporary = await temporaryRoot();
    const root = path.join(temporary, 'project');
    await run(['init', root]);
    const registryPath = path.join(root, 'data/lines/demo/stations.json');
    const registry = await readJson(registryPath);
    registry.stations.central.label = '';
    await writeJson(registryPath, registry);
    await expect(run(['validate', '--root', root])).rejects.toMatchObject({ stderr: expect.stringContaining('stations.central.label') });
  });
});
