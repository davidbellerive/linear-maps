import { afterEach, describe, expect, it } from 'vitest';
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';

const projectRoot = path.resolve(__dirname, '../..');
const execute = promisify(execFile);
const outputs: string[] = [];

afterEach(async () => {
  await Promise.all(outputs.splice(0).map((output) => rm(output, { recursive: true, force: true })));
});

async function generate(sample: string, networkExtensions = false): Promise<Record<string, string>> {
  const root = path.join(projectRoot, 'samples', sample);
  const output = await mkdtemp(path.join(tmpdir(), `linear-map-${sample}-`));
  outputs.push(output);
  const args = [
    path.join(projectRoot, 'node_modules/tsx/dist/cli.mjs'),
    path.join(projectRoot, 'src/cli/index.ts'),
    'generate', '--root', root, '--out', output,
    ...(networkExtensions ? ['--network-extensions'] : []),
  ];
  const { stdout } = await execute(process.execPath, args);
  expect(stdout).toContain('Generated');
  const names = sample === 'network-extension' ? ['Red Line', 'Gold Line'] : [sample === 'line-basic' ? 'Demo Line' : 'Branch Line'];
  const result: Record<string, string> = {};
  for (const name of names) {
    const file = path.join(output, 'Demo Transit', `${name} Example.svg`);
    result[name] = await readFile(file, 'utf8');
  }
  return result;
}

describe('runnable documentation samples', () => {
  it('renders the basic line without network context', async () => {
    const result = await generate('line-basic');
    const svg = result['Demo Line']!;
    expect(svg).toContain('viewBox="0 0 1400 360"');
    expect(svg.match(/<title>Station /g)).toHaveLength(4);
    expect(svg).not.toContain('<title>R</title>');
    expect(svg).not.toContain('<text');
  });

  it('renders line-owned advanced branches', async () => {
    const result = await generate('line-branching');
    const svg = result['Branch Line']!;
    expect(svg).toContain('viewBox="0 0 1600 800"');
    expect(svg).toContain('stroke="#2563EB"');
    expect(svg).toContain('stroke="#DC2626"');
    expect(svg).toContain('stroke="#000000"');
    expect(svg).toContain('<title>Station north</title>');
    expect(svg).toContain('<title>Station south</title>');
    expect(svg.match(/<title>Station /g)).toHaveLength(5);
  });

  it('applies shared network badges only with the explicit extension flag', async () => {
    const withExtensions = await generate('network-extension', true);
    expect(withExtensions['Red Line']).toContain('<title>G</title>');
    expect(withExtensions['Gold Line']).toContain('<title>R</title>');
    expect(withExtensions['Red Line']).toContain('viewBox="0 0 1600 650"');

    const withoutExtensions = await generate('network-extension');
    expect(withoutExtensions['Red Line']).not.toContain('<title>G</title>');
    expect(withoutExtensions['Gold Line']).not.toContain('<title>R</title>');
  });
});
