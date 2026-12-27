import { afterEach, describe, expect, it } from 'vitest';
import { mkdir, mkdtemp, readFile, readdir, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { resolveOutputDirectory, writeGeneratedOutput } from '../../src/cli/output.js';

const roots: string[] = [];
async function temporaryRoot(): Promise<string> {
  const root = await mkdtemp(path.join(tmpdir(), 'linear-output-test-'));
  roots.push(root);
  return root;
}
const file = (relativePath: string, content = `<svg>${relativePath}</svg>`) => ({ relativePath, content });
const exists = async (target: string): Promise<boolean> => {
  try { await readFile(target); return true; } catch { return false; }
};

afterEach(async () => {
  await Promise.all(roots.splice(0).map((root) => rm(root, { recursive: true, force: true })));
});

describe('safe generated output', () => {
  it('preserves unrelated files and prunes only unchanged generated SVGs', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await writeGeneratedOutput(out, [file('System/One.svg'), file('System/Two.svg')]);
    const note = path.join(out, 'notes.txt');
    await writeFile(note, 'keep me');
    await writeGeneratedOutput(out, [file('System/One.svg', '<svg>new</svg>')]);

    expect(await readFile(note, 'utf8')).toBe('keep me');
    expect(await readFile(path.join(out, 'System/One.svg'), 'utf8')).toBe('<svg>new</svg>');
    expect(await exists(path.join(out, 'System/Two.svg'))).toBe(false);
    expect(JSON.parse(await readFile(path.join(out, '.linear-maps-manifest.json'), 'utf8')).files).toEqual(['System/One.svg']);
    expect((await readdir(out)).filter((name) => name.startsWith('.linear-maps-tmp-'))).toEqual([]);
  });

  it('retains generated maps omitted by filtered generation', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await writeGeneratedOutput(out, [file('System/One.svg'), file('System/Two.svg')]);
    const result = await writeGeneratedOutput(out, [file('System/One.svg')], { prune: false });
    expect(result.retained).toEqual(['System/Two.svg']);
    expect(await readFile(path.join(out, 'System/Two.svg'), 'utf8')).toContain('Two.svg');
  });

  it('refuses to overwrite an untracked conflicting SVG without changing existing output', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await mkdir(path.join(out, 'System'), { recursive: true });
    const destination = path.join(out, 'System/One.svg');
    await writeFile(destination, 'user artwork');
    const note = path.join(out, 'keep.txt');
    await writeFile(note, 'safe');

    await expect(writeGeneratedOutput(out, [file('System/One.svg')])).rejects.toThrow(/not tracked by Linear Maps/);
    expect(await readFile(destination, 'utf8')).toBe('user artwork');
    expect(await readFile(note, 'utf8')).toBe('safe');
  });

  it('refuses to replace a generated SVG edited after generation', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await writeGeneratedOutput(out, [file('System/One.svg')]);
    const destination = path.join(out, 'System/One.svg');
    await writeFile(destination, 'custom edit');

    await expect(writeGeneratedOutput(out, [file('System/One.svg', '<svg>new</svg>')])).rejects.toThrow(/modified after the previous generation/);
    expect(await readFile(destination, 'utf8')).toBe('custom edit');
  });

  it('refuses to prune a generated SVG edited after generation', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await writeGeneratedOutput(out, [file('System/One.svg'), file('System/Two.svg')]);
    await writeFile(path.join(out, 'System/Two.svg'), 'custom edit');

    await expect(writeGeneratedOutput(out, [file('System/One.svg')])).rejects.toThrow(/Refusing to remove modified/);
    expect(await readFile(path.join(out, 'System/Two.svg'), 'utf8')).toBe('custom edit');
  });

  it('rejects malformed or unsafe manifests without deleting output', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await writeGeneratedOutput(out, [file('System/One.svg')]);
    const destination = path.join(out, 'System/One.svg');
    const original = await readFile(destination, 'utf8');
    await writeFile(path.join(out, '.linear-maps-manifest.json'), JSON.stringify({ version: 1, files: ['../outside.svg'], hashes: { '../outside.svg': '0'.repeat(64) } }));

    await expect(writeGeneratedOutput(out, [file('System/One.svg')])).rejects.toThrow(/unsafe entry/);
    expect(await readFile(destination, 'utf8')).toBe(original);
  });

  it('protects source, production, repository, and parent directories', async () => {
    const root = await temporaryRoot();
    await mkdir(path.join(root, 'data'), { recursive: true });
    await mkdir(path.join(root, 'rfc-maps'), { recursive: true });
    for (const target of [root, path.join(root, 'data'), path.join(root, 'rfc-maps/generated'), path.join(root, '..'), path.join(root, 'package.json')]) {
      await expect(resolveOutputDirectory(root, target)).rejects.toThrow(/Refusing/);
    }
    expect((await resolveOutputDirectory(root, path.join(root, 'dist/svg')))).toBe(path.join(root, 'dist/svg'));
  });

  it('rejects symlink destinations and generated parent directories', async () => {
    const root = await temporaryRoot();
    const actual = path.join(root, 'actual');
    await mkdir(actual);
    await symlink(actual, path.join(root, 'link'), 'dir');
    await expect(resolveOutputDirectory(root, path.join(root, 'link'))).rejects.toThrow(/symbolic-link/);

    await writeGeneratedOutput(path.join(root, 'out'), [file('System/One.svg')]);
    await rm(path.join(root, 'out/System/One.svg'));
    await rm(path.join(root, 'out/System'), { recursive: true });
    await mkdir(path.join(root, 'out/System'));
    await symlink(actual, path.join(root, 'out/System/link'), 'dir');
    await writeFile(path.join(actual, 'One.svg'), 'target');
    await expect(writeGeneratedOutput(path.join(root, 'out'), [file('System/link/One.svg')])).rejects.toThrow(/symbolic link/);
  });

  it('adopts an identical legacy SVG but does not delete unrelated SVGs', async () => {
    const root = await temporaryRoot();
    const out = path.join(root, 'out');
    await mkdir(path.join(out, 'System'), { recursive: true });
    await writeFile(path.join(out, 'System/One.svg'), '<svg>System/One.svg</svg>');
    await writeFile(path.join(out, 'System/Legacy.svg'), '<svg>user</svg>');
    await writeGeneratedOutput(out, [file('System/One.svg')]);
    expect(await readFile(path.join(out, 'System/Legacy.svg'), 'utf8')).toBe('<svg>user</svg>');
    expect(JSON.parse(await readFile(path.join(out, '.linear-maps-manifest.json'), 'utf8')).files).toEqual(['System/One.svg']);
  });
});
