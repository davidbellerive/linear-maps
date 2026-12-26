import { readFile, readdir } from 'node:fs/promises';
import path from 'node:path';

export interface IconAsset {
  readonly key: string;
  readonly source: string;
  readonly contentType: 'image/svg+xml' | 'image/png' | 'image/jpeg';
  readonly data: Buffer;
}

const extensions = ['.svg', '.png', '.jpg', '.jpeg'] as const;
type Extension = typeof extensions[number];

/** Load one asset per key, preferring SVG over PNG and JPEG fallbacks. */
export async function loadIconAssets(rootDir: string): Promise<ReadonlyMap<string, IconAsset>> {
  const directory = path.join(rootDir, 'assets', 'icons');
  let entries;
  try {
    entries = await readdir(directory, { withFileTypes: true });
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return new Map();
    throw error;
  }
  const candidates = new Map<string, { extension: Extension; file: string }[]>();
  for (const entry of entries.filter((entry) => entry.isFile()).sort((a, b) => a.name.localeCompare(b.name))) {
    const extension = path.extname(entry.name).toLowerCase() as Extension;
    if (!extensions.includes(extension)) continue;
    const key = path.basename(entry.name, extension);
    const choices = candidates.get(key) ?? [];
    choices.push({ extension, file: path.join(directory, entry.name) });
    candidates.set(key, choices);
  }
  const assets = new Map<string, IconAsset>();
  for (const [key, choices] of [...candidates.entries()].sort(([a], [b]) => a.localeCompare(b))) {
    choices.sort((a, b) => extensions.indexOf(a.extension) - extensions.indexOf(b.extension));
    const selected = choices[0]!;
    const data = await readFile(selected.file);
    assets.set(key, {
      key,
      source: path.basename(selected.file),
      contentType: selected.extension === '.svg' ? 'image/svg+xml' : selected.extension === '.png' ? 'image/png' : 'image/jpeg',
      data,
    });
  }
  return assets;
}

export function missingIconKeys(
  icons: readonly { key: string }[],
  assets: ReadonlyMap<string, IconAsset>,
): string[] {
  return [...new Set(icons.map((icon) => icon.key).filter((key) => !assets.has(key)))];
}
