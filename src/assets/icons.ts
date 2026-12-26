import { readFile, readdir } from 'node:fs/promises';
import path from 'node:path';

export interface IconAsset {
  readonly key: string;
  readonly source: string;
  readonly contentType: 'image/svg+xml' | 'image/png' | 'image/jpeg';
  readonly data: Buffer;
}

const extensions = ['.svg', '.png', '.jpg', '.jpeg'] as const;

export async function loadIconAssets(rootDir: string): Promise<ReadonlyMap<string, IconAsset>> {
  const directory = path.join(rootDir, 'assets', 'icons');
  let entries;
  try {
    entries = await readdir(directory, { withFileTypes: true });
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return new Map();
    throw error;
  }
  const assets = new Map<string, IconAsset>();
  for (const entry of entries.filter((entry) => entry.isFile()).sort((a, b) => a.name.localeCompare(b.name))) {
    const extension = path.extname(entry.name).toLowerCase() as typeof extensions[number];
    if (!extensions.includes(extension)) continue;
    const key = path.basename(entry.name, extension);
    if (assets.has(key)) throw new Error(`Multiple icon assets use the key '${key}'`);
    const data = await readFile(path.join(directory, entry.name));
    assets.set(key, {
      key,
      source: entry.name,
      contentType: extension === '.svg' ? 'image/svg+xml' : extension === '.png' ? 'image/png' : 'image/jpeg',
      data,
    });
  }
  return assets;
}
