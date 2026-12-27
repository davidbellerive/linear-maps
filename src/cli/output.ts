import { createHash } from 'node:crypto';
import { constants } from 'node:fs';
import {
  access, lstat, mkdir, mkdtemp, readFile, realpath, rename, rm, rmdir, stat, writeFile,
} from 'node:fs/promises';
import path from 'node:path';

const MANIFEST_NAME = '.linear-maps-manifest.json';
const LOCK_NAME = '.linear-maps-lock';
const TEMP_PREFIX = '.linear-maps-tmp-';

interface Manifest {
  readonly version: 1;
  readonly files: readonly string[];
  readonly hashes: Readonly<Record<string, string>>;
}

export interface GeneratedFile {
  readonly relativePath: string;
  readonly content: string;
}

export interface OutputWriteResult {
  readonly directory: string;
  readonly written: readonly string[];
  readonly removed: readonly string[];
  readonly retained: readonly string[];
}

const digest = (content: string | Buffer): string => createHash('sha256').update(content).digest('hex');

function isWithin(parent: string, candidate: string): boolean {
  const relative = path.relative(parent, candidate);
  return relative === '' || (!relative.startsWith(`..${path.sep}`) && relative !== '..' && !path.isAbsolute(relative));
}

function overlaps(a: string, b: string): boolean {
  return isWithin(a, b) || isWithin(b, a);
}

async function exists(target: string): Promise<boolean> {
  try { await access(target, constants.F_OK); return true; } catch { return false; }
}

async function canonicalPath(target: string): Promise<string> {
  let ancestor = target;
  const suffix: string[] = [];
  while (!(await exists(ancestor))) {
    const parent = path.dirname(ancestor);
    if (parent === ancestor) throw new Error(`Cannot resolve path '${target}'`);
    suffix.unshift(path.basename(ancestor));
    ancestor = parent;
  }
  return path.join(await realpath(ancestor), ...suffix);
}

async function assertNotLink(target: string): Promise<void> {
  if (await exists(target) && (await lstat(target)).isSymbolicLink()) {
    throw new Error(`Refusing symbolic-link output path '${target}'. Choose a real directory.`);
  }
}

export async function resolveOutputDirectory(rootDir: string, requestedDirectory?: string): Promise<string> {
  const root = await canonicalPath(path.resolve(rootDir));
  const requested = path.resolve(requestedDirectory ?? path.join(root, 'dist', 'svg'));
  await assertNotLink(requested);
  const directory = await canonicalPath(requested);
  if (isWithin(directory, root)) {
    throw new Error(`Refusing output directory '${directory}': it contains the project root '${root}'. Choose another directory.`);
  }
  const protectedPaths = [
    '.git', 'node_modules', 'data', 'assets', 'rfc-maps', 'src', 'tests', 'scripts', 'docs',
    'package.json', 'package-lock.json', 'tsconfig.json', 'README.md', 'AGENTS.md',
  ].map((entry) => path.join(root, entry));
  for (const protectedPath of protectedPaths) {
    if (overlaps(directory, protectedPath)) {
      throw new Error(`Refusing output directory '${directory}': it overlaps protected project path '${protectedPath}'.`);
    }
  }
  if (directory === path.parse(directory).root) throw new Error(`Refusing filesystem root '${directory}' as output.`);
  if (await exists(directory) && !(await stat(directory)).isDirectory()) {
    throw new Error(`Output path '${directory}' exists but is not a directory.`);
  }
  return directory;
}

function invalidManifest(manifestPath: string, detail = ''): Error {
  return new Error(`Invalid output manifest '${manifestPath}'${detail ? `: ${detail}` : ''}. No files were changed.`);
}

function parseManifest(value: unknown, manifestPath: string): Manifest {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw invalidManifest(manifestPath);
  const candidate = value as Record<string, unknown>;
  if (candidate.version !== 1 || !Array.isArray(candidate.files)) throw invalidManifest(manifestPath);
  if (!candidate.hashes || typeof candidate.hashes !== 'object' || Array.isArray(candidate.hashes)) throw invalidManifest(manifestPath);
  const hashValues = candidate.hashes as Record<string, unknown>;
  const files: string[] = [];
  const hashes: Record<string, string> = {};
  for (const entry of candidate.files) {
    if (typeof entry !== 'string') throw invalidManifest(manifestPath, `unsafe entry '${String(entry)}'`);
    if (!entry.endsWith('.svg') || entry === MANIFEST_NAME) throw invalidManifest(manifestPath, `unsafe entry '${entry}'`);
    const normalized = entry.replaceAll('\\', '/');
    if (path.posix.isAbsolute(normalized) || normalized.split('/').includes('..') || normalized.includes('\0')) {
      throw invalidManifest(manifestPath, `unsafe entry '${entry}'`);
    }
    const entryHash = hashValues[entry] ?? hashValues[normalized];
    if (typeof entryHash !== 'string' || !/^[a-f0-9]{64}$/.test(entryHash)) {
      throw invalidManifest(manifestPath, `missing hash for '${entry}'`);
    }
    files.push(normalized);
    hashes[normalized] = entryHash;
  }
  if (new Set(files).size !== files.length) throw invalidManifest(manifestPath, 'duplicate entries');
  return { version: 1, files, hashes };
}

async function readManifest(directory: string): Promise<Manifest> {
  const manifestPath = path.join(directory, MANIFEST_NAME);
  let source: string;
  try { source = await readFile(manifestPath, 'utf8'); }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return { version: 1, files: [], hashes: {} };
    throw error;
  }
  let value: unknown;
  try { value = JSON.parse(source); }
  catch (error) {
    throw new Error(`Invalid JSON in output manifest '${manifestPath}': ${error instanceof Error ? error.message : String(error)}. Repair or move the manifest before regenerating.`);
  }
  return parseManifest(value, manifestPath);
}

function nativePath(relativePath: string): string {
  return relativePath.split('/').join(path.sep);
}

function destinationFor(directory: string, relativePath: string): string {
  const destination = path.resolve(directory, nativePath(relativePath));
  if (!isWithin(directory, destination) || destination === directory) throw new Error(`Unsafe generated output path '${relativePath}'.`);
  return destination;
}

async function assertSafeParents(directory: string, destination: string): Promise<void> {
  let current = path.dirname(destination);
  while (current !== directory && isWithin(directory, current)) {
    if (await exists(current)) {
      const info = await lstat(current);
      if (info.isSymbolicLink() || !info.isDirectory()) {
        throw new Error(`Refusing generated path '${destination}': parent '${current}' is a symbolic link or not a directory.`);
      }
    }
    current = path.dirname(current);
  }
}

async function removeEmptyParents(directory: string, start: string): Promise<void> {
  let current = start;
  while (current !== directory && isWithin(directory, current)) {
    try { await rmdir(current); } catch { return; }
    current = path.dirname(current);
  }
}

interface LockOwner { readonly pid?: number; readonly token?: string }

async function acquireLock(directory: string): Promise<() => Promise<void>> {
  await mkdir(directory, { recursive: true });
  const lockPath = path.join(directory, LOCK_NAME);
  const ownerPath = path.join(lockPath, 'owner.json');
  try { await mkdir(lockPath); }
  catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
    let owner: LockOwner = {};
    try { owner = JSON.parse(await readFile(ownerPath, 'utf8')) as LockOwner; } catch { /* creator has not written it yet */ }
    let active = false;
    if (owner.pid) {
      try { process.kill(owner.pid, 0); active = true; }
      catch (error) { active = (error as NodeJS.ErrnoException).code === 'EPERM'; }
    }
    if (active || !owner.pid) {
      throw new Error(`Output directory '${directory}' is locked by another generation${owner.pid ? ` (PID ${owner.pid})` : ''}. Wait for it to finish.`);
    }
    // Reclaim only a lock whose recorded process no longer exists.
    await rm(lockPath, { recursive: true, force: true });
    await mkdir(lockPath);
  }
  const token = `${process.pid}:${Date.now()}:${Math.random()}`;
  await writeFile(ownerPath, JSON.stringify({ pid: process.pid, token }), { flag: 'wx' });
  return async () => {
    try {
      const owner = JSON.parse(await readFile(ownerPath, 'utf8')) as LockOwner;
      if (owner.token === token) await rm(lockPath, { recursive: true, force: true });
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
  };
}

async function atomicWrite(file: string, content: string): Promise<void> {
  const temporary = `${file}.tmp-${process.pid}-${Math.random().toString(16).slice(2)}`;
  await writeFile(temporary, content, { flag: 'wx' });
  await rename(temporary, file);
}

/** Replace only unchanged files tracked by the previous manifest. */
export async function writeGeneratedOutput(
  directory: string,
  files: readonly GeneratedFile[],
  options: { readonly prune?: boolean } = {},
): Promise<OutputWriteResult> {
  const previous = await readManifest(directory);
  const previousFiles = new Set(previous.files);
  const currentFiles = new Map(files.map((file) => [file.relativePath.replaceAll('\\', '/'), file]));
  if (currentFiles.size !== files.length) throw new Error('Duplicate generated output paths were requested.');
  const retained = options.prune === false ? previous.files.filter((file) => !currentFiles.has(file)) : [];
  const nextFiles = [...new Set([...retained, ...currentFiles.keys()])].sort();
  const destinations = new Map(nextFiles.map((relative) => [relative, destinationFor(directory, relative)]));
  for (const relative of previous.files) {
    await assertSafeParents(directory, destinationFor(directory, relative));
  }
  for (const destination of destinations.values()) await assertSafeParents(directory, destination);

  const releaseLock = await acquireLock(directory);
  let temporaryDirectory: string | undefined;
  let backupDirectory: string | undefined;
  const moved: string[] = [];
  const backedUp: string[] = [];
  const removed: string[] = [];
  try {
    const lockedPrevious = await readManifest(directory);
    if (lockedPrevious.files.join('\n') !== previous.files.join('\n')) throw new Error('The output manifest changed during generation. Please retry.');
    temporaryDirectory = await mkdtemp(path.join(directory, TEMP_PREFIX));
    backupDirectory = path.join(temporaryDirectory, 'backup');
    const stagedDirectory = path.join(temporaryDirectory, 'staged');
    await mkdir(backupDirectory, { recursive: true });
    await mkdir(stagedDirectory, { recursive: true });

    // Validate every conflict before changing any existing file.
    for (const [relative, file] of currentFiles) {
      const destination = destinations.get(relative)!;
      if (!(await exists(destination))) continue;
      const info = await lstat(destination);
      if (!info.isFile() || info.isSymbolicLink()) throw new Error(`Refusing non-file generated path '${destination}'.`);
      const existing = await readFile(destination);
      const tracked = previousFiles.has(relative) && previous.hashes[relative] === digest(existing);
      const identicalLegacy = !previousFiles.has(relative) && existing.equals(Buffer.from(file.content, 'utf8'));
      if (!tracked && !identicalLegacy) {
        const reason = previousFiles.has(relative) ? 'it was modified after the previous generation' : 'it is not tracked by Linear Maps';
        throw new Error(`Refusing to overwrite '${destination}' because ${reason}. Move it aside or choose another output directory; no generated files were changed.`);
      }
    }
    for (const relative of previous.files) {
      if (nextFiles.includes(relative)) continue;
      const destination = destinations.get(relative) ?? destinationFor(directory, relative);
      if (!(await exists(destination))) continue;
      if (previous.hashes[relative] !== digest(await readFile(destination))) {
        throw new Error(`Refusing to remove modified generated file '${destination}'. Restore it or move it aside before pruning.`);
      }
    }

    for (const [relative, file] of currentFiles) {
      const destination = destinations.get(relative)!;
      const staged = path.join(stagedDirectory, nativePath(relative));
      await mkdir(path.dirname(staged), { recursive: true });
      await writeFile(staged, file.content, 'utf8');
      if (await exists(destination)) {
        const backup = path.join(backupDirectory, nativePath(relative));
        await mkdir(path.dirname(backup), { recursive: true });
        await rename(destination, backup);
        backedUp.push(relative);
      }
      await mkdir(path.dirname(destination), { recursive: true });
      await rename(staged, destination);
      moved.push(relative);
    }

    // Prune through the same backup area so rollback can restore every file.
    for (const relative of previous.files) {
      if (nextFiles.includes(relative)) continue;
      const destination = destinationFor(directory, relative);
      if (await exists(destination)) {
        if (!(await lstat(destination)).isFile()) throw new Error(`Refusing to remove non-file generated path '${destination}'.`);
        const backup = path.join(backupDirectory, nativePath(relative));
        await mkdir(path.dirname(backup), { recursive: true });
        await rename(destination, backup);
        backedUp.push(relative);
        removed.push(relative);
      }
      await removeEmptyParents(directory, path.dirname(destination));
    }

    const hashes: Record<string, string> = {};
    for (const relative of nextFiles) {
      hashes[relative] = currentFiles.has(relative) ? digest(currentFiles.get(relative)!.content) : previous.hashes[relative]!;
    }
    await atomicWrite(path.join(directory, MANIFEST_NAME), `${JSON.stringify({ version: 1, files: nextFiles, hashes }, null, 2)}\n`);
    return { directory, written: [...currentFiles.keys()], removed, retained };
  } catch (error) {
    for (const relative of moved.reverse()) await rm(destinations.get(relative)!, { force: true }).catch(() => undefined);
    for (const relative of backedUp.reverse()) {
      const backup = path.join(backupDirectory!, nativePath(relative));
      const destination = destinationFor(directory, relative);
      if (await exists(backup)) {
        await mkdir(path.dirname(destination), { recursive: true });
        await rename(backup, destination);
      }
    }
    throw error;
  } finally {
    if (temporaryDirectory) await rm(temporaryDirectory, { recursive: true, force: true }).catch(() => undefined);
    await releaseLock();
  }
}
