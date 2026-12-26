#!/usr/bin/env node
import path from 'node:path';
import { mkdir, readdir, rm, writeFile } from 'node:fs/promises';
import { loadNetwork } from '../data/load.js';
import { calculateLinearLayout } from '../layout/linear.js';
import { resolveLayoutConfig } from '../config/resolve.js';
import { FontLibrary } from '../renderers/svg/fonts.js';
import { renderSvg } from '../renderers/svg/svg.js';
import { loadIconAssets, missingIconKeys } from '../assets/icons.js';
import { safeFileName } from '../core/svg.js';

interface CliOptions {
  command: 'validate' | 'generate' | 'preview' | 'visual';
  rootDir: string;
  region?: string;
  system?: string;
  line?: string;
  outDir?: string;
}

function parseArgs(argv: string[]): CliOptions {
  const [command, ...rest] = argv;
  if (!command || !['validate', 'generate', 'preview', 'visual'].includes(command)) {
    throw new Error('Usage: linear-maps <validate|generate|preview|visual> [--region NAME] [--system NAME] [--line ID] [--out DIR]');
  }
  const options: CliOptions = { command: command as CliOptions['command'], rootDir: process.cwd() };
  for (let index = 0; index < rest.length; index += 2) {
    const key = rest[index];
    const value = rest[index + 1];
    if (!value || !['--region', '--system', '--line', '--out', '--root'].includes(key ?? '')) {
      throw new Error(`Invalid argument: ${key ?? ''} ${value ?? ''}`);
    }
    if (key === '--region') options.region = value;
    else if (key === '--system') options.system = value;
    else if (key === '--line') options.line = value;
    else if (key === '--out') options.outDir = value;
    else if (key === '--root') options.rootDir = path.resolve(value);
  }
  return options;
}

export async function main(argv = process.argv.slice(2)): Promise<void> {
  const options = parseArgs(argv);
  const network = await loadNetwork(options);
  if (options.command === 'validate') {
    console.log(`Validated ${network.lines.length} line(s) across ${network.registries.size} system(s).`);
    return;
  }
  const fonts = new FontLibrary(path.join(options.rootDir, 'assets', 'fonts'));
  const icons = await loadIconAssets(options.rootDir);
  const availableIcons = new Set(icons.keys());
  for (const line of network.lines) {
    for (const station of line.registryStations ?? line.stations) {
      for (const key of missingIconKeys(station.icons, icons)) {
        console.warn(`Warning: missing icon asset '${key}' for station '${station.id}'; skipping`);
      }
    }
  }
  const outDir = path.resolve(options.outDir ?? path.join(options.rootDir, 'dist', 'svg'));
  const productionDir = path.join(options.rootDir, 'rfc-maps');
  if (outDir === productionDir || outDir.startsWith(`${productionDir}${path.sep}`) || outDir === options.rootDir) {
    throw new Error(`Refusing to write generated SVGs to protected directory '${outDir}'`);
  }
  await rm(outDir, { recursive: true, force: true });
  await mkdir(outDir, { recursive: true });
  const outputFiles: string[] = [];
  for (const line of network.lines) {
    const layout = calculateLinearLayout(
      line,
      fonts,
      resolveLayoutConfig(line.presentation),
      { availableIcons },
    );
    const svg = renderSvg(layout, fonts, {
      title: `${line.system} — ${line.name}`,
      lineColor: line.color,
      icons,
    });
    const relativeSystem = safeFileName(line.system);
    const filename = `${safeFileName(line.name)}${line.years ? ` ${safeFileName(line.years)}` : ''}.svg`;
    const destination = path.join(outDir, relativeSystem, filename);
    await mkdir(path.dirname(destination), { recursive: true });
    await writeFile(destination, svg, 'utf8');
    outputFiles.push(destination);
    console.log(`${line.system} / ${line.name}: ${layout.width}x${layout.height} -> ${destination}`);
  }
  console.log(`Generated ${outputFiles.length} SVG file(s) without Illustrator.`);
  if (!options.region && !options.system && !options.line) {
    const remaining = await readdir(outDir, { recursive: true });
    const svgCount = remaining.filter((entry) => entry.toString().endsWith('.svg')).length;
    if (svgCount !== outputFiles.length) throw new Error(`Output count mismatch: expected ${outputFiles.length}, found ${svgCount}`);
  }
}

if (import.meta.url === `file://${process.argv[1]}`) {
  main().catch((error) => {
    console.error(error instanceof Error ? error.message : String(error));
    process.exitCode = 1;
  });
}
