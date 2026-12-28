#!/usr/bin/env node
import path from 'node:path';
import { mkdir, writeFile } from 'node:fs/promises';
import { loadNetwork } from '../data/load.js';
import { calculateLinearLayout } from '../layout/linear.js';
import { resolveLayoutConfig } from '../config/resolve.js';
import { FontLibrary } from '../renderers/svg/fonts.js';
import { renderSvg } from '../renderers/svg/svg.js';
import { loadIconAssets, missingIconKeys } from '../assets/icons.js';
import { safeFileName } from '../core/svg.js';
import { applyNetworkExtension, loadNetworkExtensions } from '../network/extensions.js';
import { resolveOutputDirectory, writeGeneratedOutput, type GeneratedFile } from './output.js';
import { inspectProject, formatInspection } from '../validation/inspect.js';

interface CliOptions {
  command: 'validate' | 'generate' | 'preview' | 'diagnose';
  rootDir: string;
  region?: string;
  system?: string;
  line?: string;
  outDir?: string;
  networkExtensions?: boolean;
  clean?: boolean;
  init?: boolean;
}

interface CommandHelp {
  readonly usage: string;
  readonly description: string;
  readonly options: readonly string[];
}

const GENERAL_HELP = `Linear Maps: turn station JSON into standalone SVG transit diagrams.
No Adobe Illustrator, browser, server, or live SVG fonts are required.

Usage:
  linear-maps <command> [options]

Commands:
  init NAME       Create an independent starter map in NAME/
  generate        Render selected lines to SVG (default command)
  preview         Alias for generate
  validate        Check JSON and station references without rendering
  diagnose        Check configuration and render readiness, including fonts

Global options:
  -h, --help      Show this help, or help for one command
  -V, --version   Show the package version

Run 'linear-maps <command> --help' for command options and examples.
Project guides: getting-started.md, tutorial.md, configuration.md, advanced-geometry.md, and showcase.md in the Linear Maps repository docs/ directory.
`;

const COMMAND_HELP: Readonly<Record<CliOptions['command'], CommandHelp>> = {
  validate: {
    usage: 'linear-maps validate [--root DIR] [--system TEXT] [--region TEXT] [--line TEXT]',
    description: 'Validate JSON syntax, required fields, and station references. This does not check render assets.',
    options: [
      '--root DIR       Project containing data/lines (default: current directory)',
      '--system TEXT    Case-insensitive system name or substring',
      '--region TEXT    Case-insensitive region name or substring',
      '--line TEXT      Case-insensitive line ID, line name, or substring',
    ],
  },
  generate: {
    usage: 'linear-maps generate [--root DIR] [--out DIR] [--line TEXT] [--network-extensions] [--clean]',
    description: 'Render selected lines to standalone SVG files. Existing unrelated files are preserved.',
    options: [
      '--root DIR       Project containing data/lines and optionally assets (default: current directory)',
      '--out DIR        Output directory (default: ROOT/dist/svg)',
      '--system TEXT    Case-insensitive system name or substring',
      '--region TEXT    Case-insensitive region name or substring',
      '--line TEXT      Case-insensitive line ID, line name, or substring',
      '--network-extensions  Apply explicitly referenced network extensions',
      '--clean          Remove only unchanged generated SVGs omitted from this run',
      '                 Default: retain generated files omitted by filtered runs',
      '-h, --help       Show this help',
    ],
  },
  preview: {
    usage: 'linear-maps preview [generate options]',
    description: 'Alias for generate. See linear-maps generate --help.',
    options: [
      '--root DIR       Project containing data/lines (default: current directory)',
      '--out DIR        Output directory (default: ROOT/dist/svg)',
      '--system TEXT    Case-insensitive system name or substring',
      '--region TEXT    Case-insensitive region name or substring',
      '--line TEXT      Case-insensitive line ID, line name, or substring',
      '--network-extensions  Apply explicitly referenced network extensions',
      '--clean          Prune stale generated files safely',
      '-h, --help       Show this help',
    ],
  },
  diagnose: {
    usage: 'linear-maps diagnose [--root DIR] [--system TEXT] [--region TEXT] [--line TEXT]',
    description: 'Report configuration validation separately from font and icon render readiness.',
    options: [
      '--root DIR       Project containing data/lines (default: current directory)',
      '--system TEXT    Case-insensitive system name or substring',
      '--region TEXT    Case-insensitive region name or substring',
      '--line TEXT      Case-insensitive line ID, line name, or substring',
    ],
  },
};

const INIT_HELP = `linear-maps init NAME [options]

Create NAME/data/lines/demo with a valid station registry, one editable line,
and a NEXT-STEPS.md guide. Bundled renderer fonts are used by default; no font
files are copied into the new project.

Options:
  -h, --help       Show this help

Example:
  linear-maps init my-first-map
  linear-maps generate --root my-first-map

The command refuses to overwrite an existing project directory.`;

type ParseResult = { readonly options: CliOptions; readonly help?: never } | { readonly help: string; readonly options?: never; readonly exitCode?: number };

function valueFor(args: readonly string[], index: number, option: string): { value?: string; next: number; error?: string } {
  const value = args[index + 1];
  if (!value || value.startsWith('--')) return { next: index, error: `${option} requires a value. Example: ${option} "Central Line"` };
  return { value, next: index + 1 };
}

function parseArgs(argv: readonly string[]): ParseResult {
  if (argv.length === 0 || argv.includes('--version') || argv.includes('-V')) {
    if (argv.length === 0) return { help: GENERAL_HELP };
    return { help: '2.0.0', exitCode: 0 };
  }
  if (argv[0] === '--help' || argv[0] === '-h' || argv[0] === 'help') {
    const command = argv[1];
    if (!command) return { help: GENERAL_HELP };
    if (command === 'init') return { help: INIT_HELP };
    const help = COMMAND_HELP[command as CliOptions['command']];
    return help ? { help: `${help.description}\n\nUsage:\n  ${help.usage}\n\nOptions:\n${help.options.map((option) => `  ${option}`).join('\n')}` } : { help: `Unknown command '${command}'.\n\n${GENERAL_HELP}`, exitCode: 1 };
  }
  const [rawCommand, ...rest] = argv;
  const command = rawCommand ?? 'generate';
  if (command === 'init' && (rest[0] === '--help' || rest[0] === '-h')) return { help: INIT_HELP };
  if (command !== 'init' && (!COMMAND_HELP[command as CliOptions['command']] || command === 'visual')) {
    return { help: `Unknown command or option '${rawCommand}'.\n\n${GENERAL_HELP}`, exitCode: 1 };
  }
  if (command === 'init') {
    const name = rest[0];
    if (!name || name.startsWith('-')) return { help: `${INIT_HELP}\n\nError: provide a project directory name.`, exitCode: 1 };
    if (rest.length > 1) return { help: `Unexpected init argument '${rest[1]}'.\n\n${INIT_HELP}`, exitCode: 1 };
    return { options: { command: 'generate', rootDir: path.resolve(name), init: true } };
  }
  const options: CliOptions = { command: command as CliOptions['command'], rootDir: process.cwd() };
  for (let index = 0; index < rest.length; index += 1) {
    const key = rest[index]!;
    if (key === '--help' || key === '-h') {
      const help = COMMAND_HELP[options.command];
      return { help: `${help.description}\n\nUsage:\n  ${help.usage}\n\nOptions:\n${help.options.map((option) => `  ${option}`).join('\n')}` };
    }
    if (key === '--network-extensions') {
      if (options.command === 'validate' || options.command === 'diagnose') return { help: `${key} is only valid with generate or preview.`, exitCode: 1 };
      options.networkExtensions = true;
      continue;
    }
    if (key === '--clean') {
      if (options.command !== 'generate' && options.command !== 'preview') return { help: `${key} is only valid with generate or preview.`, exitCode: 1 };
      options.clean = true;
      continue;
    }
    if (!['--region', '--system', '--line', '--out', '--root'].includes(key)) {
      return { help: `Unrecognized option '${key}'. Run 'linear-maps ${options.command} --help' for supported options.`, exitCode: 1 };
    }
    if (key === '--out' && options.command !== 'generate' && options.command !== 'preview') return { help: `--out is only valid with generate or preview.`, exitCode: 1 };
    const parsed = valueFor(rest, index, key);
    if (parsed.error) return { help: `${parsed.error}\nRun 'linear-maps ${options.command} --help'.`, exitCode: 1 };
    index = parsed.next;
    const value = parsed.value!;
    if (key === '--region') options.region = value;
    else if (key === '--system') options.system = value;
    else if (key === '--line') options.line = value;
    else if (key === '--out') options.outDir = value;
    else if (key === '--root') options.rootDir = path.resolve(value);
  }
  return { options };
}

function actionableError(error: unknown): string {
  const message = error instanceof Error ? error.message : String(error);
  const code = (error as NodeJS.ErrnoException).code;
  if (code === 'ENOENT' && message.includes('data/lines')) return `${message}\nCreate data/lines/<system>/stations.json first, or run 'linear-maps init my-first-map' then use --root my-first-map.`;
  if (code === 'ENOENT') return `${message}\nCheck the project path and required assets. Run 'linear-maps diagnose --root <project>' for details.`;
  if (message.includes('No lines matched')) return `${message}. Check --system, --region, and --line; filters use case-insensitive substrings.`;
  if (message.includes('missing from')) return `${message}\nAdd the station to stations.json, or correct the station ID in the line JSON.`;
  if (message.includes('Invalid JSON')) return `${message}\nOpen the named file and check commas, quotes, and braces.`;
  return message;
}

async function initializeProject(name: string): Promise<void> {
  const root = path.resolve(name);
  try {
    await mkdir(root, { recursive: false });
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'EEXIST') throw new Error(`Project directory '${root}' already exists. Linear Maps will not overwrite it. Choose a new name or move the existing directory.`);
    throw error;
  }
  const registry = {
    system: 'Example Transit',
    region: 'Example City',
    network: {
      'blue-line': { label: 'Blue Line', short_label: 'B', color: '#2563EB' },
      'red-line': { label: 'Red Line', short_label: 'R', color: '#D30F1D' },
    },
    stations: {
      central: { label: 'Central', connections: ['red-line'] },
      museum: { label: 'Museum' },
      park: { label: 'Park' },
      university: { label: 'University' },
      airport: { label: 'Airport' },
    },
  };
  const line = {
    id: 'blue-line', line_name: 'Blue Line', years: '', color: '#2563EB',
    stations: ['central', 'museum', 'park', 'university'],
    presentation: {
      width: 1200,
      minHeight: 300,
      baselineY: 160,
      paddingX: 120,
      labelMode: 'horizontal',
      showFooter: false,
    },
  };
  const directory = path.join(root, 'data', 'lines', 'demo');
  await mkdir(directory, { recursive: true });
  await writeFile(path.join(directory, 'stations.json'), `${JSON.stringify(registry, null, 2)}\n`);
  await writeFile(path.join(directory, 'line.json'), `${JSON.stringify(line, null, 2)}\n`);
  await writeFile(path.join(root, 'NEXT-STEPS.md'), `# Your first Linear Maps diagram\n\nGenerate it with:\n\n\`\`\`sh\ncd /path/to/my-first-map\nlinear-maps generate --root .\n# or, from the Linear Maps source checkout with the project as --root:\nnpm run generate -- --root /path/to/my-first-map\n\`\`\`\n\nSVG output: dist/svg/Example Transit/Blue Line.svg\n\nEdit these files next:\n\n1. data/lines/demo/stations.json: station names and interchange connections.\n2. data/lines/demo/line.json: station order, line name, and colour.\n3. Add a station ID to stations.json and its line stations array to insert a stop.\n4. Add geometry.json beside line.json to define branches. See the Linear Maps repository docs/advanced-geometry.md guide.\n\nFonts come from the Linear Maps renderer. To override them, place licensed Liberation Sans Regular and Bold TTFs in assets/fonts/.\n`);
  console.log(`Created starter project '${root}'.`);
  console.log(`Edit ${path.join(directory, 'line.json')} and ${path.join(directory, 'stations.json')}.`);
  console.log(`Generate: linear-maps generate --root ${root}`);
}

async function generate(options: CliOptions): Promise<void> {
  const network = await loadNetwork(options);
  const extensionFile = options.networkExtensions ? await loadNetworkExtensions(options.rootDir) : undefined;
  const lines = options.networkExtensions
    ? network.lines.map((line) => {
        const registry = network.registries.get(path.basename(path.dirname(line.sourceFile)));
        if (!registry) throw new Error(`Missing registry for line '${line.id}'`);
        const extension = line.networkExtension ? extensionFile?.extensions[line.networkExtension] : undefined;
        if (line.networkExtension && !extension) throw new Error(`Network extension '${line.networkExtension}' not found for line '${line.id}'. Add it to network/extensions.json or remove the reference.`);
        return applyNetworkExtension(line, registry, extension);
      })
    : network.lines;
  const fonts = new FontLibrary(path.join(options.rootDir, 'assets', 'fonts'));
  await fonts.ready;
  const icons = await loadIconAssets(options.rootDir);
  const availableIcons = new Set(icons.keys());
  for (const line of lines) {
    for (const station of line.registryStations ?? line.stations) {
      for (const key of missingIconKeys(station.icons, icons)) console.warn(`Warning: missing icon asset '${key}' for station '${station.id}'; skipping. Add assets/icons/${key}.svg or correct the icon key.`);
    }
  }
  const outDir = await resolveOutputDirectory(options.rootDir, options.outDir);
  const generated: GeneratedFile[] = lines.map((line) => {
    const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation), { availableIcons });
    const svg = renderSvg(layout, fonts, { title: `${line.system} — ${line.name}`, lineColor: line.color, icons });
    const filename = `${safeFileName(line.name)}${line.years ? ` ${safeFileName(line.years)}` : ''}.svg`;
    return { relativePath: `${safeFileName(line.system)}/${filename}`, content: svg };
  });
  const result = await writeGeneratedOutput(outDir, generated, { prune: options.clean === true });
  for (const file of generated) {
    const line = lines.find((candidate) => `${safeFileName(candidate.system)}/${safeFileName(candidate.name)}${candidate.years ? ` ${safeFileName(candidate.years)}` : ''}.svg` === file.relativePath.split(path.sep).join('/'));
    console.log(`${line?.system ?? 'Line'} / ${line?.name ?? file.relativePath}: -> ${path.join(outDir, file.relativePath)}`);
  }
  console.log(`Generated ${result.written.length} SVG file(s); preserved unrelated files${result.retained.length ? ` and retained ${result.retained.length} other generated map(s)` : ''}.`);
  if (result.removed.length) console.log(`Removed ${result.removed.length} stale generated SVG(s) with --clean.`);
  console.log(`Output: ${outDir}`);
}

async function diagnose(options: CliOptions): Promise<void> {
  const network = await loadNetwork(options);
  console.log(`Configuration: valid (${network.lines.length} line(s), ${network.registries.size} system(s)).`);
  const fonts = new FontLibrary(path.join(options.rootDir, 'assets', 'fonts'));
  try {
    await fonts.ready;
    console.log(`Fonts: ready (${fonts.fontSource}).`);
  } catch (error) {
    console.error(`Render readiness: fonts unavailable: ${actionableError(error)}`);
    process.exitCode = 1;
  }
  const icons = await loadIconAssets(options.rootDir);
  let missing = 0;
  for (const line of network.lines) {
    for (const station of line.registryStations ?? line.stations) {
      for (const key of missingIconKeys(station.icons, icons)) {
        missing += 1;
        console.warn(`Icon warning: station '${station.id}' references '${key}'; add assets/icons/${key}.svg or correct stations.json.`);
      }
    }
  }
  console.log(`Icons: ${missing ? `${missing} missing reference(s); generation skips them` : 'all referenced icons available'}.`);
  const visualResults = await inspectProject(options.rootDir);
  const visualIssues = visualResults.reduce((count, result) => count + result.issues.length, 0);
  console.log(`Geometry inspection: ${visualIssues} potential visual collision(s).`);
  if (visualIssues) console.error(formatInspection(visualResults));
}

export async function main(argv = process.argv.slice(2)): Promise<void> {
  const parsed = parseArgs(argv);
  if (parsed.help !== undefined) {
    if (parsed.exitCode) console.error(parsed.help);
    else console.log(parsed.help);
    if (parsed.exitCode) process.exitCode = parsed.exitCode;
    return;
  }
  const options = parsed.options;
  if (options.init) {
    await initializeProject(options.rootDir);
    return;
  }
  if (options.command === 'validate') {
    const network = await loadNetwork(options);
    console.log(`Validated ${network.lines.length} line(s) across ${network.registries.size} system(s). Configuration only; run diagnose to check render assets.`);
    return;
  }
  if (options.command === 'diagnose') return diagnose(options);
  return generate(options);
}

if (import.meta.url === `file://${process.argv[1]}`) {
  main().catch((error) => {
    console.error(`Error: ${actionableError(error)}`);
    process.exitCode = 1;
  });
}
