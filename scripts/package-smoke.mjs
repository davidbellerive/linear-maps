import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';

const root = process.cwd();
const temporary = mkdtempSync(path.join(tmpdir(), 'linear-maps-package-'));
const pack = execFileSync('npm', ['pack', '--ignore-scripts', '--pack-destination', temporary, '--json'], { cwd: root, encoding: 'utf8' });
const metadata = JSON.parse(pack)[0];
const archive = path.join(temporary, metadata.filename);
const installRoot = path.join(temporary, 'install');
mkdirSync(installRoot, { recursive: true });
execFileSync('npm', ['init', '-y'], { cwd: installRoot, stdio: 'ignore' });
execFileSync('npm', ['install', '--ignore-scripts', '--no-audit', '--no-fund', archive], { cwd: installRoot, stdio: 'ignore' });
try {
  const cli = path.join(installRoot, 'node_modules', 'linear-maps', 'dist', 'src', 'cli', 'index.js');
  const help = execFileSync(process.execPath, [cli, '--help'], { encoding: 'utf8' });
  if (!help.includes('linear-maps <command>')) throw new Error('Packed CLI help was not available.');
  const project = path.join(temporary, 'project');
  execFileSync(process.execPath, [cli, 'init', project], { stdio: 'ignore' });
  const diagnosis = execFileSync(process.execPath, [cli, 'diagnose', '--root', project], { encoding: 'utf8' });
  if (!diagnosis.includes('Fonts: ready (bundled Liberation Sans)')) throw new Error(diagnosis);
  const output = path.join(temporary, 'output');
  execFileSync(process.execPath, [cli, 'generate', '--root', project, '--out', output], { stdio: 'ignore' });
  const svg = readFileSync(path.join(output, 'Example Transit', 'Blue Line.svg'), 'utf8');
  if (!svg.includes('<svg') || svg.includes('<text')) throw new Error('Packed CLI did not generate standalone SVG paths.');
  console.log(`Packed package smoke passed: ${metadata.filename}`);
  console.log('Verified compiled CLI, bundled fonts, initialization, diagnosis, and standalone SVG generation.');
} finally {
  rmSync(temporary, { recursive: true, force: true });
}
