import { chromium } from 'playwright';
import { execFile } from 'node:child_process';
import { mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { promisify } from 'node:util';

const execute = promisify(execFile);
const projectRoot = path.resolve('.');
const sampleRoot = path.join(projectRoot, 'samples', 'visual-review');
const generated = path.join(sampleRoot, 'generated');
const previews = path.join(sampleRoot, 'previews');

async function svgFiles(directory) {
  const result = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    if (entry.isDirectory()) result.push(...await svgFiles(path.join(directory, entry.name)));
    else if (entry.name.endsWith('.svg')) result.push(path.join(directory, entry.name));
  }
  return result.sort();
}

function previewName(file) {
  return `${path.basename(file, '.svg').replace(/[^A-Za-z0-9._-]+/g, '-')}.png`;
}

await rm(generated, { recursive: true, force: true });
await rm(previews, { recursive: true, force: true });
await mkdir(previews, { recursive: true });
const cli = path.join(projectRoot, 'src', 'cli', 'index.ts');
const tsx = path.join(projectRoot, 'node_modules', 'tsx', 'dist', 'cli.mjs');
const { stdout } = await execute(process.execPath, [tsx, cli, 'generate', '--root', sampleRoot, '--out', generated]);
process.stdout.write(stdout);

const browser = await chromium.launch({ headless: true });
const report = [];
try {
  for (const file of await svgFiles(generated)) {
    const source = await readFile(file, 'utf8');
    const match = source.match(/viewBox="0 0 (\d+) (\d+)"/);
    const [width, height] = match?.slice(1).map(Number) ?? [1600, 900];
    const page = await browser.newPage({ viewport: { width, height }, deviceScaleFactor: 1 });
    const svg = source.replace(/<\?xml[^>]*>/, '').replace(/<svg /, '<svg style="display:block" ');
    await page.setContent(`<html><body style="margin:0">${svg}</body></html>`);
    const result = await page.evaluate(() => {
      const svgElement = document.querySelector('svg');
      const box = svgElement.viewBox.baseVal;
      const elements = [...svgElement.querySelectorAll('path,circle,line,rect,image')]
        .filter((element) => element.getAttribute('width') !== '100%');
      const overflow = elements.map((element) => ({
        title: element.querySelector('title')?.textContent ?? element.tagName,
        rect: element.getBoundingClientRect(),
      })).filter(({ rect }) => rect.left < -0.5 || rect.right > box.width + 0.5 || rect.top < -0.5 || rect.bottom > box.height + 0.5)
        .map(({ title, rect }) => ({ title, left: rect.left, top: rect.top, right: rect.right, bottom: rect.bottom }));
      const labels = [...svgElement.querySelectorAll('g')]
        .filter((element) => element.getAttribute('transform')?.includes('rotate(') && element.querySelector('title'))
        .map((element) => ({ title: element.querySelector('title')?.textContent, rect: element.getBoundingClientRect() }));
      const intersections = [];
      for (let i = 0; i < labels.length; i++) {
        for (let j = 0; j < i; j++) {
          const a = labels[i].rect;
          const b = labels[j].rect;
          if (a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top) {
            intersections.push([labels[j].title, labels[i].title]);
          }
        }
      }
      return { viewBox: svgElement.getAttribute('viewBox'), overflow, intersections };
    });
    const relative = path.relative(generated, file).replaceAll(path.sep, '/');
    const pngName = previewName(file);
    await page.screenshot({ path: path.join(previews, pngName), fullPage: true });
    report.push({ file: relative, png: `../previews/${pngName}`, ...result });
    console.log(`${relative}: overflow=${result.overflow.length}, label intersections=${result.intersections.length}`);
    await page.close();
  }
} finally {
  await browser.close();
}

await mkdir(path.join(generated, 'reports'), { recursive: true });
await writeFile(path.join(generated, 'reports', 'visual-review.json'), `${JSON.stringify(report, null, 2)}\n`);
const failed = report.filter((item) => item.overflow.length || item.intersections.length);
console.log(`Visually checked ${report.length} sample SVGs; failures: ${failed.length}`);
if (failed.length) {
  console.error(JSON.stringify(failed, null, 2));
  process.exitCode = 1;
}
