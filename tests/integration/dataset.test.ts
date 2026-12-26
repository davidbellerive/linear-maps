import { describe, expect, it } from 'vitest';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { loadNetwork } from '../../src/data/load.js';
import { calculateLinearLayout } from '../../src/layout/linear.js';
import { resolveLayoutConfig } from '../../src/config/resolve.js';
import { FontLibrary } from '../../src/renderers/svg/fonts.js';
import { renderSvg } from '../../src/renderers/svg/svg.js';
import { loadIconAssets } from '../../src/assets/icons.js';
import { safeFileName } from '../../src/core/svg.js';

const root = path.resolve(__dirname, '../..');

function requiredMatch(source: string, expression: RegExp): RegExpMatchArray {
  const match = source.match(expression);
  if (!match) throw new Error(`Reference SVG does not match ${expression}`);
  return match;
}

function attribute(tag: string, name: string): string {
  return requiredMatch(tag, new RegExp(`${name}="([^"]+)"`))[1]!;
}

function referencePath(line: (Awaited<ReturnType<typeof loadNetwork>>)['lines'][number]): string {
  const filename = `${safeFileName(line.name)}${line.years ? ` ${safeFileName(line.years)}` : ''}.svg`;
  return path.join(root, 'rfc-maps', safeFileName(line.system), filename);
}

describe('authoritative dataset', () => {
  it('validates and deterministically renders all 23 maps without external text', async () => {
    const network = await loadNetwork({ rootDir: root });
    expect(network.lines).toHaveLength(23);
    expect(network.registries.size).toBe(5);
    const fonts = new FontLibrary(path.join(root, 'assets/fonts'));
    const icons = await loadIconAssets(root);
    for (const line of network.lines) {
      const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation));
      const svg = renderSvg(layout, fonts, { title: line.name, lineColor: line.color, icons });
      expect(svg).toContain(`viewBox="0 0 ${layout.width} ${layout.height}"`);
      expect(svg).not.toContain('<text');
      expect(svg).not.toMatch(/font-family/);
      expect(renderSvg(layout, fonts, { title: line.name, lineColor: line.color, icons })).toBe(svg);
      expect(layout.footer.bounds.top).toBeGreaterThan(layout.contentBounds.bottom);
    }
  }, 30_000);

  it('matches the immutable reference canvas and route geometry for all 23 maps', async () => {
    const network = await loadNetwork({ rootDir: root });
    const fonts = new FontLibrary(path.join(root, 'assets/fonts'));
    for (const line of network.lines) {
      const reference = await readFile(referencePath(line), 'utf8');
      const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation));
      const viewBox = requiredMatch(reference, /viewBox="0 0 (\d+) (\d+)"/);
      expect(layout.width).toBe(Number(viewBox[1]));
      expect(layout.height).toBe(Number(viewBox[2]));

      const route = requiredMatch(reference, /<line\b[^>]*>/)[0];
      expect(layout.lineStart.x).toBeCloseTo(Number(attribute(route, 'x1')), 2);
      expect(layout.lineStart.y).toBeCloseTo(Number(attribute(route, 'y1')), 2);
      expect(layout.lineEnd.x).toBeCloseTo(Number(attribute(route, 'x2')), 2);
      expect(layout.lineEnd.y).toBeCloseTo(Number(attribute(route, 'y2')), 2);

      const stationTags = [...reference.matchAll(/<circle\b[^>]*>/g)]
        .map((match) => match[0])
        .filter((tag) => tag.includes('r="10"') && tag.includes('fill="#FFFFFF"'));
      expect(stationTags).toHaveLength(layout.stations.length);
      stationTags.forEach((tag, index) => {
        expect(layout.stations[index]!.x).toBeCloseTo(Number(attribute(tag, 'cx')), 2);
        expect(layout.stations[index]!.y).toBeCloseTo(Number(attribute(tag, 'cy')), 2);
      });
    }
  }, 30_000);
});
