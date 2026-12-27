import path from 'node:path';
import { loadNetwork } from '../data/load.js';
import { calculateLinearLayout } from '../layout/linear.js';
import { resolveLayoutConfig } from '../config/resolve.js';
import { FontLibrary } from '../renderers/svg/fonts.js';
import { loadIconAssets } from '../assets/icons.js';
import { inspectVisualLayout, formatVisualIssues, type VisualIssue } from './visual.js';

export interface InspectionResult {
  readonly lineId: string;
  readonly lineName: string;
  readonly layout: ReturnType<typeof calculateLinearLayout>;
  readonly issues: readonly VisualIssue[];
}

export async function inspectProject(rootDir: string): Promise<readonly InspectionResult[]> {
  const network = await loadNetwork({ rootDir });
  const fonts = new FontLibrary(path.join(rootDir, 'assets', 'fonts'));
  await fonts.ready;
  const icons = await loadIconAssets(rootDir);
  return network.lines.map((line) => {
    const layout = calculateLinearLayout(line, fonts, resolveLayoutConfig(line.presentation), {
      availableIcons: new Set(icons.keys()),
    });
    return { lineId: line.id, lineName: line.name, layout, issues: inspectVisualLayout(layout) };
  });
}

export function formatInspection(results: readonly InspectionResult[]): string {
  return results.flatMap((result) => result.issues.map((issue) => `${result.lineName} (${result.lineId})\n${formatVisualIssues([issue])}`)).join('\n\n');
}
