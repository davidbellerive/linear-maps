import { readFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import opentype, { type Font, type Path } from 'opentype.js';
import type { TextMetrics } from '../../layout/linear.js';

export interface FontOutline { readonly path: Path; readonly metrics: TextMetrics }

const moduleDirectory = path.dirname(fileURLToPath(import.meta.url));
// Source execution finds repository assets three levels above this module.
// Compiled execution finds packaged assets there too, or the checkout's root
// assets as a fallback when running directly from dist/.
export const bundledFontDirectories = [
  path.resolve(moduleDirectory, '../../../assets/fonts'),
  path.resolve(moduleDirectory, '../../../../assets/fonts'),
] as const;

export class FontLibrary {
  private readonly fonts = new Map<string, Font>();
  private loadedDirectory: string | undefined;
  readonly ready: Promise<void>;

  constructor(private readonly fontDirectory: string) {
    this.ready = Promise.resolve().then(() => {
      this.load();
      this.load(true);
    });
  }

  get fontSource(): string {
    return bundledFontDirectories.includes(this.loadedDirectory as typeof bundledFontDirectories[number])
      ? 'bundled Liberation Sans'
      : 'project font overrides';
  }

  load(bold = false): Font {
    const key = bold ? 'bold' : 'regular';
    const existing = this.fonts.get(key);
    if (existing) return existing;
    const filename = bold ? 'LiberationSans-Bold.ttf' : 'LiberationSans-Regular.ttf';
    const projectPath = path.join(this.fontDirectory, filename);
    const candidates = [projectPath, ...bundledFontDirectories.map((directory) => path.join(directory, filename))];
    let lastError: unknown;
    for (const filePath of candidates) {
      try {
        const bytes = readFileSync(filePath);
        const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
        this.fonts.set(key, font);
        this.loadedDirectory = path.dirname(filePath);
        return font;
      } catch (error) {
        lastError = error;
      }
    }
    throw new Error(`Unable to load font '${filename}' from '${this.fontDirectory}' or bundled assets. Add licensed Liberation Sans Regular and Bold TTFs under assets/fonts/. ${lastError instanceof Error ? lastError.message : String(lastError)}`);
  }

  outline(text: string, fontSize: number, bold = false, x = 0, y = 0): FontOutline {
    const font = this.load(bold);
    const path = font.getPath(text, x, y, fontSize);
    const box = path.getBoundingBox();
    const metrics: TextMetrics = {
      width: font.getAdvanceWidth(text, fontSize),
      height: Math.max(0, box.y2 - box.y1),
      ascent: Math.max(0, y - box.y1),
      descent: Math.max(0, box.y2 - y),
      left: box.x1 - x,
    };
    return { path, metrics };
  }

  measure(text: string, fontSize: number, bold = false): TextMetrics {
    return this.outline(text, fontSize, bold).metrics;
  }
}
