import { readFileSync } from 'node:fs';
import path from 'node:path';
import opentype, { type Font, type Path } from 'opentype.js';
import type { TextMetrics } from '../../layout/linear.js';

export interface FontOutline { readonly path: Path; readonly metrics: TextMetrics }

export class FontLibrary {
  private readonly fonts = new Map<string, Font>();
  constructor(private readonly fontDirectory: string) {}

  load(bold = false): Font {
    const key = bold ? 'bold' : 'regular';
    const existing = this.fonts.get(key);
    if (existing) return existing;
    const filePath = path.join(this.fontDirectory, bold ? 'LiberationSans-Bold.ttf' : 'LiberationSans-Regular.ttf');
    try {
      const bytes = readFileSync(filePath);
      const font = opentype.parse(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
      this.fonts.set(key, font);
      return font;
    } catch (error) {
      throw new Error(`Unable to load bundled font '${filePath}': ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  outline(text: string, fontSize: number, bold = false, x = 0, y = 0): FontOutline {
    const font = this.load(bold);
    const path = font.getPath(text, x, y, fontSize);
    const box = path.getBoundingBox();
    const scale = fontSize / font.unitsPerEm;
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
