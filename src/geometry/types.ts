export interface Point { readonly x: number; readonly y: number }
export interface Bounds { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
export interface Size { readonly width: number; readonly height: number }

export interface GeometryPath {
  readonly id: string;
  readonly color: string;
  readonly points: readonly Point[];
  readonly stations: readonly string[];
}

/** Future branching models can implement this without changing SVG primitives. */
export interface GeometryModel { readonly paths: readonly GeometryPath[] }

export function unionBounds(bounds: readonly Bounds[]): Bounds | undefined {
  if (bounds.length === 0) return undefined;
  return {
    left: Math.min(...bounds.map((bound) => bound.left)),
    top: Math.min(...bounds.map((bound) => bound.top)),
    right: Math.max(...bounds.map((bound) => bound.right)),
    bottom: Math.max(...bounds.map((bound) => bound.bottom)),
  };
}

export function translateBounds(bounds: Bounds, dx: number, dy: number): Bounds {
  return { left: bounds.left + dx, top: bounds.top + dy, right: bounds.right + dx, bottom: bounds.bottom + dy };
}

export function boundsWidth(bounds: Bounds): number { return bounds.right - bounds.left; }
export function boundsHeight(bounds: Bounds): number { return bounds.bottom - bounds.top; }

export function intersects(a: Bounds, b: Bounds, padding = 0): boolean {
  return a.left < b.right + padding && a.right > b.left - padding && a.top < b.bottom + padding && a.bottom > b.top - padding;
}
