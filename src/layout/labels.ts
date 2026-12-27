import type { ResolvedLine, ResolvedStation } from '../data/types.js';
import type { Bounds, Point } from '../geometry/types.js';
import { intersects, unionBounds } from '../geometry/types.js';
import type { LabelLayout, LinearLayoutConfig, TextMeasurer } from './types.js';

const SCALE_X = 0.9;
const SCALE_Y = 0.75;

function rotate(x: number, y: number, degrees: number): Point {
  const angle = degrees * Math.PI / 180;
  return { x: x * Math.cos(angle) - y * Math.sin(angle), y: x * Math.sin(angle) + y * Math.cos(angle) };
}

function boxAt(metrics: { width: number; height: number; ascent: number; left: number }, point: Point, scaleX: number, scaleY: number): Bounds {
  return {
    left: point.x + metrics.left * scaleX,
    top: point.y - metrics.ascent * scaleY,
    right: point.x + (metrics.left + metrics.width) * scaleX,
    bottom: point.y + (metrics.height - metrics.ascent) * scaleY,
  };
}

export function moveLabel(label: LabelLayout, dx: number, dy: number): LabelLayout {
  return {
    ...label,
    position: { x: label.position.x + dx, y: label.position.y + dy },
    bounds: {
      left: label.bounds.left + dx,
      right: label.bounds.right + dx,
      top: label.bounds.top + dy,
      bottom: label.bounds.bottom + dy,
    },
  };
}

export function labelBounds(
  lines: readonly string[],
  position: Point,
  rotation: number,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  rowOffsetY: readonly number[] = lines.map((_, index) => index * config.labelLineHeight * SCALE_Y),
): Bounds {
  const boxes = lines.map((text, index) => boxAt(
    measure.measure(text, config.labelFontSize),
    { x: position.x, y: position.y + rowOffsetY[index]! },
    SCALE_X,
    SCALE_Y,
  ));
  const local = unionBounds(boxes.map((bounds) => ({
    left: bounds.left - position.x,
    top: bounds.top - position.y,
    right: bounds.right - position.x,
    bottom: bounds.bottom - position.y,
  })))!;
  const corners = [
    rotate(local.left, local.top, rotation),
    rotate(local.right, local.top, rotation),
    rotate(local.right, local.bottom, rotation),
    rotate(local.left, local.bottom, rotation),
  ];
  return {
    left: position.x + Math.min(...corners.map((point) => point.x)),
    top: position.y + Math.min(...corners.map((point) => point.y)),
    right: position.x + Math.max(...corners.map((point) => point.x)),
    bottom: position.y + Math.max(...corners.map((point) => point.y)),
  };
}

/** Opt-in balanced wrapping. Explicit ~ rows and overrides are not rewritten. */
export function wrapLabel(
  text: string,
  maxWidth: number,
  maxLines: number,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
): string[] {
  if (text.includes('~')) return text.split('~').map((part) => part.trim()).filter(Boolean);
  const words = text.split(/\s+/).filter(Boolean);
  if (words.length < 2 || maxWidth <= 0 || maxLines < 2) return [text];
  const candidates: string[][] = [[text]];
  for (let cut = 1; cut < words.length; cut++) {
    candidates.push([words.slice(0, cut).join(' '), words.slice(cut).join(' ')]);
  }
  const measurable = candidates.filter((rows) => rows.length <= maxLines
    && rows.every((row) => measure.measure(row, config.labelFontSize).width * SCALE_X <= maxWidth));
  if (!measurable.length) return [text];
  measurable.sort((a, b) => {
    const rows = (candidate: string[]): number => candidate.length === 2
      ? Math.abs(candidate[0]!.length - candidate[1]!.length)
      : Number.POSITIVE_INFINITY;
    return rows(a) - rows(b) || b[0]!.length - a[0]!.length;
  });
  return measurable[0]!;
}

function rowOffsets(rows: readonly string[], side: 'above' | 'below', config: LinearLayoutConfig): number[] {
  if (rows.length === 1) return [0];
  return rows.map((_, index) => side === 'below'
    ? index * config.labelLineHeight * SCALE_Y
    : (index - rows.length) * config.labelLineHeight * SCALE_Y);
}

export interface LabelLayoutOptions {
  readonly spacing?: number;
  readonly clearance?: number;
  readonly defaultSide?: 'above' | 'below';
}

export function layoutStationLabel(
  station: ResolvedStation,
  point: Point,
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  options: LabelLayoutOptions = {},
): LabelLayout {
  const presentation = line.presentation;
  const explicit = station.overrides.labels;
  const source = explicit ?? station.labels;
  // The loader splits explicit ~ rows and labels arrays into separate rows.
  // Automatic wrapping is only for a single unwrapped source label.
  const rows = !explicit && presentation.autoWrap && source.length === 1
    ? source.flatMap((text) => wrapLabel(text, (options.spacing ?? 0) * 0.8, presentation.maxLabelLines ?? 2, measure, config))
    : source;
  if (!rows.length) throw new Error(`Station '${station.id}' has no labels`);
  const side = station.overrides.position ?? options.defaultSide ?? 'above';
  const rotation = station.overrides.rotation ?? config.labelRotation;
  const clearance = config.labelClearance + (options.clearance ?? 0);
  const anchorY = side === 'below'
    ? point.y + config.stationRadius + clearance + config.labelFontSize * 0.8 * SCALE_Y
    : point.y - config.stationRadius - clearance;
  const position = {
    x: point.x + config.labelXOffset + (station.overrides.xOffset ?? 0),
    y: anchorY + config.labelYOffset + (station.overrides.yOffset ?? 0),
  };
  const rowOffsetY = rowOffsets(rows, side, config);
  const localBounds = unionBounds(rows.map((text, index) => {
    const metrics = measure.measure(text, config.labelFontSize);
    const rowOffset = rowOffsetY[index] ?? 0;
    return {
      left: metrics.left * SCALE_X,
      top: rowOffset - metrics.ascent * SCALE_Y,
      right: (metrics.left + metrics.width) * SCALE_X,
      bottom: rowOffset + (metrics.height - metrics.ascent) * SCALE_Y,
    };
  }))!;
  return {
    stationId: station.id,
    lines: rows,
    fontSize: config.labelFontSize,
    lineHeight: config.labelLineHeight,
    position,
    rotation,
    scaleX: SCALE_X,
    scaleY: SCALE_Y,
    rowOffsetY,
    side,
    bounds: labelBounds(rows, position, rotation, measure, config, rowOffsetY),
    localBounds,
  };
}

/** Move complete label blocks away from other labels, deterministically. */
export function avoidLabelCollisions(labels: readonly LabelLayout[]): LabelLayout[] {
  // Keep the established single-row linear geometry unchanged.
  if (labels.every((label) => label.lines.length === 1 && label.side !== 'below')) return [...labels];
  const result = labels.map((label) => ({ ...label }));
  for (let pass = 0; pass < 12; pass++) {
    let changed = false;
    for (let i = 0; i < result.length; i++) {
      for (let j = 0; j < i; j++) {
        const current = result[i]!;
        const other = result[j]!;
        if (!intersects(current.bounds, other.bounds, 2)) continue;
        const below = current.side === 'below' || other.side === 'below';
        const adjustment = below
          ? other.bounds.bottom - current.bounds.top + 2
          : current.bounds.bottom - other.bounds.top + 2;
        result[i] = moveLabel(current, 0, (below ? 1 : -1) * adjustment);
        changed = true;
      }
    }
    if (!changed) break;
  }
  return result;
}
