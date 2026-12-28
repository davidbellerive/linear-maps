import type { ResolvedLine } from '../data/types.js';
import type { Bounds, Point } from '../geometry/types.js';
import { unionBounds } from '../geometry/types.js';
import type { LabelLayout, LinearLayout, LinearLayoutConfig, MarkerLayout, TextLayout, TextMeasurer } from './types.js';
import { moveLabel } from './labels.js';

const clamp = (value: number, min: number, max: number): number => Math.max(min, Math.min(max, value));

export function markerBounds(marker: MarkerLayout): Bounds {
  const width = marker.width ?? marker.size;
  return {
    left: marker.center.x - width / 2,
    top: marker.center.y - marker.size / 2,
    right: marker.center.x + width / 2,
    bottom: marker.center.y + marker.size / 2,
  };
}

export function shifted(bounds: Bounds, dy: number): Bounds {
  return { ...bounds, top: bounds.top + dy, bottom: bounds.bottom + dy };
}

export function stationBounds(point: Point, config: LinearLayoutConfig): Bounds {
  return {
    left: point.x - config.stationRadius - config.stationStroke / 2,
    top: point.y - config.stationRadius - config.stationStroke / 2,
    right: point.x + config.stationRadius + config.stationStroke / 2,
    bottom: point.y + config.stationRadius + config.stationStroke / 2,
  };
}

function makeText(
  text: string,
  position: Point,
  fontSize: number,
  bold: boolean,
  color: string,
  measure: TextMeasurer,
  scaleX = 1,
  scaleY = 1,
): TextLayout {
  const metrics = measure.measure(text, fontSize, bold);
  return {
    text,
    position,
    fontSize,
    bold,
    color,
    scaleX,
    scaleY,
    bounds: {
      left: position.x + metrics.left * scaleX,
      top: position.y - metrics.ascent * scaleY,
      right: position.x + (metrics.left + metrics.width) * scaleX,
      bottom: position.y + (metrics.height - metrics.ascent) * scaleY,
    },
  };
}

export function makeHeader(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
): { title: TextLayout | undefined; subtitle: TextLayout | undefined } {
  const presentation = line.presentation;
  const apply = (template: string): string => template
    .replaceAll('{system}', line.system)
    .replaceAll('{region}', line.region)
    .replaceAll('{id}', line.id)
    .replaceAll('{name}', line.name)
    .replaceAll('{years_paren}', line.years ? ` (${line.years})` : '')
    .replaceAll('{years}', line.years);
  const titleText = presentation.titleTemplate ? apply(presentation.titleTemplate) : line.name;
  const minimal = Object.keys(presentation).length === 0;
  const subtitleText = presentation.subtitleTemplate
    ? apply(presentation.subtitleTemplate)
    : minimal ? undefined : `${line.system} • ${line.region}${line.years ? ` • ${line.years}` : ''}`;
  return {
    title: presentation.showTitle === false
      ? undefined
      : makeText(titleText, { x: 14, y: config.titleTop + config.titleFontSize }, config.titleFontSize, true, '#000000', measure, 0.88, 1.05),
    subtitle: presentation.showSubtitle === false
      ? undefined
      : subtitleText ? makeText(subtitleText, { x: 14, y: config.subtitleTop + config.subtitleFontSize }, config.subtitleFontSize, false, '#5A5A5A', measure) : undefined,
  };
}

export function makeFooter(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  height: number,
): TextLayout {
  const text = line.presentation.footerText ?? (Object.keys(line.presentation).length === 0 ? '' : 'Rail Fans Canada — 2026');
  const metrics = measure.measure(text, config.footerFontSize);
  const x = (config.width - metrics.width) / 2;
  return {
    text,
    position: { x, y: height - config.footerBottom },
    fontSize: config.footerFontSize,
    bold: false,
    color: '#9B9B9B',
    scaleX: 1,
    scaleY: 1,
    bounds: {
      left: x,
      top: height - config.footerBottom - metrics.height,
      right: x + metrics.width,
      bottom: height - config.footerBottom,
    },
  };
}

export interface FinalizeInput {
  readonly stations: readonly Point[];
  readonly labels: readonly LabelLayout[];
  readonly markers: readonly MarkerLayout[];
  readonly routeBounds: Bounds;
  readonly trunkY: number;
  readonly lineStart: Point;
  readonly lineEnd: Point;
  readonly centerTrunk?: boolean;
}

/** Size and translate a completed layout without changing its topology. */
export function finalizeLayout(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig,
  input: FinalizeInput,
): LinearLayout {
  const provisional = unionBounds([
    ...input.labels.map((label) => label.bounds),
    ...input.markers.map(markerBounds),
    ...input.stations.map((point) => stationBounds(point, config)),
    input.routeBounds,
  ])!;
  const header = makeHeader(line, measure, config);
  const headerBottom = Math.max(header.title?.bounds.bottom ?? 0, header.subtitle?.bounds.bottom ?? 0);
  const footerText = line.presentation.footerText ?? (Object.keys(line.presentation).length === 0 ? '' : 'Rail Fans Canada — 2026');
  const footerMetrics = measure.measure(footerText, config.footerFontSize);
  const footerVisible = line.presentation.showFooter !== false && footerText.length > 0;
  const footerSpace = footerVisible ? footerMetrics.height + config.footerBottom : 0;
  const topMargin = headerBottom + config.contentGap;
  let height: number;
  let dy: number;

  if (input.centerTrunk) {
    const above = input.trunkY - provisional.top;
    const below = provisional.bottom - input.trunkY;
    const minimumTrunkY = Math.max(
      topMargin + above,
      below + config.contentGap,
      (config.minHeight - footerSpace) / 2,
    );
    height = Math.ceil(Math.max(config.minHeight, 2 * minimumTrunkY + footerSpace));
    dy = (height - footerSpace) / 2 - input.trunkY;
  } else {
    dy = Math.max(0, topMargin - provisional.top);
    height = Math.ceil(Math.max(
      config.minHeight,
      provisional.bottom + dy + config.contentGap + footerSpace,
    ));
  }

  // Rounding and unusual font metrics must not push content through the footer.
  const upperDy = height - footerSpace - config.contentGap - provisional.bottom;
  dy = clamp(dy, topMargin - provisional.top, Math.max(topMargin - provisional.top, upperDy));
  if (dy + provisional.bottom + config.contentGap + footerSpace > height + 0.001) {
    height = Math.ceil(dy + provisional.bottom + config.contentGap + footerSpace);
  }

  const labels = input.labels.map((label) => moveLabel(label, 0, dy));
  const markers = input.markers.map((marker) => ({
    ...marker,
    center: { x: marker.center.x, y: marker.center.y + dy },
  }));
  const stations = input.stations.map((point) => ({ x: point.x, y: point.y + dy }));
  const contentBounds = unionBounds([
    ...labels.map((label) => label.bounds),
    ...markers.map(markerBounds),
    ...stations.map((point) => stationBounds(point, config)),
    shifted(input.routeBounds, dy),
  ])!;
  return {
    width: config.width,
    height,
    baseline: { x: input.lineStart.x, y: input.trunkY + dy },
    lineStart: { x: input.lineStart.x, y: input.trunkY + dy },
    lineEnd: { x: input.lineEnd.x, y: input.trunkY + dy },
    stations,
    labels,
    markers,
    ...header,
    footer: makeFooter(line, measure, config, height),
    contentBounds,
    lineStroke: config.lineStroke,
    stationRadius: config.stationRadius,
    stationStroke: config.stationStroke,
    ...(!footerVisible ? { footerVisible: false } : {}),
  };
}
