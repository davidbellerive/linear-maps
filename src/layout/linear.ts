import type { ResolvedLine } from '../data/types.js';
import type { Bounds, Point } from '../geometry/types.js';
import { calculateBranchingLayout } from '../geometry/branching.js';
import { hasAdvancedGeometry, calculateAdvancedLayout } from '../geometry/advanced.js';
import { avoidLabelCollisions, labelBounds, layoutStationLabel, moveLabel } from './labels.js';
import { layoutStationMarkers } from './markers.js';
import { finalizeLayout, makeFooter, makeHeader, markerBounds, shifted, stationBounds } from './common.js';
import { resolveLayoutConfig } from '../config/resolve.js';
import { defaultLayoutConfig } from '../config/defaults.js';
import type {
  LabelLayout,
  LayoutOptions,
  LinearLayout,
  LinearLayoutConfig,
  MarkerLayout,
  TextMeasurer,
} from './types.js';

export { defaultLayoutConfig as defaultLinearConfig } from '../config/defaults.js';
export { avoidLabelCollisions, labelBounds, layoutStationLabel, moveLabel, wrapLabel } from './labels.js';
export { layoutStationMarkers } from './markers.js';
export { makeFooter, makeHeader, markerBounds, finalizeLayout } from './common.js';
export type { LabelLayout, LayoutOptions, LinearLayout, LinearLayoutConfig, MarkerLayout, RoutePath, TextLayout, TextMeasurer, TextMetrics } from './types.js';

/** Pure layout in SVG coordinates (Y increases downwards). */
export function calculateLinearLayout(
  line: ResolvedLine,
  measure: TextMeasurer,
  config: LinearLayoutConfig = resolveLayoutConfig(line.presentation),
  options: LayoutOptions = {},
): LinearLayout {
  if (line.geometry && hasAdvancedGeometry(line.geometry)) return calculateAdvancedLayout(line, measure, config, options);
  if (line.geometry) return calculateBranchingLayout(line, measure, config, options);
  if (line.stations.length < 2) throw new Error(`Line '${line.id}' requires at least two stations`);
  const presentation = line.presentation;
  const count = line.stations.length;
  const left = config.paddingX;
  const right = config.width - config.paddingX;
  if (right - left < 200) throw new Error(`Line '${line.id}' has insufficient horizontal space`);
  const spacing = (right - left) / (count - 1);
  const stations = Array.from({ length: count }, (_, index) => ({
    x: left + index * spacing,
    y: config.baselineY,
  }));
  let labels = line.stations.map((station, index) => layoutStationLabel(
    station,
    stations[index]!,
    line,
    measure,
    config,
    { spacing },
  ));
  labels = avoidLabelCollisions(labels);

  const firstShift = Math.max(0, 12 - labels[0]!.bounds.left);
  const lastShift = Math.max(0, labels[count - 1]!.bounds.right - (config.width - 12));
  const adjusted = stations.map((point, index) => ({
    ...point,
    x: index === 0 ? point.x + firstShift : index === count - 1 ? point.x - lastShift : point.x,
  }));
  const finalLabels = labels.map((label, index) => moveLabel(label, adjusted[index]!.x - stations[index]!.x, 0));
  const markers = line.stations.flatMap((station, index) => layoutStationMarkers(
    station,
    adjusted[index]!,
    finalLabels[index]!,
    line,
    config,
    options,
  ));
  const routeBounds: Bounds = {
    left: left - config.lineStroke / 2,
    top: config.baselineY - config.lineStroke / 2,
    right: right + config.lineStroke / 2,
    bottom: config.baselineY + config.lineStroke / 2,
  };
  return {
    ...finalizeLayout(line, measure, config, {
      stations: adjusted,
      labels: finalLabels,
      markers,
      routeBounds,
      trunkY: config.baselineY,
      lineStart: { x: left, y: config.baselineY },
      lineEnd: { x: right, y: config.baselineY },
    }),
    stationIds: line.stations.map((station) => station.id),
  };
}

// Keep these exports available to existing consumers and regression tests.
export { shifted, stationBounds };
