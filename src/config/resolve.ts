import type { LinePresentation } from '../validation/schemas.js';
import type { LinearLayoutConfig } from '../layout/types.js';
import { defaultLayoutConfig } from './defaults.js';

export function resolveLayoutConfig(presentation: LinePresentation = {}): LinearLayoutConfig {
  const stationRadius = presentation.stationRadius ?? defaultLayoutConfig.stationRadius;
  const baseIconSize = presentation.iconSize
    ?? (presentation.iconSizeRatio === undefined
      ? defaultLayoutConfig.iconSize
      : stationRadius * 2 * presentation.iconSizeRatio);
  return {
    ...defaultLayoutConfig,
    width: presentation.width ?? defaultLayoutConfig.width,
    minHeight: presentation.minHeight ?? defaultLayoutConfig.minHeight,
    paddingX: presentation.paddingX ?? defaultLayoutConfig.paddingX,
    baselineY: presentation.baselineY ?? defaultLayoutConfig.baselineY,
    lineStroke: presentation.lineStroke ?? defaultLayoutConfig.lineStroke,
    stationRadius,
    stationStroke: presentation.stationStroke ?? defaultLayoutConfig.stationStroke,
    labelFontSize: presentation.labelFontSize ?? defaultLayoutConfig.labelFontSize,
    labelLineHeight: presentation.labelLineHeight ?? defaultLayoutConfig.labelLineHeight,
    labelClearance: presentation.labelClearance ?? defaultLayoutConfig.labelClearance,
    labelRotation: presentation.labelRotation
      ?? (presentation.labelMode === 'vertical'
        ? 90
        : presentation.labelMode === 'horizontal'
          ? 0
          : defaultLayoutConfig.labelRotation + (presentation.labelTilt ?? 0)),
    labelXOffset: (presentation.labelXOffset ?? 0) + defaultLayoutConfig.labelXOffset,
    labelYOffset: presentation.labelYOffset ?? defaultLayoutConfig.labelYOffset,
    connectionSize: presentation.connectionSize ?? defaultLayoutConfig.connectionSize,
    iconSize: baseIconSize,
    iconBaseScale: presentation.iconBaseScale ?? defaultLayoutConfig.iconBaseScale,
    iconMinScale: presentation.iconMinScale ?? defaultLayoutConfig.iconMinScale,
    iconMaxScale: presentation.iconMaxScale ?? defaultLayoutConfig.iconMaxScale,
    iconGapX: presentation.iconXGap === undefined
      ? defaultLayoutConfig.iconGapX
      : baseIconSize * presentation.iconXGap,
    iconGapY: presentation.iconYGap === undefined
      ? defaultLayoutConfig.iconGapY
      : baseIconSize * presentation.iconYGap,
    iconYOffset: presentation.iconYOffset === undefined
      ? defaultLayoutConfig.iconGapY
      : baseIconSize * presentation.iconYOffset,
    iconSpacing: presentation.iconYGap === undefined
      ? defaultLayoutConfig.iconSpacing
      : baseIconSize * presentation.iconYGap,
    iconMaxPerRow: presentation.maxIconsPerRow ?? defaultLayoutConfig.iconMaxPerRow,
  };
}
