import type { LinePresentation } from '../validation/schemas.js';
import type { LinearLayoutConfig } from '../layout/types.js';
import { defaultLayoutConfig, simpleLayoutConfig } from './defaults.js';

export function resolveLayoutConfig(presentation: LinePresentation = {}): LinearLayoutConfig {
  // Preserve the established defaults for existing, populated configurations.
  // A completely empty presentation is the new-author case and starts simple.
  const defaults = Object.keys(presentation).length === 0 ? simpleLayoutConfig : defaultLayoutConfig;
  const stationRadius = presentation.stationRadius ?? defaults.stationRadius;
  const baseIconSize = presentation.iconSize
    ?? (presentation.iconSizeRatio === undefined
      ? defaults.iconSize
      : stationRadius * 2 * presentation.iconSizeRatio);
  return {
    ...defaults,
    width: presentation.width ?? defaults.width,
    minHeight: presentation.minHeight ?? defaults.minHeight,
    paddingX: presentation.paddingX ?? defaults.paddingX,
    baselineY: presentation.baselineY ?? defaults.baselineY,
    lineStroke: presentation.lineStroke ?? defaults.lineStroke,
    stationRadius,
    stationStroke: presentation.stationStroke ?? defaults.stationStroke,
    labelFontSize: presentation.labelFontSize ?? defaults.labelFontSize,
    labelLineHeight: presentation.labelLineHeight ?? defaults.labelLineHeight,
    labelClearance: presentation.labelClearance ?? defaults.labelClearance,
    labelRotation: presentation.labelRotation
      ?? (presentation.labelMode === 'vertical'
        ? 90
        : presentation.labelMode === 'horizontal'
          ? 0
          : defaults.labelRotation + (presentation.labelTilt ?? 0)),
    labelXOffset: (presentation.labelXOffset ?? 0) + defaults.labelXOffset,
    labelYOffset: presentation.labelYOffset ?? defaults.labelYOffset,
    connectionSize: presentation.connectionSize ?? defaults.connectionSize,
    iconSize: baseIconSize,
    iconBaseScale: presentation.iconBaseScale ?? defaults.iconBaseScale,
    iconMinScale: presentation.iconMinScale ?? defaults.iconMinScale,
    iconMaxScale: presentation.iconMaxScale ?? defaults.iconMaxScale,
    iconGapX: presentation.iconXGap === undefined
      ? defaults.iconGapX
      : baseIconSize * presentation.iconXGap,
    iconGapY: presentation.iconYGap === undefined
      ? defaults.iconGapY
      : baseIconSize * presentation.iconYGap,
    iconYOffset: presentation.iconYOffset === undefined
      ? defaults.iconGapY
      : baseIconSize * presentation.iconYOffset,
    iconSpacing: presentation.iconYGap === undefined
      ? defaults.iconSpacing
      : baseIconSize * presentation.iconYGap,
    iconMaxPerRow: presentation.maxIconsPerRow ?? defaults.iconMaxPerRow,
  };
}
