import type { LinePresentation } from '../validation/schemas.js';
import type { LinearLayoutConfig } from '../layout/linear.js';
import { defaultLayoutConfig } from './defaults.js';

export function resolveLayoutConfig(presentation: LinePresentation = {}): LinearLayoutConfig {
  return {
    ...defaultLayoutConfig,
    width: presentation.width ?? defaultLayoutConfig.width,
    minHeight: presentation.minHeight ?? defaultLayoutConfig.minHeight,
    paddingX: presentation.paddingX ?? defaultLayoutConfig.paddingX,
    baselineY: presentation.baselineY ?? defaultLayoutConfig.baselineY,
    lineStroke: presentation.lineStroke ?? defaultLayoutConfig.lineStroke,
    stationRadius: presentation.stationRadius ?? defaultLayoutConfig.stationRadius,
    stationStroke: presentation.stationStroke ?? defaultLayoutConfig.stationStroke,
    labelFontSize: presentation.labelFontSize ?? defaultLayoutConfig.labelFontSize,
    labelLineHeight: presentation.labelLineHeight ?? defaultLayoutConfig.labelLineHeight,
    labelClearance: presentation.labelClearance ?? defaultLayoutConfig.labelClearance,
    labelRotation: presentation.labelRotation ?? (presentation.labelMode === 'vertical' ? 90 : presentation.labelMode === 'horizontal' ? 0 : defaultLayoutConfig.labelRotation + (presentation.labelTilt ?? 0)),
    labelXOffset: (presentation.labelXOffset ?? 0) + defaultLayoutConfig.labelXOffset,
    labelYOffset: (presentation.labelYOffset ?? 0) + defaultLayoutConfig.labelYOffset,
    connectionSize: presentation.connectionSize ?? defaultLayoutConfig.connectionSize,
    iconSize: presentation.iconSize ?? defaultLayoutConfig.iconSize,
  };
}
