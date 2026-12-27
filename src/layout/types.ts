import type { Bounds, Point } from '../geometry/types.js';

export interface LinearLayoutConfig {
  readonly width: number;
  readonly minHeight: number;
  readonly paddingX: number;
  readonly baselineY: number;
  readonly lineStroke: number;
  readonly stationRadius: number;
  readonly stationStroke: number;
  readonly labelFontSize: number;
  readonly labelLineHeight: number;
  readonly labelClearance: number;
  readonly labelRotation: number;
  readonly labelXOffset: number;
  readonly labelYOffset: number;
  readonly connectionSize: number;
  readonly connectionGap: number;
  readonly connectionSpacing: number;
  readonly iconSize: number;
  readonly iconGapX: number;
  readonly iconGapY: number;
  readonly iconSpacing: number;
  readonly iconMaxPerRow: number;
  readonly iconBaseScale: number;
  readonly iconMinScale: number;
  readonly iconMaxScale: number;
  readonly iconYOffset: number;
  readonly titleFontSize: number;
  readonly titleTop: number;
  readonly subtitleFontSize: number;
  readonly subtitleTop: number;
  readonly footerFontSize: number;
  readonly footerBottom: number;
  readonly contentGap: number;
}

export interface TextMetrics {
  readonly width: number;
  readonly height: number;
  readonly ascent: number;
  readonly descent: number;
  readonly left: number;
}

export interface TextLayout {
  readonly text: string;
  readonly position: Point;
  readonly fontSize: number;
  readonly bold: boolean;
  readonly color: string;
  readonly scaleX: number;
  readonly scaleY: number;
  readonly bounds: Bounds;
}

export interface LabelLayout {
  readonly stationId: string;
  readonly lines: readonly string[];
  readonly fontSize: number;
  readonly lineHeight: number;
  readonly position: Point;
  readonly rotation: number;
  readonly scaleX: number;
  readonly scaleY: number;
  readonly bounds: Bounds;
  /** Scaled, unrotated text rectangle in label-local SVG coordinates. */
  readonly localBounds?: Bounds;
  readonly rowOffsetY?: readonly number[];
  readonly side?: 'above' | 'below';
}

export interface MarkerLayout {
  readonly stationId: string;
  readonly kind: 'connection' | 'icon';
  readonly id: string;
  readonly center: Point;
  readonly size: number;
  readonly scale: number;
  readonly color?: string;
  readonly label?: string;
  readonly shortLabel?: string;
  readonly asset?: string;
  readonly width?: number;
}

export interface RoutePath {
  readonly id: string;
  readonly color: string;
  readonly points: readonly Point[];
  readonly shared?: boolean;
}

export interface LinearLayout {
  readonly width: number;
  readonly height: number;
  readonly baseline: Point;
  readonly lineStart: Point;
  readonly lineEnd: Point;
  readonly stations: readonly Point[];
  readonly labels: readonly LabelLayout[];
  readonly markers: readonly MarkerLayout[];
  readonly title: TextLayout | undefined;
  readonly subtitle: TextLayout | undefined;
  readonly footer: TextLayout;
  readonly contentBounds: Bounds;
  readonly lineStroke: number;
  readonly stationRadius: number;
  readonly stationStroke: number;
  readonly routePaths?: readonly RoutePath[];
  readonly stationIds?: readonly string[];
  readonly footerVisible?: boolean;
}

export interface TextMeasurer {
  measure(text: string, fontSize: number, bold?: boolean): TextMetrics;
}

export interface LayoutOptions {
  readonly availableIcons?: ReadonlySet<string>;
  readonly iconClearance?: number;
  readonly markerSide?: 'above' | 'below';
}
