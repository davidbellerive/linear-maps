import type { ResolvedLine } from '../data/types.js';
import type { Bounds, Point } from '../geometry/types.js';
import { unionBounds } from '../geometry/types.js';

export interface LinearLayoutConfig {
  readonly width: number; readonly minHeight: number; readonly paddingX: number; readonly baselineY: number;
  readonly lineStroke: number; readonly stationRadius: number; readonly stationStroke: number;
  readonly labelFontSize: number; readonly labelLineHeight: number; readonly labelClearance: number;
  readonly labelRotation: number; readonly labelXOffset: number; readonly labelYOffset: number;
  readonly connectionSize: number; readonly connectionGap: number; readonly connectionSpacing: number;
  readonly iconSize: number; readonly iconGapX: number; readonly iconGapY: number; readonly iconSpacing: number; readonly iconMaxPerRow: number;
  readonly titleFontSize: number; readonly titleTop: number; readonly subtitleFontSize: number; readonly subtitleTop: number;
  readonly footerFontSize: number; readonly footerBottom: number; readonly contentGap: number;
}
export interface TextMetrics { readonly width: number; readonly height: number; readonly ascent: number; readonly descent: number; readonly left: number }
export interface TextLayout { readonly text: string; readonly position: Point; readonly fontSize: number; readonly bold: boolean; readonly color: string; readonly scaleX: number; readonly scaleY: number; readonly bounds: Bounds }
export interface LabelLayout { readonly stationId: string; readonly lines: readonly string[]; readonly fontSize: number; readonly lineHeight: number; readonly position: Point; readonly rotation: number; readonly scaleX: number; readonly scaleY: number; readonly bounds: Bounds }
export interface MarkerLayout { readonly stationId: string; readonly kind: 'connection' | 'icon'; readonly id: string; readonly center: Point; readonly size: number; readonly scale: number; readonly color?: string; readonly label?: string; readonly shortLabel?: string; readonly asset?: string }
export interface LinearLayout {
  readonly width: number; readonly height: number; readonly baseline: Point; readonly lineStart: Point; readonly lineEnd: Point;
  readonly stations: readonly Point[]; readonly labels: readonly LabelLayout[]; readonly markers: readonly MarkerLayout[];
  readonly title: TextLayout | undefined; readonly subtitle: TextLayout | undefined; readonly footer: TextLayout; readonly contentBounds: Bounds;
  readonly lineStroke: number; readonly stationRadius: number; readonly stationStroke: number;
}
export interface TextMeasurer { measure(text: string, fontSize: number, bold?: boolean): TextMetrics }

export const defaultLinearConfig: LinearLayoutConfig = {
  width: 1500, minHeight: 263, paddingX: 95, baselineY: 228,
  lineStroke: 8, stationRadius: 10, stationStroke: 3,
  labelFontSize: 17, labelLineHeight: 20, labelClearance: 5,
  labelRotation: -75, labelXOffset: -9, labelYOffset: 0,
  connectionSize: 18, connectionGap: 6, connectionSpacing: 3,
  iconSize: 18, iconGapX: 4, iconGapY: 6, iconSpacing: 4, iconMaxPerRow: 3,
  titleFontSize: 44, titleTop: 7, subtitleFontSize: 18, subtitleTop: 59,
  footerFontSize: 14, footerBottom: 3, contentGap: 10,
};
const LABEL_SCALE_X = 0.9;
const LABEL_SCALE_Y = 0.75;
const TITLE_SCALE_X = 0.88;
const TITLE_SCALE_Y = 1.05;
const round = (value: number): number => Math.round(value * 100) / 100;
const clamp = (value: number, min: number, max: number): number => Math.max(min, Math.min(max, value));
function rotate(x: number, y: number, degrees: number): Point { const a = degrees * Math.PI / 180; return { x: x * Math.cos(a) - y * Math.sin(a), y: x * Math.sin(a) + y * Math.cos(a) }; }
function boxAt(m: TextMetrics, p: Point, sx = 1, sy = 1): Bounds { return { left: p.x + m.left * sx, top: p.y - m.ascent * sy, right: p.x + (m.left + m.width) * sx, bottom: p.y + (m.height - m.ascent) * sy }; }
function makeText(text: string, position: Point, fontSize: number, bold: boolean, color: string, measure: TextMeasurer, scaleX = 1, scaleY = 1): TextLayout { return { text, position, fontSize, bold, color, scaleX, scaleY, bounds: boxAt(measure.measure(text, fontSize, bold), position, scaleX, scaleY) }; }
function shifted(bounds: Bounds, dy: number): Bounds { return { ...bounds, top: bounds.top + dy, bottom: bounds.bottom + dy }; }
function labelBounds(lines: readonly string[], position: Point, rotation: number, measure: TextMeasurer, config: LinearLayoutConfig): Bounds {
  const boxes = lines.map((text, index) => boxAt(measure.measure(text, config.labelFontSize), { x: position.x, y: position.y + index * config.labelLineHeight * LABEL_SCALE_Y }, LABEL_SCALE_X, LABEL_SCALE_Y));
  const local = unionBounds(boxes.map((b) => ({ left: b.left - position.x, top: b.top - position.y, right: b.right - position.x, bottom: b.bottom - position.y })))!;
  const corners = [rotate(local.left, local.top, rotation), rotate(local.right, local.top, rotation), rotate(local.right, local.bottom, rotation), rotate(local.left, local.bottom, rotation)];
  return { left: position.x + Math.min(...corners.map((p) => p.x)), top: position.y + Math.min(...corners.map((p) => p.y)), right: position.x + Math.max(...corners.map((p) => p.x)), bottom: position.y + Math.max(...corners.map((p) => p.y)) };
}

/** Pure layout in SVG coordinates (Y increases downwards). */
export function calculateLinearLayout(line: ResolvedLine, measure: TextMeasurer, config: LinearLayoutConfig = defaultLinearConfig): LinearLayout {
  if (line.stations.length < 2) throw new Error(`Line '${line.id}' requires at least two stations`);
  const p = line.presentation; const count = line.stations.length; const left = config.paddingX; const right = config.width - config.paddingX;
  if (right - left < 200) throw new Error(`Line '${line.id}' has insufficient horizontal space`);
  const stations = Array.from({ length: count }, (_, i) => ({ x: left + i * (right - left) / (count - 1), y: config.baselineY }));
  const labels: LabelLayout[] = line.stations.map((station, i) => {
    const lines = station.overrides.labels ?? station.labels; if (!lines.length) throw new Error(`Station '${station.id}' has no labels`);
    const rotation = station.overrides.rotation ?? p.labelRotation ?? (p.labelMode === 'vertical' ? 90 : p.labelMode === 'horizontal' ? 0 : config.labelRotation + (p.labelTilt ?? 0));
    const position = { x: stations[i]!.x + config.labelXOffset + (p.labelXOffset ?? 0) + (station.overrides.xOffset ?? 0), y: config.baselineY - config.stationRadius - config.labelClearance + config.labelYOffset + (p.labelYOffset ?? 0) + (station.overrides.yOffset ?? 0) };
    return { stationId: station.id, lines, fontSize: config.labelFontSize, lineHeight: config.labelLineHeight, position, rotation, scaleX: LABEL_SCALE_X, scaleY: LABEL_SCALE_Y, bounds: labelBounds(lines, position, rotation, measure, config) };
  });
  // Keep the reference station geometry. Only move a terminal if a genuinely
  // exceptional label would otherwise leave the canvas.
  const firstShift = Math.max(0, 12 - labels[0]!.bounds.left); const lastShift = Math.max(0, labels[count - 1]!.bounds.right - (config.width - 12));
  const adjusted = stations.map((point, i) => ({ ...point, x: i === 0 ? point.x + firstShift : i === count - 1 ? point.x - lastShift : point.x }));
  const finalLabels = labels.map((label, i) => { const dx = adjusted[i]!.x - stations[i]!.x; return { ...label, position: { x: label.position.x + dx, y: label.position.y }, bounds: { ...label.bounds, left: label.bounds.left + dx, right: label.bounds.right + dx } }; });
  const markers: MarkerLayout[] = [];
  for (const [i, station] of line.stations.entries()) {
    const x = adjusted[i]!.x; const connections = p.showConnections === false ? [] : station.connections.filter((id) => id !== line.id);
    connections.forEach((id, j) => { const definition = line.network[id]; if (!definition) throw new Error(`Unknown connection '${id}'`); const y = config.baselineY + config.stationRadius + config.connectionGap + j * (config.connectionSize + config.connectionSpacing) + config.connectionSize / 2; markers.push({ stationId: station.id, kind: 'connection', id, center: { x, y: round(y) }, size: config.connectionSize, scale: 1, color: definition.color, label: definition.label, ...(definition.short_label ? { shortLabel: definition.short_label } : {}) }); });
    const connectionBottom = connections.length ? config.baselineY + config.stationRadius + config.connectionGap + connections.length * config.connectionSize + (connections.length - 1) * config.connectionSpacing : config.baselineY + config.stationRadius;
    const rows: { icons: typeof station.icons; width: number; height: number }[] = []; if (p.showIcons !== false) for (let start = 0; start < station.icons.length; start += config.iconMaxPerRow) { const icons = station.icons.slice(start, start + config.iconMaxPerRow); const sizes = icons.map((icon) => config.iconSize * clamp(icon.scale, .5, 3)); rows.push({ icons, width: sizes.reduce((a, b) => a + b, 0) + (icons.length - 1) * config.iconGapX, height: Math.max(...sizes) }); }
    let rowY = connectionBottom + config.iconGapY;
    for (const row of rows) { let offset = x - row.width / 2; for (const icon of row.icons) { const scale = clamp(icon.scale, .5, 3); const size = config.iconSize * scale; markers.push({ stationId: station.id, kind: 'icon', id: icon.key, center: { x: round(offset + size / 2), y: round(rowY + size / 2) }, size, scale, asset: icon.key }); offset += size + config.iconGapX; } rowY += row.height + config.iconSpacing; }
  }
  const titleText = p.titleTemplate?.replaceAll('{name}', line.name).replaceAll('{years}', line.years) ?? line.name;
  const subtitleText = p.subtitleTemplate?.replaceAll('{system}', line.system).replaceAll('{region}', line.region).replaceAll('{years}', line.years) ?? `${line.system} • ${line.region}${line.years ? ` • ${line.years}` : ''}`;
  const footerText = p.footerText ?? 'Rail Fans Canada — 2026';
  const title = p.showTitle === false ? undefined : makeText(titleText, { x: 14, y: config.titleTop + config.titleFontSize }, config.titleFontSize, true, '#000000', measure, TITLE_SCALE_X, TITLE_SCALE_Y);
  const subtitle = p.showSubtitle === false ? undefined : makeText(subtitleText, { x: 14, y: config.subtitleTop + config.subtitleFontSize }, config.subtitleFontSize, false, '#5A5A5A', measure);
  const fm = measure.measure(footerText, config.footerFontSize); const footer: TextLayout = { text: footerText, position: { x: (config.width - fm.width) / 2, y: config.minHeight - config.footerBottom }, fontSize: config.footerFontSize, bold: false, color: '#9B9B9B', scaleX: 1, scaleY: 1, bounds: { left: (config.width - fm.width) / 2, top: config.minHeight - config.footerBottom - fm.height, right: (config.width + fm.width) / 2, bottom: config.minHeight - config.footerBottom } };
  const contentAt = (dy: number): Bounds => unionBounds([
    ...finalLabels.map((l) => shifted(l.bounds, dy)),
    ...markers.map((m) => shifted({ left: m.center.x - m.size / 2, top: m.center.y - m.size / 2, right: m.center.x + m.size / 2, bottom: m.center.y + m.size / 2 }, dy)),
    ...adjusted.map((point) => ({ left: point.x - config.stationRadius - config.stationStroke / 2, top: point.y + dy - config.stationRadius - config.stationStroke / 2, right: point.x + config.stationRadius + config.stationStroke / 2, bottom: point.y + dy + config.stationRadius + config.stationStroke / 2 })),
    { left: left - config.lineStroke / 2, top: config.baselineY + dy - config.lineStroke / 2, right: right + config.lineStroke / 2, bottom: config.baselineY + dy + config.lineStroke / 2 },
  ])!;
  const provisional = contentAt(0); const headerBottom = Math.max(title?.bounds.bottom ?? 0, subtitle?.bounds.bottom ?? 0);
  const dy = Math.max(0, headerBottom + config.contentGap - provisional.top);
  const height = Math.ceil(Math.max(config.minHeight, provisional.bottom + dy + config.contentGap + fm.height + config.footerBottom));
  const finalFooter: TextLayout = { ...footer, position: { x: footer.position.x, y: height - config.footerBottom }, bounds: { ...footer.bounds, top: height - config.footerBottom - fm.height, bottom: height - config.footerBottom } };
  return { width: config.width, height, baseline: { x: left, y: config.baselineY + dy }, lineStart: { x: left, y: config.baselineY + dy }, lineEnd: { x: right, y: config.baselineY + dy }, stations: adjusted.map((point) => ({ x: point.x, y: point.y + dy })), labels: finalLabels.map((l) => ({ ...l, position: { x: l.position.x, y: l.position.y + dy }, bounds: shifted(l.bounds, dy) })), markers: markers.map((m) => ({ ...m, center: { x: m.center.x, y: m.center.y + dy } })), title, subtitle, footer: finalFooter, contentBounds: contentAt(dy), lineStroke: config.lineStroke, stationRadius: config.stationRadius, stationStroke: config.stationStroke };
}
