import type { ResolvedLine, ResolvedStation } from '../data/types.js';
import type { Point } from '../geometry/types.js';
import type { LabelLayout, LinearLayoutConfig, MarkerLayout, LayoutOptions } from './types.js';

const clamp = (value: number, min: number, max: number): number => Math.max(min, Math.min(max, value));
const round = (value: number): number => Math.round(value * 100) / 100;

function iconScale(icon: { scale: number }, config: LinearLayoutConfig): number {
  return config.iconBaseScale * clamp(icon.scale, config.iconMinScale, config.iconMaxScale);
}

function connectionMarkers(
  station: ResolvedStation,
  point: Point,
  line: ResolvedLine,
  config: LinearLayoutConfig,
  firstY: number,
  direction: 1 | -1,
): MarkerLayout[] {
  const connections = line.presentation.showConnections === false
    ? []
    : station.connections.filter((id) => id !== line.id);
  return connections.map((id, index) => {
    const definition = line.network[id];
    if (!definition) throw new Error(`Unknown connection '${id}'`);
    const width = definition.short_label && definition.short_label.length <= 2
      ? config.connectionSize
      : Math.max(config.connectionSize, definition.label.length * 5 + 10);
    return {
      stationId: station.id,
      kind: 'connection' as const,
      id,
      center: {
        x: point.x,
        y: round(firstY + direction * (index * (config.connectionSize + config.connectionSpacing) + config.connectionSize / 2)),
      },
      size: config.connectionSize,
      width,
      scale: 1,
      color: definition.color,
      label: definition.label,
      ...(definition.short_label ? { shortLabel: definition.short_label } : {}),
    };
  });
}

function iconRows(station: ResolvedStation, line: ResolvedLine, config: LinearLayoutConfig, options: LayoutOptions) {
  const available = options.availableIcons;
  const icons = line.presentation.showIcons === false
    ? []
    : station.icons.filter((icon) => !available || available.has(icon.key));
  const rows: { icons: typeof icons; width: number; height: number }[] = [];
  for (let start = 0; start < icons.length; start += config.iconMaxPerRow) {
    const rowIcons = icons.slice(start, start + config.iconMaxPerRow);
    const sizes = rowIcons.map((icon) => config.iconSize * iconScale(icon, config));
    rows.push({
      icons: rowIcons,
      width: sizes.reduce((sum, size) => sum + size, 0) + (rowIcons.length - 1) * config.iconGapX,
      height: Math.max(...sizes),
    });
  }
  return rows;
}

export function layoutStationMarkers(
  station: ResolvedStation,
  point: Point,
  label: LabelLayout,
  line: ResolvedLine,
  config: LinearLayoutConfig,
  options: LayoutOptions = {},
): MarkerLayout[] {
  const side = options.markerSide ?? 'below';
  const connections = line.presentation.showConnections === false
    ? []
    : station.connections.filter((id) => id !== line.id);
  const markers: MarkerLayout[] = [];
  const rows = iconRows(station, line, config, options);

  if (side === 'below') {
    const firstY = label.side === 'below'
      ? Math.max(point.y + config.stationRadius + config.connectionGap, label.bounds.bottom + config.connectionGap)
      : point.y + config.stationRadius + config.connectionGap;
    markers.push(...connectionMarkers(station, point, line, config, firstY, 1));
    const connectionBottom = connections.length
      ? firstY + connections.length * config.connectionSize + (connections.length - 1) * config.connectionSpacing
      : Math.max(point.y + config.stationRadius, label.side === 'below' ? label.bounds.bottom : point.y + config.stationRadius);
    let rowY = connectionBottom + config.iconYOffset + (options.iconClearance ?? 0);
    for (const row of rows) {
      let offset = point.x - row.width / 2;
      for (const icon of row.icons) {
        const scale = iconScale(icon, config);
        const size = config.iconSize * scale;
        markers.push({
          stationId: station.id,
          kind: 'icon',
          id: icon.key,
          center: { x: round(offset + size / 2), y: round(rowY + size / 2) },
          size,
          scale,
          asset: icon.key,
        });
        offset += size + config.iconGapX;
      }
      rowY += row.height + config.iconSpacing;
    }
    return markers;
  }

  const anchor = label.side === 'above'
    ? label.bounds.top - config.connectionGap
    : point.y - config.stationRadius - config.connectionGap;
  markers.push(...connectionMarkers(station, point, line, config, anchor, -1));
  const connectionTop = connections.length
    ? anchor - connections.length * config.connectionSize - (connections.length - 1) * config.connectionSpacing
    : (label.side === 'above' ? label.bounds.top : point.y - config.stationRadius);
  let rowBottom = connectionTop - config.iconYOffset - (options.iconClearance ?? 0);
  for (const row of rows) {
    let offset = point.x - row.width / 2;
    const rowCenter = rowBottom - row.height / 2;
    for (const icon of row.icons) {
      const scale = iconScale(icon, config);
      const size = config.iconSize * scale;
      markers.push({
        stationId: station.id,
        kind: 'icon',
        id: icon.key,
        center: { x: round(offset + size / 2), y: round(rowCenter) },
        size,
        scale,
        asset: icon.key,
      });
      offset += size + config.iconGapX;
    }
    rowBottom -= row.height + config.iconSpacing;
  }
  return markers;
}
