import { escapeXml, formatNumber } from '../../core/svg.js';
import type { LabelLayout, LinearLayout, MarkerLayout, TextLayout } from '../../layout/types.js';
import type { IconAsset } from '../../assets/icons.js';
import type { FontLibrary } from './fonts.js';

export interface SvgRenderOptions {
  readonly title: string;
  readonly lineColor: string;
  readonly icons?: ReadonlyMap<string, IconAsset>;
}

function textPath(layout: TextLayout, fonts: FontLibrary): string {
  const outline = fonts.outline(layout.text, layout.fontSize, layout.bold, layout.position.x, layout.position.y);
  const transform = `translate(${formatNumber(layout.position.x)} ${formatNumber(layout.position.y)}) scale(${formatNumber(layout.scaleX)} ${formatNumber(layout.scaleY)}) translate(${formatNumber(-layout.position.x)} ${formatNumber(-layout.position.y)})`;
  return `<g transform="${transform}"><path fill="${layout.color}" d="${outline.path.toPathData(2)}"><title>${escapeXml(layout.text)}</title></path></g>`;
}

function labelPath(label: LabelLayout, fonts: FontLibrary): string {
  const paths = label.lines.map((text, index) => {
    const y = label.position.y + (label.rowOffsetY?.[index] ?? index * label.lineHeight * label.scaleY);
    const outline = fonts.outline(text, label.fontSize, false, label.position.x, y);
    return `<path fill="#000000" d="${outline.path.toPathData(2)}"><title>${escapeXml(text)}</title></path>`;
  });
  const transform = `translate(${formatNumber(label.position.x)} ${formatNumber(label.position.y)}) rotate(${formatNumber(label.rotation)}) scale(${formatNumber(label.scaleX)} ${formatNumber(label.scaleY)}) translate(${formatNumber(-label.position.x)} ${formatNumber(-label.position.y)})`;
  return `<g transform="${transform}">${paths.join('')}</g>`;
}

function connectionMarker(marker: MarkerLayout, fonts: FontLibrary): string {
  const radius = marker.size / 2;
  const circle = marker.shortLabel !== undefined && marker.shortLabel.length <= 2;
  const label = circle ? marker.shortLabel! : marker.label ?? marker.id;
  const metrics = fonts.measure(label, 9);
  const width = marker.width ?? (circle ? marker.size : Math.max(marker.size, metrics.width + 10));
  const x = marker.center.x - width / 2;
  const y = marker.center.y - radius;
  const shape = circle
    ? `<circle cx="${formatNumber(marker.center.x)}" cy="${formatNumber(marker.center.y)}" r="${formatNumber(radius)}" fill="${marker.color ?? '#888888'}"/>`
    : `<rect x="${formatNumber(x)}" y="${formatNumber(y)}" width="${formatNumber(width)}" height="${formatNumber(marker.size)}" rx="${formatNumber(radius / 2)}" fill="${marker.color ?? '#888888'}"/>`;
  const outline = fonts.outline(label, 9, false, marker.center.x - metrics.width / 2, marker.center.y + metrics.height / 2 - metrics.descent);
  return `<g>${shape}<path fill="#FFFFFF" d="${outline.path.toPathData(2)}"><title>${escapeXml(label)}</title></path></g>`;
}

function iconMarker(marker: MarkerLayout, icons: ReadonlyMap<string, IconAsset>): string | undefined {
  const asset = icons.get(marker.id);
  if (!asset) return undefined;
  const size = marker.size;
  const x = marker.center.x - size / 2;
  const y = marker.center.y - size / 2;
  const data = `data:${asset.contentType};base64,${asset.data.toString('base64')}`;
  return `<image href="${data}" x="${formatNumber(x)}" y="${formatNumber(y)}" width="${formatNumber(size)}" height="${formatNumber(size)}"><title>${escapeXml(asset.source)}</title></image>`;
}

export function renderSvg(layout: LinearLayout, fonts: FontLibrary, options: SvgRenderOptions): string {
  const parts = [
    '<?xml version="1.0" encoding="UTF-8"?>',
    `<svg xmlns="http://www.w3.org/2000/svg" width="${layout.width}" height="${layout.height}" viewBox="0 0 ${layout.width} ${layout.height}" role="img" aria-labelledby="map-title">`,
    `<title id="map-title">${escapeXml(options.title)}</title>`,
    '<rect width="100%" height="100%" fill="#FFFFFF"/>',
  ];
  if (layout.title) parts.push(textPath(layout.title, fonts));
  if (layout.subtitle) parts.push(textPath(layout.subtitle, fonts));
  if (layout.routePaths?.length) {
    for (const route of layout.routePaths) {
      const data = route.points.map((point, index) => `${index ? 'L' : 'M'} ${formatNumber(point.x)} ${formatNumber(point.y)}`).join(' ');
      parts.push(`<path d="${data}" fill="none" stroke="${route.color}" stroke-width="${layout.lineStroke}" stroke-linecap="round" stroke-linejoin="round"><title>${escapeXml(route.id)}</title></path>`);
    }
  } else {
    parts.push(`<line x1="${formatNumber(layout.lineStart.x)}" y1="${formatNumber(layout.lineStart.y)}" x2="${formatNumber(layout.lineEnd.x)}" y2="${formatNumber(layout.lineEnd.y)}" stroke="${options.lineColor}" stroke-width="${layout.lineStroke}" stroke-linecap="round"/>`);
  }
  layout.stations.forEach((station, index) => {
    const id = layout.stationIds?.[index];
    parts.push(`<circle cx="${formatNumber(station.x)}" cy="${formatNumber(station.y)}" r="${layout.stationRadius}" fill="#FFFFFF" stroke="#000000" stroke-width="${layout.stationStroke}"><title>Station ${id ?? index + 1}</title></circle>`);
  });
  layout.labels.forEach((label) => parts.push(labelPath(label, fonts)));
  for (const marker of layout.markers) {
    if (marker.kind === 'connection') parts.push(connectionMarker(marker, fonts));
    else {
      const icon = iconMarker(marker, options.icons ?? new Map());
      if (icon) parts.push(icon);
    }
  }
  if (layout.footerVisible !== false) parts.push(textPath(layout.footer, fonts));
  parts.push('</svg>');
  return `${parts.join('\n')}\n`;
}
