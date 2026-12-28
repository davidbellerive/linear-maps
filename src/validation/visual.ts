import type { Bounds, Point } from '../geometry/types.js';
import {
  polygonDistance, polygonDistanceToPoint, routeDistanceToPolygon,
  rectanglePolygon, type Polygon,
} from '../geometry/collisions.js';
import { markerBounds } from '../layout/common.js';
import type { LabelLayout, LinearLayout } from '../layout/types.js';

export type VisualIssueKind =
  | 'label-route' | 'label-marker' | 'label-station'
  | 'marker-station' | 'marker-route' | 'canvas-overflow' | 'route-continuity';

export interface VisualIssue {
  readonly kind: VisualIssueKind;
  readonly element: string;
  readonly conflict: string;
  readonly location: Point;
  readonly message: string;
  readonly remedy: string;
}

const round = (value: number): number => Math.round(value * 100) / 100;
const location = (bounds: Bounds): Point => ({
  x: round((bounds.left + bounds.right) / 2), y: round((bounds.top + bounds.bottom) / 2),
});

export function labelPolygon(label: LabelLayout): Polygon {
  const local = label.localBounds ?? (label.rotation === 0 ? {
    left: label.bounds.left - label.position.x,
    right: label.bounds.right - label.position.x,
    top: label.bounds.top - label.position.y,
    bottom: label.bounds.bottom - label.position.y,
  } : label.bounds);
  const angle = label.rotation * Math.PI / 180;
  const cosine = Math.cos(angle);
  const sine = Math.sin(angle);
  return { points: [
    { x: local.left, y: local.top }, { x: local.right, y: local.top },
    { x: local.right, y: local.bottom }, { x: local.left, y: local.bottom },
  ].map((corner) => ({
    x: label.position.x + corner.x * cosine - corner.y * sine,
    y: label.position.y + corner.x * sine + corner.y * cosine,
  })) };
}

function insideCanvas(layout: LinearLayout, bounds: Bounds): boolean {
  return bounds.left >= -0.5 && bounds.top >= -0.5 && bounds.right <= layout.width + 0.5 && bounds.bottom <= layout.height + 0.5;
}

const labelName = (label: LabelLayout): string => `label:${label.stationId}`;
const markerName = (marker: LinearLayout['markers'][number]): string => `${marker.kind}:${marker.stationId}:${marker.id}`;

/** Inspect actual layout geometry, excluding intentional station connections. */
export function inspectVisualLayout(layout: LinearLayout): VisualIssue[] {
  const issues: VisualIssue[] = [];
  const routes = layout.routePaths ?? [{
    id: 'line', color: '#000000', points: [layout.lineStart, layout.lineEnd], shared: false,
  }];
  const labels = layout.labels.map((label) => ({ label, polygon: labelPolygon(label) }));
  const markers = layout.markers.map((marker) => ({ marker, bounds: markerBounds(marker), polygon: rectanglePolygon(markerBounds(marker)) }));
  const routeOccurrences = new Map<string, number>();
  for (const route of routes) {
    if (route.id.startsWith('trunk-')) continue;
    routeOccurrences.set(route.id, (routeOccurrences.get(route.id) ?? 0) + 1);
  }
  for (const [routeId, count] of routeOccurrences) {
    if (count < 2) continue;
    const route = routes.find((candidate) => candidate.id === routeId)!;
    issues.push({
      kind: 'route-continuity', element: `route:${routeId}`, conflict: 'disconnected-paths', location: route.points[0]!,
      message: `Route ${routeId} is split into ${count} disconnected SVG paths`,
      remedy: 'Keep each colored route as one continuous polyline through every station and shared-section transition.',
    });
  }

  for (const { label, polygon } of labels) {
    const name = labelName(label);
    for (const route of routes) {
      const distance = routeDistanceToPolygon(route.points, polygon.points);
      const clearance = layout.lineStroke / 2;
      if (distance < clearance) {
        issues.push({
          kind: 'label-route', element: name, conflict: `route:${route.id}`, location: location(label.bounds),
          message: `${name} is ${round(distance)} units from route ${route.id}; ${clearance} units are required`,
          remedy: `Move ${name} with presentation.labels.${label.stationId}.yOffset, change its side, or increase branch clearance in geometry.layout.`,
        });
      }
    }
    for (const { marker, bounds } of markers) {
      if (polygonDistance(polygon.points, rectanglePolygon(bounds).points) < 2) {
        issues.push({
          kind: 'label-marker', element: name, conflict: markerName(marker), location: location(label.bounds),
          message: `${name} intersects or nearly touches ${markerName(marker)}`,
          remedy: `Move ${name} or its markers; use label position and marker side controls rather than shrinking text.`,
        });
      }
    }
    layout.stations.forEach((station, stationIndex) => {
      const id = layout.stationIds?.[stationIndex] ?? String(stationIndex + 1);
      const distance = polygonDistanceToPoint(polygon.points, station);
      const radius = layout.stationRadius + layout.stationStroke / 2;
      if (distance < radius) {
        issues.push({
          kind: 'label-station', element: name, conflict: `station:${id}`, location: location(label.bounds),
          message: `${name} is too close to station ${id}`,
          remedy: `Move ${name} away from its marker or choose another label side.`,
        });
      }
    });
    if (!insideCanvas(layout, label.bounds)) {
      issues.push({ kind: 'canvas-overflow', element: name, conflict: 'canvas', location: location(label.bounds), message: `${name} extends beyond the canvas`, remedy: 'Increase canvas size or move the label inward.' });
    }
  }

  for (const { marker, bounds, polygon } of markers) {
    const name = markerName(marker);
    layout.stations.forEach((station, stationIndex) => {
      const id = layout.stationIds?.[stationIndex] ?? String(stationIndex + 1);
      if (id === marker.stationId) return;
      const distance = polygonDistanceToPoint(polygon.points, station);
      const radius = layout.stationRadius + layout.stationStroke / 2 + 2;
      if (distance < radius) {
        issues.push({ kind: 'marker-station', element: name, conflict: `station:${id}`, location: location(bounds), message: `${name} overlaps unrelated station ${id}`, remedy: 'Increase station spacing or move the marker with presentation controls.' });
      }
    });
    for (const route of routes) {
      const distance = routeDistanceToPolygon(route.points, polygon.points);
      if (distance < layout.lineStroke / 2) {
        issues.push({ kind: 'marker-route', element: name, conflict: `route:${route.id}`, location: location(bounds), message: `${name} intersects route ${route.id}`, remedy: 'Move the marker away from the route or adjust geometry lane clearance.' });
      }
    }
    if (!insideCanvas(layout, bounds)) {
      issues.push({ kind: 'canvas-overflow', element: name, conflict: 'canvas', location: location(bounds), message: `${name} extends beyond the canvas`, remedy: 'Increase canvas size or move the marker inward.' });
    }
  }
  return issues;
}

export function formatVisualIssues(issues: readonly VisualIssue[]): string {
  return issues.map((issue) => `${issue.kind}: ${issue.element} / ${issue.conflict} at (${issue.location.x}, ${issue.location.y})\n  ${issue.message}\n  Remedy: ${issue.remedy}`).join('\n');
}
