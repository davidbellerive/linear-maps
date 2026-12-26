#!/usr/bin/env node
/* eslint-env node */
'use strict';

const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const root = path.resolve(__dirname, '..');
const context = vm.createContext({ console });
vm.runInContext('var LinearMaps = {};', context);
for (const file of ['01-core.jsx', '02-data.jsx', '03-layout.jsx']) {
  vm.runInContext(fs.readFileSync(path.join(root, 'src', file), 'utf8'), context, { filename: file });
}

const { core, data, layout } = context.LinearMaps;
let passed = 0;

function test(name, fn) {
  try {
    fn();
    passed++;
    console.log('PASS', name);
  } catch (error) {
    console.error('FAIL', name);
    throw error;
  }
}

function config(overrides) {
  return Object.assign(core.clone(core.defaults), overrides || {});
}

function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

test('strict JSON parser handles nested values and Unicode escapes', () => {
  const value = core.parseJSON('{"a":[1,-2.5e2,true,false,null],"b":"Montr\\u00e9al"}');
  assert.deepStrictEqual(plain(value), { a: [1, -250, true, false, null], b: 'Montréal' });
});

test('strict JSON parser rejects eval, comments, trailing commas, and duplicate keys', () => {
  for (const source of [
    '({a: 1})', '{"a": 1,}', '{"a": 1 // comment\n}', '{"a": 1, "a": 2}', '{"a": 01}'
  ]) {
    assert.throws(() => core.parseJSON(source), /at character/);
  }
});

test('hex colors are normalized and converted', () => {
  assert.strictEqual(core.normalizeHex('d30f1d'), '#D30F1D');
  assert.deepStrictEqual(plain(core.hexToRgb255('#D30F1D')), { r: 211, g: 15, b: 29 });
  assert.throws(() => core.normalizeHex('red'), /Invalid HEX color/);
});

test('configuration defaults merge and unknown keys are reported', () => {
  const value = config({ H_PADDING: 123, LABEL_MODE: 'vertical' });
  core.validateConfig(value);
  assert.strictEqual(value.H_PADDING, 123);
  assert.strictEqual(layout.getLabelRotation(value), 90);
  assert.throws(() => core.validateConfig(config({ LABEL_MODE: 'diagonal' })), /LABEL_MODE/);
  assert.throws(() => core.validateConfig(config({ ICON_MAX_PER_ROW: 0 })), /ICON_MAX_PER_ROW/);
});

test('templates preserve empty years and provide all tokens', () => {
  const line = { system: 'TTC', region: 'Toronto', id: 'line2', name: 'Line 2', years: '' };
  assert.strictEqual(core.applyTemplate('{system}|{region}|{id}|{name}{years_paren}', line), 'TTC|Toronto|line2|Line 2');
  line.years = '1980';
  assert.strictEqual(core.applyTemplate('{years_paren}', line), ' (1980)');
});

test('station geometry is evenly spaced and terminal padding is capped', () => {
  const value = config({ ARTBOARD_WIDTH: 1000, H_PADDING: 100, PAD_MAX_EXTRA: 50 });
  const geometry = layout.computeLineGeometry(3, {
    first: { leftOverhang: 500 }, last: { rightOverhang: 500 }
  }, value);
  assert.strictEqual(geometry.left, 100);
  assert.strictEqual(geometry.right, 850);
  assert.strictEqual(geometry.spacing, 375);
  assert.deepStrictEqual(plain(geometry.positions), [100, 475, 850]);
});

test('connection filtering removes the current line and unknown IDs', () => {
  const value = config();
  const station = { connections: ['line1', 'line2', 'missing'] };
  const network = { line1: { label: 'One' }, line2: { label: 'Two' } };
  const connections = layout.getConnections(station, 'line1', network);
  assert.strictEqual(connections.length, 1);
  assert.strictEqual(connections[0].id, 'line2');
  assert.strictEqual(layout.getConnectionBlockHeight(station, 'line1', network, value), 18);
});

test('icon grid wraps, centers rows, and applies per-icon scale limits', () => {
  const value = config({ ICON_MAX_PER_ROW: 2, ICON_SIZE: 10, ICON_X_GAP: 2, ICON_Y_SPACING: 3, ICON_MIN_SCALE: 0.5, ICON_MAX_SCALE: 2 });
  const grid = layout.getIconGrid([
    { key: 'a', scale: 1 }, { key: 'b', scale: 2 }, { key: 'c', scale: 0.1 }
  ], value);
  assert.strictEqual(grid.rows.length, 2);
  assert.strictEqual(grid.rows[0].width, 32);
  assert.strictEqual(grid.rows[1].width, 5);
  assert.strictEqual(grid.rows[0][0].xOffset, -11);
  assert.strictEqual(grid.rows[0][1].xOffset, 6);
  assert.strictEqual(grid.rows[1][0].xOffset, 0);
  assert.strictEqual(grid.rows[1][0].scale, 0.5);
  assert.strictEqual(grid.height, 28);
});

test('marker origins account for connection and icon blocks', () => {
  const value = config({ BASELINE_Y: 35, STATION_RADIUS: 10, CONNECTION_Y_GAP: 6, CONNECTION_Y_SPACING: 3, ICON_Y_GAP: 6 });
  const station = { connections: ['line2'] };
  const origins = layout.getMarkerOrigins([station], 'line1', { line2: { label: 'Two', color: '#FFFFFF' } }, value, 35);
  assert.strictEqual(origins.dotBottomY, 25);
  assert.strictEqual(origins.connectionTopY, 19);
  assert.strictEqual(origins.connectionHeight, 18);
  assert.strictEqual(origins.iconTopY, -5);
});

test('artboard height includes title, footer, and content clearance', () => {
  const value = config();
  const height = layout.calculateArtboardHeight(100, value);
  const expected = Math.ceil(100 + layout.getTitleReserve(value) + value.MARKER_FOOTER_GAP + layout.getFooterHeight(value) + value.FOOTER_BOTTOM_MARGIN);
  assert.strictEqual(height, expected);
  assert.strictEqual(layout.calculateArtboardHeight(-1000, value), value.MIN_HEIGHT);
});

test('measured artboard layout clears footer, header, and minimum height', () => {
  const value = config({ ARTBOARD_HEIGHT: 200, MIN_HEIGHT: 220, FOOTER_BOTTOM_MARGIN: 15, MARKER_FOOTER_GAP: 20, TITLE_BAND_LINE_GAP: 10 });
  const content = { left: 0, top: 100, right: 100, bottom: -20 };
  const header = { left: 0, top: 180, right: 100, bottom: 150 };
  const footer = { left: 0, top: 25, right: 100, bottom: 10 };
  const result = layout.calculateArtboardLayout(content, header, footer, value, 200);
  assert.ok(result.height >= value.MIN_HEIGHT);
  assert.strictEqual(result.footerBounds.bottom, value.FOOTER_BOTTOM_MARGIN);
  assert.ok(result.contentBounds.bottom >= result.footerBounds.top + value.MARKER_FOOTER_GAP);
  assert.ok(result.headerBounds.bottom >= result.contentBounds.top + value.TITLE_BAND_LINE_GAP);
  assert.ok(result.headerBounds.top <= result.height);
});

test('bounds helpers include stroke-visible extents and preserve Illustrator Y direction', () => {
  const bounds = layout.boundsOf({ visibleBounds: [-5, 100, 200, -10], geometricBounds: [0, 90, 195, 0] });
  assert.deepStrictEqual(plain(bounds), { left: -5, top: 100, right: 200, bottom: -10 });
  const union = layout.unionBounds(bounds, { left: 0, top: 120, right: 180, bottom: 0 });
  assert.deepStrictEqual(plain(union), { left: -5, top: 120, right: 200, bottom: -10 });
  assert.deepStrictEqual(plain(layout.offsetBounds(union, 5, -20)), { left: 0, top: 100, right: 205, bottom: -30 });
});

test('all migrated JSON files are valid and reference registered stations', () => {
  const linesRoot = path.join(root, 'lines');
  const systemFolders = fs.readdirSync(linesRoot, { withFileTypes: true }).filter(entry => entry.isDirectory());
  assert.strictEqual(systemFolders.length, 5);
  let lineCount = 0;
  let stationCount = 0;
  for (const folder of systemFolders) {
    const registry = JSON.parse(fs.readFileSync(path.join(linesRoot, folder.name, 'stations.json'), 'utf8'));
    assert.ok(registry.system && registry.region);
    stationCount += Object.keys(registry.stations).length;
    const files = fs.readdirSync(path.join(linesRoot, folder.name)).filter(name => name.endsWith('.json') && name !== 'stations.json');
    const ids = new Set();
    for (const file of files) {
      const line = JSON.parse(fs.readFileSync(path.join(linesRoot, folder.name, file), 'utf8'));
      assert.ok(line.id && line.line_name && /^#[0-9A-F]{6}$/.test(line.color));
      assert.ok(!ids.has(line.id), `duplicate line ID ${line.id}`);
      ids.add(line.id);
      assert.ok(line.stations.length >= 2);
      for (const id of line.stations) assert.ok(registry.stations[id], `${file}: missing ${id}`);
      lineCount++;
    }
  }
  assert.strictEqual(lineCount, 23);
  assert.ok(stationCount > 200);
});

console.log(`\n${passed} tests passed.`);
