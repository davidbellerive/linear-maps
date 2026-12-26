#!/usr/bin/env node
'use strict';

const assert = require('assert');
const path = require('path');
const {
  loadModules, createContext, fixtureRoot, writeJson, makeFileSystem, plain
} = require('./helpers');

const fs = require('fs');
const filesystem = makeFileSystem();
const context = createContext({ File: filesystem.File, Folder: filesystem.Folder });
const { core, data } = loadModules(context);
let passed = 0;

function test(name, fn) {
  fn();
  passed++;
  console.log('PASS', name);
}
function fixture() {
  const root = fixtureRoot();
  filesystem.folders.set(root, true);
  writeJson(root, 'lines/demo/stations.json', {
    system: 'Demo', region: 'Test', network: {
      line1: { label: 'Line 1', color: '#112233' },
      line2: { label: 'Line 2', short_label: '2', color: '#445566' }
    },
    stations: {
      alpha: { label: 'Alpha', label2: 'Alpha bis', connections: ['line1', 'line2'], icons: ['bus', { key: 'via', scale: 1.5 }] },
      beta: { label: 'Beta', connections: ['line1'] },
      constructor: { label: 'Prototype-safe station' }
    }
  });
  writeJson(root, 'lines/demo/line.json', {
    id: 'line1', line_name: 'Demo line', years: '2026', color: '#AABBCC',
    stations: ['alpha', 'beta', 'constructor']
  });
  return root;
}

test('loader resolves shared stations, multiline labels, icons, and connections', () => {
  const root = fixture();
  const result = data.discoverLines(filesystem.Folder(path.join(root, 'lines')));
  assert.strictEqual(result.lines.length, 1);
  const line = result.lines[0];
  assert.deepStrictEqual(plain(line.stations[0].labels), ['Alpha', 'Alpha bis']);
  assert.deepStrictEqual(plain(line.stations[0].icons), [{ key: 'bus', scale: 1 }, { key: 'via', scale: 1.5 }]);
  assert.strictEqual(line.stations[2].label, undefined);
  assert.deepStrictEqual(plain(line.stations[2].labels), ['Prototype-safe station']);
});

test('loader rejects missing station references with the source file', () => {
  const root = fixture();
  writeJson(root, 'lines/demo/line.json', { id: 'line1', line_name: 'Bad', color: '#AABBCC', stations: ['alpha', 'missing'] });
  assert.throws(() => data.discoverLines(filesystem.Folder(path.join(root, 'lines'))), /missing[\s\S]*line\.json/);
});

test('loader rejects unknown connections instead of silently dropping them', () => {
  const root = fixture();
  writeJson(root, 'lines/demo/stations.json', {
    system: 'Demo', region: 'Test', network: { line1: { label: 'One', color: '#112233' } },
    stations: { alpha: { label: 'Alpha', connections: ['unknown'] }, beta: { label: 'Beta' } }
  });
  writeJson(root, 'lines/demo/line.json', { id: 'line1', line_name: 'Bad', color: '#AABBCC', stations: ['alpha', 'beta'] });
  assert.throws(() => data.discoverLines(filesystem.Folder(path.join(root, 'lines'))), /Unknown connection 'unknown'[\s\S]*line\.json/);
});

test('loader rejects malformed labels and icon scales', () => {
  const root = fixture();
  writeJson(root, 'lines/demo/stations.json', {
    system: 'Demo', region: 'Test', stations: { alpha: { label: 'Alpha', icons: [{ key: 'bus', scale: -1 }] }, beta: { label: 'Beta' } }
  });
  writeJson(root, 'lines/demo/line.json', { id: 'line1', line_name: 'Bad', color: '#AABBCC', stations: ['alpha', 'beta'] });
  assert.throws(() => data.discoverLines(filesystem.Folder(path.join(root, 'lines'))), /scale must be a positive number/);
});

test('JSON parser rejects prototype mutation and preserves constructor keys', () => {
  assert.throws(() => core.parseJSON('{"__proto__":{"polluted":true}}'), /__proto__/);
  const value = core.parseJSON('{"constructor":{"label":"safe"}}');
  assert.strictEqual(value.constructor.label, 'safe');
  assert.strictEqual(core.getMapValue(value, 'toString'), undefined);
});

console.log(`\n${passed} data tests passed.`);
