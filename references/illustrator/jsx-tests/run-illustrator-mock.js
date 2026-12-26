#!/usr/bin/env node
/* eslint-env node */
'use strict';

const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const root = path.resolve(__dirname, '..');
const state = { documents: 0, exports: [], alerts: [], frames: 0, failExport: false, closed: 0 };

class MockFile {
  constructor(fsName) {
    this.fsName = fsName;
    this.name = path.basename(fsName);
    this.parent = new MockFolder(path.dirname(fsName));
    this.encoding = 'UTF-8';
  }
  get exists() { return fs.existsSync(this.fsName); }
  open() { return this.exists; }
  read() { return fs.readFileSync(this.fsName, 'utf8'); }
  close() {}
}
class MockFolder {
  constructor(fsName) {
    this.fsName = fsName;
    this.name = path.basename(fsName);
    const parentPath = path.dirname(fsName);
    this.parent = parentPath === fsName ? null : new MockFolder(parentPath);
    this.exists = fs.existsSync(fsName);
  }
  getFiles(predicate) {
    if (!this.exists) return [];
    return fs.readdirSync(this.fsName, { withFileTypes: true })
      .map(entry => entry.isDirectory() ? new MockFolder(path.join(this.fsName, entry.name)) : new MockFile(path.join(this.fsName, entry.name)))
      .filter(predicate);
  }
  create() { fs.mkdirSync(this.fsName, { recursive: true }); this.exists = true; return true; }
}
MockFolder.selectDialog = () => null;
MockFile.openDialog = () => null;

function item(bounds) {
  return {
    geometricBounds: bounds || [0, 100, 100, 0],
    name: '',
    left: 0,
    top: 0,
    hidden: false,
    remove() {
      this.removed = true;
      // The mock document owns the collection; remove the matching entry.
      for (const key of ['textFrames', 'pathItems', 'placedItems', 'groupItems']) {
        if (this.owner && this.owner[key] && this.owner[key].indexOf(this) !== -1) {
          this.owner[key].splice(this.owner[key].indexOf(this), 1);
        }
      }
    },
    duplicate() { return item(this.geometricBounds); },
    createOutline() { return item(this.geometricBounds); },
    zOrder() {},
    rotate() {},
    resize() {},
    embed() {},
    setEntirePath(points) { this.points = points; }
  };
}
function collection(factory) {
  const values = [];
  values.add = (...args) => { const value = factory(...args); values.push(value); return value; };
  values.remove = function (index) { values.splice(index, 1); };
  values.rectangle = (...args) => { const value = item([0, args[0], args[2], 0]); values.push(value); return value; };
  values.ellipse = (...args) => { const value = item([args[1], args[0], args[1] + args[2], args[0] - args[3]]); values.push(value); return value; };
  values.roundedRectangle = (...args) => { const value = item([args[1], args[0], args[1] + args[2], args[0] - args[3]]); values.push(value); return value; };
  return values;
}
function textFrame() {
  const frame = item([0, 100, 100, 80]);
  frame.textRange = { characterAttributes: {}, paragraphAttributes: {} };
  frame.contents = '';
  Object.defineProperty(frame, 'contents', {
    get() { return this._contents || ''; },
    set(value) { this._contents = value; this.geometricBounds = [0, 100, Math.max(100, value.length * 10), 80]; }
  });
  state.frames++;
  return frame;
}
function document() {
  const doc = {
    artboards: [{ artboardRect: [0, 300, 1500, 0] }],
    pathItems: collection(() => item()),
    placedItems: collection(() => item([0, 100, 20, 80])),
    groupItems: collection(() => item()),
    textFrames: collection(textFrame),
    exportFile(file) {
      if (state.failExport) throw new Error('Injected export failure');
      state.exports.push(file.fsName);
      fs.mkdirSync(path.dirname(file.fsName), { recursive: true });
      fs.writeFileSync(file.fsName, '<svg xmlns="http://www.w3.org/2000/svg"/>');
    },
    close() { this.closed = true; state.closed++; }
  };
  for (const key of ['pathItems', 'placedItems', 'groupItems', 'textFrames']) {
    for (const entry of doc[key]) entry.owner = doc;
  }
  const originalAdd = doc.textFrames.add;
  doc.textFrames.add = (...args) => {
    const frame = originalAdd(...args);
    frame.owner = doc;
    return frame;
  };
  for (const key of ['pathItems', 'placedItems', 'groupItems']) {
    const original = doc[key].add;
    doc[key].add = (...args) => {
      const entry = original(...args);
      entry.owner = doc;
      return entry;
    };
  }
  state.documents++;
  return doc;
}

const context = vm.createContext({
  console,
  File: (function () {
    function CallableFile(fsName) { return new MockFile(fsName); }
    CallableFile.prototype = MockFile.prototype;
    CallableFile.openDialog = MockFile.openDialog;
    return CallableFile;
  })(),
  Folder: (function () {
    function CallableFolder(fsName) { return new MockFolder(fsName); }
    CallableFolder.prototype = MockFolder.prototype;
    CallableFolder.selectDialog = MockFolder.selectDialog;
    return CallableFolder;
  })(),
  RGBColor: function () {},
  app: {
    documents: { add: document },
    textFonts: { getByName(name) { if (name === 'Missing') throw new Error('missing'); return { name }; } },
    redraw() {}
  },
  $: { fileName: path.join(root, 'linear.jsx') },
  alert(message) { state.alerts.push(message); },
  DocumentColorSpace: { RGB: 'RGB' },
  RulerUnits: { Pixels: 'Pixels' },
  ZOrderMethod: { SENDTOBACK: 'back' },
  Justification: { CENTER: 'center', LEFT: 'left' },
  StrokeCap: { ROUNDENDCAP: 'round' },
  SaveOptions: { DONOTSAVECHANGES: 'discard' },
  ExportOptionsSVG: function () {},
  SVGFontSubsetting: { GLYPHSUSED: 'glyphs' },
  SVGCSSPropertyLocation: { PRESENTATIONATTRIBUTES: 'attributes' },
  ExportType: { SVG: 'svg' }
});
vm.runInContext('var LinearMaps = {};', context);
for (const file of ['01-core.jsx', '02-data.jsx', '03-layout.jsx', '04-illustrator.jsx', '05-app.jsx']) {
  vm.runInContext(fs.readFileSync(path.join(root, 'src', file), 'utf8'), context, { filename: file });
}

// Keep the test output out of the repository's real rfc-maps directory.
const configPath = path.join(root, 'linear-config.json');
const config = JSON.parse(fs.readFileSync(configPath, 'utf8'));
config.EXPORT_DESTINATION_FOLDER = path.join('/tmp', 'linear-maps-mock-export');
config.CLOSE_AFTER_EXPORT = true;
fs.writeFileSync('/tmp/linear-maps-test-config.json', JSON.stringify(config));

// buildConfig uses the root config by design; use a temporary root with the
// same source tree and a test-only output setting.
const tempRoot = '/tmp/linear-maps-mock-root';
fs.rmSync(tempRoot, { recursive: true, force: true });
fs.mkdirSync(tempRoot, { recursive: true });
fs.cpSync(path.join(root, 'src'), path.join(tempRoot, 'src'), { recursive: true });
fs.cpSync(path.join(root, 'lines'), path.join(tempRoot, 'lines'), { recursive: true });
fs.writeFileSync(path.join(tempRoot, 'linear-config.json'), JSON.stringify(config));
context.$.fileName = path.join(tempRoot, 'linear.jsx');
context.LinearMaps.rootFolder = new MockFolder(tempRoot);

context.LinearMaps.app.run();
assert.strictEqual(state.documents, 23, 'one document should be created per line');
assert.strictEqual(state.exports.length, 23, 'one SVG should be exported per line');
assert.strictEqual(state.alerts.length, 1);
assert.ok(state.alerts[0].includes('Generated 23 diagram(s) from JSON.'), state.alerts[0]);
assert.ok(!state.alerts[0].includes('could not be generated'), state.alerts[0]);
console.log('PASS Illustrator mock generated and exported all 23 maps.');
assert.strictEqual(state.closed, 23, 'each mock document should be closed after export');
console.log('PASS', state.frames, 'text frames were created by the mocked renderer.');
console.log('PASS', state.closed, 'mock documents were closed after export.');
console.log('NOTE: This is an API orchestration test, not a visual Illustrator render.');
