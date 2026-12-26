#!/usr/bin/env node
'use strict';

const fs = require('fs');
const os = require('os');
const path = require('path');
const vm = require('vm');

const repositoryRoot = path.resolve(__dirname, '..');

function loadModules(context, names) {
  vm.runInContext('var LinearMaps = {};', context);
  for (const name of names || ['01-core.jsx', '02-data.jsx', '03-layout.jsx']) {
    const file = path.join(repositoryRoot, 'src', name);
    vm.runInContext(fs.readFileSync(file, 'utf8'), context, { filename: name });
  }
  return context.LinearMaps;
}

function createContext(globals) {
  return vm.createContext(Object.assign({ console }, globals || {}));
}

function fixtureRoot() {
  return fs.mkdtempSync(path.join(os.tmpdir(), 'linear-maps-fixture-'));
}

function writeJson(root, relativePath, value) {
  const file = path.join(root, relativePath);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, JSON.stringify(value, null, 2) + '\n');
  return file;
}

function makeFileSystem() {
  const files = new Map();
  const folders = new Map();

  function normalize(fsName) {
    return path.resolve(fsName);
  }
  function fileObject(fsName) {
    const normalized = normalize(fsName);
    if (!files.has(normalized) && !folders.has(normalized) && !fs.existsSync(normalized)) {
      // Keep ExtendScript File/Folder objects lightweight and deterministic.
    }
    return new MockFile(normalized, files, folders);
  }
  function folderObject(fsName) {
    return new MockFolder(normalize(fsName), files, folders);
  }

  class MockFile {
    constructor(fsName, fileMap, folderMap) {
      this.fsName = fsName;
      this.name = path.basename(fsName);
      this.parent = folderObject(path.dirname(fsName));
      this.fileMap = fileMap;
      this.folderMap = folderMap;
      this.encoding = 'UTF-8';
    }
    get exists() { return this.fileMap.has(this.fsName) || fs.existsSync(this.fsName); }
    open() { return this.exists; }
    read() {
      if (this.fileMap.has(this.fsName)) return this.fileMap.get(this.fsName);
      return fs.readFileSync(this.fsName, 'utf8');
    }
    close() {}
  }
  class MockFolder {
    constructor(fsName, fileMap, folderMap) {
      this.fsName = fsName;
      this.name = path.basename(fsName);
      this.fileMap = fileMap;
      this.folderMap = folderMap;
      const parent = path.dirname(fsName);
      this.parent = parent === fsName ? null : folderObject(parent);
    }
    get exists() { return this.folderMap.has(this.fsName) || fs.existsSync(this.fsName); }
    getFiles(predicate) {
      const entries = new Set();
      for (const name of this.fileMap.keys()) {
        if (path.dirname(name) === this.fsName) entries.add(new MockFile(name, this.fileMap, this.folderMap));
      }
      for (const name of this.folderMap.keys()) {
        if (path.dirname(name) === this.fsName) entries.add(new MockFolder(name, this.fileMap, this.folderMap));
      }
      if (fs.existsSync(this.fsName)) {
        for (const entry of fs.readdirSync(this.fsName, { withFileTypes: true })) {
          const name = path.join(this.fsName, entry.name);
          entries.add(entry.isDirectory() ? new MockFolder(name, this.fileMap, this.folderMap) : new MockFile(name, this.fileMap, this.folderMap));
        }
      }
      return Array.from(entries).filter(entry => entry instanceof MockFile ? predicate(entry) : predicate(entry));
    }
    create() {
      this.folderMap.set(this.fsName, true);
      fs.mkdirSync(this.fsName, { recursive: true });
      return true;
    }
  }

  function File(fsName) {
    if (!(this instanceof File)) return fileObject(fsName);
    return new MockFile(normalize(fsName), files, folders);
  }
  function Folder(fsName) {
    if (!(this instanceof Folder)) return folderObject(fsName);
    return new MockFolder(normalize(fsName), files, folders);
  }
  File.prototype = MockFile.prototype;
  Folder.prototype = MockFolder.prototype;
  File.openDialog = () => null;
  Folder.selectDialog = () => null;
  return { File, Folder, files, folders, MockFile, MockFolder };
}

function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

module.exports = { repositoryRoot, loadModules, createContext, fixtureRoot, writeJson, makeFileSystem, plain };
