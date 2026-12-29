'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const vm = require('vm');
const zlib = require('zlib');
const {readZip, crc32} = require('../js/update/archive');
const updater = require('../js/update/updater');

const ID = 'com.signarama.helper';
const manifestXml = (version, extra) => `<ExtensionManifest ExtensionBundleId="${ID}" ExtensionBundleVersion="${version}"><Extension Id="${ID}" Version="${version}"/>${extra || ''}</ExtensionManifest>`;

function zip(files) {
  const locals = [], centrals = []; let offset = 0;
  Object.entries(files).forEach(([name, text], index) => {
    const raw = Buffer.from(text), method = index % 2 ? 8 : 0, data = method ? zlib.deflateRawSync(raw) : raw, id = Buffer.from(name);
    const local = Buffer.alloc(30); local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(method, 8); local.writeUInt32LE(crc32(raw), 14); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(raw.length, 22); local.writeUInt16LE(id.length, 26);
    const central = Buffer.alloc(46); central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(method, 10); central.writeUInt32LE(crc32(raw), 16); central.writeUInt32LE(data.length, 20); central.writeUInt32LE(raw.length, 24); central.writeUInt16LE(id.length, 28); central.writeUInt32LE(offset, 42);
    locals.push(local, id, data); centrals.push(central, id); offset += 30 + id.length + data.length;
  });
  const directory = Buffer.concat(centrals), end = Buffer.alloc(22), count = Object.keys(files).length;
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(count, 8); end.writeUInt16LE(count, 10); end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}
function setUp(files) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'srh-install-')), installPath = path.join(dir, 'plugin'), packagePath = path.join(dir, 'update.zip');
  const old = {'CSXS/manifest.xml': manifestXml('1.0.0'), 'index.html': 'old', 'js/main.js': 'old', 'js/gone.js': 'old', 'jsx/scripts/Mine.jsx': 'mine', '.local/settings.json': 'kept'};
  Object.entries(old).forEach(([name, text]) => {const target = path.join(installPath, name); fs.mkdirSync(path.dirname(target), {recursive: true}); fs.writeFileSync(target, text);});
  fs.writeFileSync(packagePath, zip(files || {'CSXS/manifest.xml': manifestXml('2.0.0'), 'index.html': 'new', 'js/main.js': 'new', 'css/panel.css': 'new'}));
  return {config: {packagePath, installPath, installedVersion: '1.0.0', targetVersion: '2.0.0', pluginId: ID, backupsRoot: path.join(dir, 'backups'), userPath: path.join(dir, 'user', 'plugin')}, read: (name, root) => fs.readFileSync(path.join(root || installPath, name), 'utf8'), has: (name) => fs.existsSync(path.join(installPath, name))};
}

test('an update installs in place, drops old files and keeps added scripts and settings', () => {
  const t = setUp(), result = updater.install(t.config);
  assert.equal(result.movedToUserFolder, false); assert.equal(result.restartNeeded, false);
  assert.equal(t.read('index.html'), 'new'); assert.equal(t.read('css/panel.css'), 'new'); assert.match(t.read('CSXS/manifest.xml'), /2\.0\.0/);
  assert.equal(t.has('js/gone.js'), false); assert.equal(t.read('jsx/scripts/Mine.jsx'), 'mine'); assert.equal(t.read('.local/settings.json'), 'kept');
  assert.equal(t.read('index.html', result.backupPath), 'old');
});

test('a failed install puts every file back', () => {
  const t = setUp();
  assert.throws(() => updater.install(t.config, {beforeFile(name, index) {if(index === 3) throw new Error('disk full');}}), /disk full/);
  assert.equal(t.read('index.html'), 'old'); assert.equal(t.read('js/main.js'), 'old'); assert.equal(t.read('js/gone.js'), 'old');
  assert.equal(t.has('css/panel.css'), false); assert.match(t.read('CSXS/manifest.xml'), /1\.0\.0/);
});

test('a read-only install goes to the user folder, with no Windows prompt', () => {
  const t = setUp(), result = updater.install(t.config, {isWritable: () => false});
  assert.equal(result.movedToUserFolder, true); assert.equal(result.restartNeeded, true);
  assert.equal(t.read('index.html'), 'old'); assert.equal(t.read('index.html', t.config.userPath), 'new');
});

test('a changed manifest asks for a restart', () => {
  const t = setUp({'CSXS/manifest.xml': manifestXml('2.0.0', '<New/>'), 'index.html': 'new'});
  assert.equal(updater.install(t.config).restartNeeded, true);
});

test('damaged, foreign and unsafe packages change nothing', () => {
  const good = zip({'index.html': 'hello'}), damaged = Buffer.from(good); damaged[40] ^= 1;
  assert.equal(readZip(good)[0].data.toString(), 'hello'); assert.throws(() => readZip(damaged)); assert.throws(() => readZip(Buffer.from('nope'))); assert.throws(() => readZip(zip({'../evil.js': 'x'})));
  for(const files of [{'index.html': 'x'}, {'CSXS/manifest.xml': manifestXml('3.0.0'), 'index.html': 'x'}, {'CSXS/manifest.xml': manifestXml('2.0.0').replace(ID, 'other.id'), 'index.html': 'x'}]) {
    const t = setUp(files); assert.throws(() => updater.install(t.config)); assert.equal(t.read('index.html'), 'old');
  }
});

test('nothing in the updater opens another window', () => {
  const folder = path.join(__dirname, '..', 'js', 'update');
  for(const name of fs.readdirSync(folder)) {
    assert.match(name, /\.js$/);
    assert.doesNotMatch(fs.readFileSync(path.join(folder, name), 'utf8').replace(/^\s*\/\/.*$/gm, ''), /child_process|powershell|RunAs|\bconfirm\(/i);
  }
});

test('only js/panel-reload.js reloads the page, because Illustrator gives a reloaded page no Node', () => {
  const folder = path.join(__dirname, '..', 'js');
  for(const name of ['main.js', 'dev-reload.js', 'update/ui.js', 'publish/ui.js']) assert.doesNotMatch(fs.readFileSync(path.join(folder, name), 'utf8'), /location\.reload/, name);
  const html = fs.readFileSync(path.join(folder, '..', 'index.html'), 'utf8');
  assert.match(html, /<head>/); assert.match(html, /js\/panel-reload\.js/);
});

function panel(options) {
  const elements = {}, listeners = {}, timers = [], store = Object.assign({}, options.store), calls = [];
  const get = (id) => elements[id] || (elements[id] = {listeners: {}, attrs: {}, classes: new Set(['hidden']), textContent: '', addEventListener(n, f) {this.listeners[n] = f;}, setAttribute(k, v) {this.attrs[k] = v;}, classList: {toggle: (n, on) => elements[id].classes[on ? 'add' : 'delete'](n)}});
  const runtime = {
    installedVersion: () => options.installed || '1.0.0', readPreferences: () => ({automaticUpdatesEnabled: true, updateChannel: 'stable'}), writePreferences() {}, recentLogEvents: () => [],
    checkForUpdate: async () => {calls.push('check'); return {status: 'available', manifest: {version: '1.0.1'}};},
    downloadUpdate: async () => {calls.push('download'); return 'x.zip';},
    installUpdate: () => {calls.push('install'); if(options.fail) throw new Error('locked'); return {installPath: 'x', movedToUserFolder: !!options.moved, restartNeeded: !!options.moved};}
  };
  const context = {
    document: {getElementById: get, addEventListener: (n, f) => {listeners[n] = f;}}, console: {log() {}, error() {}}, process: {platform: 'win32'}, __dirname: '.',
    localStorage: {getItem: (k) => store[k] || null, setItem: (k, v) => {store[k] = v;}, removeItem: (k) => {delete store[k];}}, SRHReload() {calls.push('reload');},
    __adobe_cep__: {getSystemPath: () => 'file:///C:/Program%20Files/CEP/Helper'}, setTimeout: (f) => timers.push(f),
    require: (name) => {if(name === 'path') return path.win32; assert.equal(name, 'C:\\Program Files\\CEP\\Helper\\js\\update\\runtime.js'); return runtime;}
  };
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'js', 'update', 'ui.js'), 'utf8'), context);
  listeners.DOMContentLoaded();
  const settle = async () => {for(let i = 0; i < 6; i++) {while(timers.length) timers.shift()(); await new Promise((r) => setImmediate(r));}};
  return {get, calls, store, settle, press: async () => {get('btnUpdate').listeners.click(); await settle();}};
}

test('one press downloads, installs and reloads the panel', async () => {
  const p = panel({}); await p.settle();
  assert.equal(p.get('updateNotification').classes.has('hidden'), false); assert.equal(p.get('btnUpdate').textContent, 'Update now');
  await p.press(); assert.deepEqual(p.calls, ['check', 'download', 'install', 'reload']);
  const after = panel({installed: '1.0.1', store: p.store});
  assert.equal(after.get('updateTitle').textContent, 'Updated to version 1.0.1'); assert.deepEqual(after.store, {});
});

test('a failed install says so in the panel and offers another try; a moved one asks for a restart', async () => {
  const p = panel({fail: true}); await p.settle(); await p.press();
  assert.match(p.get('updateStatus').textContent, /current version was kept/); assert.equal(p.get('btnUpdate').textContent, 'Try again'); assert.equal(p.get('btnUpdate').disabled, false);
  const moved = panel({moved: true}); await moved.settle(); await moved.press();
  assert.equal(moved.get('updateTitle').textContent, 'Restart Illustrator to finish'); assert.equal(moved.calls.includes('reload'), false);
});
