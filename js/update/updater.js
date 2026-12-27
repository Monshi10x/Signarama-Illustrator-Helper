'use strict';

// Installs an update from inside the panel: no PowerShell window, no Windows
// prompt, and Illustrator stays open. The panel's own files are not locked
// while it runs, so they are written in place and the panel then reloads.
//
// When this Windows user can't write to the installed folder, the update goes
// into their own extensions folder instead. CEP loads the highest version when
// two folders hold the same extension, so it takes over at the next start.

const fs = require('fs');
const os = require('os');
const path = require('path');
const semver = require('./semver');
const {readZip} = require('./archive');

const FOLDER_NAME = 'Signarama-Illustrator-Helper';
const KEPT_BACKUPS = 2;

function listFiles(root, base) {
  const out = [];
  if(!fs.existsSync(root)) return out;
  fs.readdirSync(root, {withFileTypes: true}).forEach((entry) => {
    const name = base ? base + '/' + entry.name : entry.name;
    if(entry.isDirectory()) out.push(...listFiles(path.join(root, entry.name), name));
    else if(entry.isFile()) out.push(name);
  });
  return out;
}
function removeFolder(folder) {
  if(!fs.existsSync(folder)) return;
  fs.readdirSync(folder, {withFileTypes: true}).forEach((entry) => {
    const target = path.join(folder, entry.name);
    if(entry.isDirectory() && !entry.isSymbolicLink()) removeFolder(target);
    else fs.unlinkSync(target);
  });
  fs.rmdirSync(folder);
}
function isWritable(folder) {
  // Tries a real write: fs.access ignores Windows folder permissions.
  const targets = [folder, path.join(folder, 'js'), path.join(folder, 'CSXS')];
  for(const target of targets) {
    const probe = path.join(target, '.write-test-' + process.pid);
    try {fs.writeFileSync(probe, ''); fs.unlinkSync(probe);} catch(_error) {return false;}
  }
  try {fs.closeSync(fs.openSync(path.join(folder, 'index.html'), 'r+'));} catch(_error) {return false;}
  return true;
}
function userExtensionPath() {
  const base = process.platform === 'win32'
    ? (process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming'))
    : path.join(os.homedir(), 'Library', 'Application Support');
  return path.join(base, 'Adobe', 'CEP', 'extensions', FOLDER_NAME);
}
function validatePackage(files, expectedId, expectedVersion) {
  const manifest = files.find((file) => file.name === 'CSXS/manifest.xml');
  if(!manifest || !files.some((file) => file.name === 'index.html')) throw new Error('Required plugin files are missing');
  const xml = manifest.data.toString('utf8');
  const id = /ExtensionBundleId="([^"]+)"/.exec(xml), version = /ExtensionBundleVersion="([^"]+)"/.exec(xml);
  if(!id || id[1] !== expectedId) throw new Error('Plugin ID does not match');
  if(!version || !semver.parse(version[1]) || version[1] !== expectedVersion) throw new Error('Plugin version does not match');
  return true;
}
// What Illustrator only reads at its own start, without the version numbers.
function manifestShape(xml) {return String(xml || '').replace(/(ExtensionBundleVersion|(<Extension Id="[^"]*" )Version)="[^"]*"/g, '$2').replace(/\s+/g, ' ');}

function writeFile(root, name, data) {
  const target = path.join(root, ...name.split('/'));
  fs.mkdirSync(path.dirname(target), {recursive: true});
  fs.writeFileSync(target, data);
}
function pruneBackups(backupsRoot, keep) {
  const folders = fs.readdirSync(backupsRoot, {withFileTypes: true}).filter((entry) => entry.isDirectory())
    .map((entry) => ({folder: path.join(backupsRoot, entry.name), time: fs.statSync(path.join(backupsRoot, entry.name)).mtimeMs}))
    .sort((a, b) => b.time - a.time);
  folders.slice(keep).forEach((entry) => {try {removeFolder(entry.folder);} catch(_ignore) {}});
}

/**
 * config: {packagePath, installPath, installedVersion, targetVersion, pluginId, backupsRoot, userPath?}
 * Returns {installPath, restartNeeded, movedToUserFolder, backupPath}.
 */
function install(config, hooks) {
  hooks = hooks || {};
  const files = readZip(fs.readFileSync(config.packagePath));
  validatePackage(files, config.pluginId, config.targetVersion);
  const current = path.resolve(config.installPath);
  if(!fs.existsSync(path.join(current, 'CSXS', 'manifest.xml'))) throw new Error('Target is not a CEP plugin installation');

  const movedToUserFolder = !(hooks.isWritable || isWritable)(current);
  const target = movedToUserFolder ? path.resolve(config.userPath || userExtensionPath()) : current;
  const oldManifest = fs.readFileSync(path.join(current, 'CSXS', 'manifest.xml'), 'utf8');
  const newManifest = files.find((file) => file.name === 'CSXS/manifest.xml').data.toString('utf8');

  // Back up only what this update touches; settings and added scripts stay.
  const incoming = new Set(files.map((file) => file.name));
  const existing = listFiles(target);
  const stale = existing.filter((name) => /^(CSXS|css|js|jsx)\//.test(name) && !name.startsWith('jsx/scripts/') && !incoming.has(name));
  const replaced = existing.filter((name) => incoming.has(name));
  const backup = path.join(config.backupsRoot, config.installedVersion);
  removeFolder(backup);
  fs.mkdirSync(backup, {recursive: true});
  replaced.concat(stale).forEach((name) => writeFile(backup, name, fs.readFileSync(path.join(target, ...name.split('/')))));

  const known = new Set(existing);
  const added = [];
  // The manifest goes last: its version is what says the update is complete.
  const ordered = files.slice().sort((a, b) => (a.name === 'CSXS/manifest.xml') - (b.name === 'CSXS/manifest.xml'));
  try {
    ordered.forEach((file, index) => {
      if(hooks.beforeFile) hooks.beforeFile(file.name, index);
      if(!known.has(file.name)) added.push(file.name);
      writeFile(target, file.name, file.data);
    });
    stale.forEach((name) => fs.unlinkSync(path.join(target, ...name.split('/'))));
  } catch(error) {
    const failed = [];
    added.forEach((name) => {try {fs.unlinkSync(path.join(target, ...name.split('/')));} catch(_ignore) {}});
    replaced.concat(stale).forEach((name) => {
      try {writeFile(target, name, fs.readFileSync(path.join(backup, ...name.split('/'))));} catch(_error) {failed.push(name);}
    });
    if(failed.length) error.message += ' (and ' + failed.length + ' files could not be put back; a copy is in ' + backup + ')';
    throw error;
  }
  try {pruneBackups(config.backupsRoot, KEPT_BACKUPS);} catch(_ignore) {}
  return {
    installPath: target,
    movedToUserFolder,
    restartNeeded: movedToUserFolder || manifestShape(oldManifest) !== manifestShape(newManifest),
    backupPath: backup
  };
}

module.exports = {install, isWritable, validatePackage, manifestShape, userExtensionPath, listFiles, removeFolder};
