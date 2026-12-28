#!/usr/bin/env node
'use strict';
// npm run dev: copies each saved file into the installed panel, which then
// reloads itself (js/dev-reload.js). Stop it with Ctrl+C.
//
// The installed panel gets a small .dev-sync.json: a stamp the panel watches, and
// the list of files copied. A file is only ever deleted there if it's on that list
// and has gone from the project, so settings and anything else there are safe.

const fs = require('fs');
const os = require('os');
const path = require('path');
const PANEL_FILES = require('./panel-files');

const STAMP_NAME = '.dev-sync.json';
const FOLDER_NAME = 'Signarama-Illustrator-Helper';

function listFiles(root) {
  const out = [];
  const add = (name) => {
    const full = path.join(root, name);
    if(!fs.existsSync(full)) return;
    if(fs.statSync(full).isDirectory()) fs.readdirSync(full).forEach(entry => add(name + '/' + entry));
    else out.push(name);
  };
  PANEL_FILES.forEach(add);
  return out;
}

function isSame(from, to) {
  if(!fs.existsSync(to)) return false;
  const a = fs.statSync(from), b = fs.statSync(to);
  if(a.size !== b.size) return false;
  return Math.abs(a.mtimeMs - b.mtimeMs) < 2 || fs.readFileSync(from).equals(fs.readFileSync(to));
}

function readStamp(target) {
  try {return JSON.parse(fs.readFileSync(path.join(target, STAMP_NAME), 'utf8'));} catch(_error) {return {files: []};}
}

// Returns {copied, removed, failed, manifestChanged}. Files in use are reported, and tried again next time.
function sync(source, target) {
  const result = {copied: [], removed: [], failed: [], manifestChanged: false};
  const files = listFiles(source);
  // Halfway through a branch switch, say. Wait for the rest rather than copy a broken panel.
  if(!files.includes('index.html') || !files.includes('CSXS/manifest.xml')) return result;
  const earlier = (readStamp(target).files || []).filter(name => typeof name === 'string');
  files.forEach((name) => {
    const from = path.join(source, name), to = path.join(target, name);
    try {
      if(isSame(from, to)) return;
      fs.mkdirSync(path.dirname(to), {recursive: true});
      fs.copyFileSync(from, to);
      result.copied.push(name);
    } catch(error) {result.failed.push(name + ' (' + error.code + ')');}
  });
  const stillThere = [];
  earlier.forEach((name) => {
    const isOurs = PANEL_FILES.includes(name.split('/')[0]) && !name.split(/[\\/]/).includes('..');
    if(files.includes(name) || !isOurs) return;
    try {
      const to = path.join(target, name);
      if(!fs.existsSync(to)) return;
      fs.unlinkSync(to);
      result.removed.push(name);
    } catch(error) {result.failed.push(name + ' (' + error.code + ')'); stillThere.push(name);}
  });
  result.manifestChanged = result.copied.includes('CSXS/manifest.xml');
  const isChanged = result.copied.length > 0 || result.removed.length > 0;
  if(isChanged || !fs.existsSync(path.join(target, STAMP_NAME))) {
    fs.writeFileSync(path.join(target, STAMP_NAME), JSON.stringify({stamp: Date.now(), files: files.concat(stillThere)}));
  }
  return result;
}

function findInstalled() {
  const bases = [process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming')]
    .concat([process.env['ProgramFiles(x86)'], process.env.ProgramFiles].filter(Boolean).map(folder => path.join(folder, 'Common Files')));
  return bases.map(base => path.join(base, 'Adobe', 'CEP', 'extensions', FOLDER_NAME))
    .filter(folder => fs.existsSync(path.join(folder, 'CSXS', 'manifest.xml')));
}

function run() {
  const source = path.join(__dirname, '..');
  const given = process.argv.indexOf('--to');
  const targets = given > 0 ? [process.argv[given + 1]] : findInstalled();
  if(targets.length !== 1 || !targets[0] || !fs.existsSync(targets[0])) {
    console.error(targets.length > 1 ? 'The panel is installed in more than one place. Say which one:\n' + targets.map(folder => '  npm run dev -- --to "' + folder + '"').join('\n') : 'No installed panel found. Say where it is: npm run dev -- --to "folder"');
    process.exitCode = 1;
    return;
  }
  const target = path.resolve(targets[0]);
  if(fs.realpathSync(target) === fs.realpathSync(source)) {
    console.error('The installed panel is this project folder, so there is nothing to copy.');
    process.exitCode = 1;
    return;
  }
  const time = () => new Date().toLocaleTimeString([], {hour12: false});
  const show = (names) => names.length > 6 ? names.length + ' files' : names.join(', ');
  let timer = null;
  function update() {
    let result;
    try {result = sync(source, target);} catch(error) {result = {copied: [], removed: [], failed: [error.message]};}
    if(result.copied.length) console.log(time() + '  Copied ' + show(result.copied));
    if(result.removed.length) console.log(time() + '  Removed ' + show(result.removed));
    if(result.manifestChanged) console.log(time() + '  manifest.xml changed: restart Illustrator to use it.');
    if(result.failed.length) {
      console.log(time() + '  Could not copy, trying again: ' + show(result.failed));
      later(3000);
    }
  }
  function later(delay) {
    clearTimeout(timer);
    timer = setTimeout(update, delay);
  }
  console.log('Copying to ' + target);
  update();
  fs.watch(source, {recursive: true}, (_event, name) => {
    if(!name || PANEL_FILES.includes(String(name).split(/[\\/]/)[0])) later(250);
  });
  console.log('Watching for saved files. Ctrl+C stops.');
}

module.exports = {sync: sync, STAMP_NAME: STAMP_NAME};
if(require.main === module) run();
