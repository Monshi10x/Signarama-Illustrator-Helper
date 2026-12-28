const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const {sync, STAMP_NAME} = require('../scripts/dev.js');

function folders(t) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'srh-dev-'));
  t.after(() => fs.rmSync(root, {recursive: true, force: true}));
  const source = path.join(root, 'project'), target = path.join(root, 'installed');
  const write = (folder, name, text) => {const file = path.join(folder, name); fs.mkdirSync(path.dirname(file), {recursive: true}); fs.writeFileSync(file, text);};
  const read = (name) => {try {return fs.readFileSync(path.join(target, name), 'utf8');} catch(_error) {return null;}};
  write(source, 'index.html', 'page');
  write(source, 'CSXS/manifest.xml', 'manifest');
  write(source, 'js/main.js', 'one');
  write(source, 'js/old.js', 'old');
  write(source, 'tests/a.test.js', 'test');
  write(source, '.git/HEAD', 'project git');
  write(target, '.local/panel-settings.json', 'settings');
  write(target, '.git/HEAD', 'installed git');
  write(target, 'jsx/scripts/Mine.jsx', 'only here');
  return {source, target, write, read};
}

test('only panel files are copied, and only when they changed', (t) => {
  const {source, target, write, read} = folders(t);
  assert.equal(sync(source, target).copied.length, 4);
  assert.equal(read('js/main.js'), 'one');
  assert.equal(read('tests/a.test.js'), null);
  assert.equal(read('.git/HEAD'), 'installed git');
  const stamp = read(STAMP_NAME);
  assert.deepEqual(sync(source, target).copied, []);
  assert.equal(read(STAMP_NAME), stamp, 'nothing changed, so the panel must not reload');
  write(source, 'js/main.js', 'two');
  const result = sync(source, target);
  assert.deepEqual(result.copied, ['js/main.js']);
  assert.equal(result.manifestChanged, false);
  assert.equal(read('js/main.js'), 'two');
});

test('only files it copied itself are ever deleted', (t) => {
  const {source, target, read} = folders(t);
  sync(source, target);
  fs.unlinkSync(path.join(source, 'js/old.js'));
  assert.deepEqual(sync(source, target).removed, ['js/old.js']);
  assert.equal(read('js/old.js'), null);
  assert.equal(read('jsx/scripts/Mine.jsx'), 'only here');
  assert.equal(read('.local/panel-settings.json'), 'settings');
  const stamp = JSON.parse(read(STAMP_NAME));
  stamp.files.push('.local/panel-settings.json', 'js/../.local/panel-settings.json');
  fs.writeFileSync(path.join(target, STAMP_NAME), JSON.stringify(stamp));
  assert.deepEqual(sync(source, target).removed, []);
  assert.equal(read('.local/panel-settings.json'), 'settings');
});

test('a half-switched branch never empties the installed panel', (t) => {
  const {source, target, read} = folders(t);
  sync(source, target);
  fs.unlinkSync(path.join(source, 'index.html'));
  fs.unlinkSync(path.join(source, 'js/main.js'));
  assert.deepEqual(sync(source, target).removed, []);
  assert.equal(read('js/main.js'), 'one');
});
