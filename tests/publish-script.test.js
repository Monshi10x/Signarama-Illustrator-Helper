'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const scripts = require('../js/publish/github-scripts');

const TOKEN = 'github_pat_' + 'a'.repeat(40), PASSWORD = 'correct horse';
function fakeGitHub(files, options) {
  const calls = [];
  const request = async (method, url, token, body) => {
    calls.push({method, url, token, body});
    if(options && options.status) return {status: options.status, data: null};
    if(/\/repos\/[^/]+\/[^/]+$/.test(url)) return {status: 200, data: {default_branch: 'master', permissions: {push: true}}};
    if(method === 'GET') return {status: 200, data: Object.entries(files).map(([name, text]) => ({name, sha: scripts.blobSha(Buffer.from(text))}))};
    return {status: 201, data: {}};
  };
  return {calls, request};
}
async function ready(files) {
  const keyPath = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'srh-publish-')), 'key.json'), github = fakeGitHub(files || {});
  const api = scripts.create({keyPath, request: github.request}); await api.setUp(TOKEN, PASSWORD); github.calls.length = 0;
  return {api, github, keyPath};
}

test('the key is stored encrypted and only opens with its password', async () => {
  const {keyPath} = await ready(), saved = fs.readFileSync(keyPath, 'utf8');
  assert.equal(saved.includes(TOKEN), false); assert.equal(saved.includes(PASSWORD), false);
  assert.equal(scripts.decryptToken(JSON.parse(saved), PASSWORD), TOKEN);
  assert.throws(() => scripts.decryptToken(JSON.parse(saved), 'wrong'), {code: 'PASSWORD_WRONG'}); assert.throws(() => scripts.encryptToken(TOKEN, 'short'), {code: 'PASSWORD_SHORT'});
});

test('a wrong password never reaches GitHub', async () => {
  const {api, github} = await ready();
  await assert.rejects(api.publish({name: 'A', source: 'var a;', password: 'wrong one'}), {code: 'PASSWORD_WRONG'}); assert.equal(github.calls.length, 0);
});

test('a new script goes to jsx/scripts on the main branch', async () => {
  const {api, github} = await ready();
  assert.deepEqual(await api.publish({name: 'Fit All', source: '#target illustrator\nalert("é");', password: PASSWORD}), {status: 'published', name: 'Fit All.jsx', branch: 'master', replaced: false});
  const put = github.calls.pop(); assert.equal(put.method, 'PUT'); assert.match(put.url, /\/contents\/jsx\/scripts\/Fit%20All\.jsx$/);
  assert.equal(put.body.branch, 'master'); assert.equal(put.body.sha, undefined); assert.match(Buffer.from(put.body.content, 'base64').toString('utf8'), /é/);
});

test('replacing or a likely mistake asks first; the same script is left alone', async () => {
  const {api, github} = await ready({'Fit.jsx': 'old'});
  const job = {name: 'fit.jsx', source: 'var a = 1;', password: PASSWORD};
  assert.deepEqual(await api.publish(job), {status: 'confirm', name: 'Fit.jsx', exists: true, warning: ''}); assert.equal(github.calls.some((c) => c.method === 'PUT'), false);
  assert.deepEqual(await api.publish(Object.assign({confirmed: true}, job)), {status: 'published', name: 'Fit.jsx', branch: 'master', replaced: true});
  assert.equal(github.calls.pop().body.sha, scripts.blobSha(Buffer.from('old')));
  assert.equal((await api.publish({name: 'Fit', source: 'old', password: PASSWORD})).status, 'unchanged');
  const mistake = await api.publish({name: 'New', source: 'var = ;', password: PASSWORD});
  assert.equal(mistake.status, 'confirm'); assert.equal(mistake.exists, false); assert.match(mistake.warning, /mistake/);
});

test('unsafe names, keys in scripts and refused keys are stopped', async () => {
  for(const name of ['../main.js', 'a/b.jsx', '', '.hidden.jsx', 'x'.repeat(90)]) assert.throws(() => scripts.scriptName(name), {code: 'NAME'});
  assert.throws(() => scripts.checkSource('var k = "' + TOKEN + '";'), {code: 'SECRET'}); assert.throws(() => scripts.checkSource('  '), {code: 'EMPTY'});
  const keyPath = path.join(os.tmpdir(), 'srh-none-' + process.pid), api = scripts.create({keyPath, request: fakeGitHub({}, {status: 401}).request});
  await assert.rejects(api.setUp(TOKEN, PASSWORD), {code: 'KEY'}); assert.equal(api.isSetUp(), false);
});

test('passwords and keys are never saved with the panel settings', () => {
  const root = path.join(__dirname, '..'), html = fs.readFileSync(path.join(root, 'index.html'), 'utf8'), main = fs.readFileSync(path.join(root, 'js', 'main.js'), 'utf8');
  const secret = html.match(/<input[^>]*type="(password|file)"[^>]*>/g); assert.equal(secret.length, 5); secret.forEach((tag) => assert.match(tag, /data-not-saved/));
  assert.equal((main.match(/isPanelSetting\(el\)/g) || []).length, 4);
});
