'use strict';

// Publishes a script to jsx/scripts on the repository's main branch.
//
// This repository is public and the panel is on every designer's PC, so no
// GitHub key can live in the code. Instead each PC that may publish is set up
// once: its key is encrypted with the publishing password and kept in that
// Windows user's own folder. Without the password the file is useless.

const crypto = require('crypto');
const fs = require('fs');
const https = require('https');
const os = require('os');
const path = require('path');
const vm = require('vm');

const OWNER = 'Monshi10x';
const REPOSITORY = 'Signarama-Illustrator-Helper';
const SCRIPTS_FOLDER = 'jsx/scripts';
const MIN_PASSWORD = 8;
const MAX_BYTES = 1024 * 1024;
const SCRYPT = {N: 32768, r: 8, p: 1, maxmem: 64 * 1024 * 1024};

function failure(code, message) {const error = new Error(message); error.code = code; return error;}

function keyPath() {
  const base = process.platform === 'win32' ? (process.env.APPDATA || os.homedir()) : path.join(os.homedir(), 'Library', 'Application Support');
  return path.join(base, 'Signarama', 'Illustrator Helper', 'publish-key.json');
}
function encryptToken(token, password) {
  if(String(password || '').length < MIN_PASSWORD) throw failure('PASSWORD_SHORT', 'Use a password of at least ' + MIN_PASSWORD + ' characters.');
  const salt = crypto.randomBytes(16), iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', crypto.scryptSync(String(password), salt, 32, SCRYPT), iv);
  const data = Buffer.concat([cipher.update(String(token), 'utf8'), cipher.final()]);
  return {schemaVersion: 1, salt: salt.toString('base64'), iv: iv.toString('base64'), tag: cipher.getAuthTag().toString('base64'), data: data.toString('base64')};
}
function decryptToken(record, password) {
  try {
    const key = crypto.scryptSync(String(password || ''), Buffer.from(record.salt, 'base64'), 32, SCRYPT);
    const decipher = crypto.createDecipheriv('aes-256-gcm', key, Buffer.from(record.iv, 'base64'));
    decipher.setAuthTag(Buffer.from(record.tag, 'base64'));
    return Buffer.concat([decipher.update(Buffer.from(record.data, 'base64')), decipher.final()]).toString('utf8');
  } catch(_error) {throw failure('PASSWORD_WRONG', 'That password is not right.');}
}

function scriptName(value) {
  let name = String(value || '').trim();
  if(name && !/\.(jsx|js)$/i.test(name)) name += '.jsx';
  if(!/^[A-Za-z0-9][A-Za-z0-9 _()&+,.-]{0,79}\.(jsx|js)$/i.test(name) || name.includes('..')) {
    throw failure('NAME', 'Use a name of letters, numbers, spaces and - _ ( ) only, up to 80 characters.');
  }
  return name;
}
// Things worth a second look. ExtendScript's own # lines aren't JavaScript.
function checkSource(source) {
  const text = String(source || '');
  if(!text.trim()) throw failure('EMPTY', 'The script is empty.');
  if(Buffer.byteLength(text) > MAX_BYTES) throw failure('SIZE', 'The script is over 1 MB.');
  if(/\b(gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AIza[0-9A-Za-z_-]{30,})/.test(text)) {
    throw failure('SECRET', 'The script contains what looks like a password or key. The repository is public, so take it out first.');
  }
  try {new vm.Script(text.replace(/^\s*#[^\n]*/gm, ''));} catch(error) {return 'It may have a mistake in it: ' + error.message + '.';}
  return '';
}
function blobSha(buffer) {return crypto.createHash('sha1').update('blob ' + buffer.length + '\0').update(buffer).digest('hex');}

function httpsRequest(method, urlPath, token, body) {
  return new Promise((resolve, reject) => {
    const payload = body ? Buffer.from(JSON.stringify(body)) : null;
    const headers = {'User-Agent': 'Signarama-Illustrator-Helper', Accept: 'application/vnd.github+json', Authorization: 'Bearer ' + token, 'X-GitHub-Api-Version': '2022-11-28'};
    if(payload) {headers['Content-Type'] = 'application/json'; headers['Content-Length'] = payload.length;}
    const req = https.request({hostname: 'api.github.com', path: urlPath, method, headers}, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => {
        let data = null;
        try {data = JSON.parse(Buffer.concat(chunks).toString('utf8'));} catch(_error) { }
        resolve({status: res.statusCode, data});
      });
      res.on('error', reject);
    });
    req.setTimeout(20000, () => req.destroy(new Error('timed out')));
    req.on('error', () => reject(failure('OFFLINE', 'GitHub could not be reached. Check the internet connection.')));
    if(payload) req.write(payload);
    req.end();
  });
}
function refused(status) {
  if(status === 401) return failure('KEY', 'GitHub no longer accepts this key. It may have expired: set up publishing again.');
  if(status === 403 || status === 404) return failure('KEY', 'This key may not write to the repository. It needs Contents: Read and write.');
  return failure('GITHUB', 'GitHub answered with an error (' + status + '). Nothing was published.');
}

function create(options) {
  const opts = options || {};
  const request = opts.request || httpsRequest;
  const file = opts.keyPath || keyPath();
  const repo = '/repos/' + OWNER + '/' + REPOSITORY;

  function isSetUp() {return fs.existsSync(file);}
  async function repository(token) {
    const response = await request('GET', repo, token);
    if(response.status !== 200 || !response.data) throw refused(response.status);
    if(response.data.permissions && !response.data.permissions.push) throw refused(403);
    return response.data;
  }
  async function setUp(token, password) {
    const clean = String(token || '').trim();
    if(!/^(gh[a-z]_|github_pat_)[A-Za-z0-9_]{20,}$/.test(clean)) throw failure('KEY', 'Paste the whole GitHub key. It starts with github_pat_.');
    const record = encryptToken(clean, password);
    await repository(clean);
    fs.mkdirSync(path.dirname(file), {recursive: true});
    fs.writeFileSync(file + '.tmp', JSON.stringify(record), {mode: 0o600});
    fs.renameSync(file + '.tmp', file);
  }
  function forget() {if(isSetUp()) fs.unlinkSync(file);}

  /**
   * job: {name, source, password, confirmed}
   * Returns {status: 'confirm', reasons} until confirmed when there is something
   * to agree to, else {status: 'published' | 'unchanged', name, branch, replaced}.
   */
  async function publish(job) {
    const name = scriptName(job.name);
    const warning = checkSource(job.source);
    if(!isSetUp()) throw failure('SETUP', 'Set up publishing on this computer first.');
    const token = decryptToken(JSON.parse(fs.readFileSync(file, 'utf8')), job.password);
    const branch = (await repository(token)).default_branch;
    const target = repo + '/contents/' + SCRIPTS_FOLDER;
    const content = Buffer.from(String(job.source), 'utf8');

    const listing = await request('GET', target + '?ref=' + encodeURIComponent(branch), token);
    if(listing.status !== 200 && listing.status !== 404) throw refused(listing.status);
    // Windows treats "Fit.jsx" and "fit.jsx" as one file, so they are here too.
    const existing = (Array.isArray(listing.data) ? listing.data : []).find((entry) => String(entry.name).toLowerCase() === name.toLowerCase());
    const finalName = existing ? existing.name : name;
    if(existing && existing.sha === blobSha(content)) return {status: 'unchanged', name: finalName, branch};
    const reasons = [];
    if(existing) reasons.push('“' + finalName + '” is already published and will be replaced.');
    if(warning) reasons.push(warning);
    if(reasons.length && !job.confirmed) return {status: 'confirm', name: finalName, reasons};

    const body = {message: (existing ? 'Update script: ' : 'Add script: ') + finalName, content: content.toString('base64'), branch};
    if(existing) body.sha = existing.sha;
    const saved = await request('PUT', target + '/' + encodeURIComponent(finalName), token, body);
    if(saved.status === 409 || saved.status === 422) throw failure('CONFLICT', 'Someone changed the repository at the same moment, or the branch is protected. Try again.');
    if(saved.status !== 200 && saved.status !== 201) throw refused(saved.status);
    return {status: 'published', name: finalName, branch, replaced: !!existing};
  }
  return {isSetUp, setUp, forget, publish};
}

module.exports = {create, encryptToken, decryptToken, scriptName, checkSource, blobSha, keyPath, SCRIPTS_FOLDER, MIN_PASSWORD};
