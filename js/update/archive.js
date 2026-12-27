'use strict';

const path = require('path');
const zlib = require('zlib');

function validateArchiveEntries(entries) {
  if(!Array.isArray(entries) || !entries.length) throw new Error('Archive is empty');
  entries.forEach((entry) => {
    const value = String(entry || '').replace(/\\/g, '/');
    if(!value || value[0] === '/' || /^[A-Za-z]:/.test(value)) throw new Error('Archive contains an absolute path');
    const normalized = path.posix.normalize(value);
    if(normalized === '..' || normalized.startsWith('../') || normalized.includes('/../')) throw new Error('Archive path traversal rejected');
  });
  return true;
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for(let n = 0; n < 256; n++) {
    let c = n;
    for(let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    table[n] = c >>> 0;
  }
  return table;
})();
function crc32(buffer) {
  let crc = 0xFFFFFFFF;
  for(let i = 0; i < buffer.length; i++) crc = CRC_TABLE[(crc ^ buffer[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

// Reads a ZIP inside the panel, so installing never has to start PowerShell.
// Returns [{name, data}] for the files; every path is checked first.
function readZip(buffer) {
  let end = -1;
  for(let i = buffer.length - 22; i >= Math.max(0, buffer.length - 65557); i--) {
    if(buffer.readUInt32LE(i) === 0x06054b50) {end = i; break;}
  }
  if(end < 0) throw new Error('Update package is not a ZIP file');
  const count = buffer.readUInt16LE(end + 10);
  let at = buffer.readUInt32LE(end + 16);
  const entries = [];
  for(let i = 0; i < count; i++) {
    if(at + 46 > buffer.length || buffer.readUInt32LE(at) !== 0x02014b50) throw new Error('Update package is damaged');
    const nameLength = buffer.readUInt16LE(at + 28);
    entries.push({
      name: buffer.toString('utf8', at + 46, at + 46 + nameLength).replace(/\\/g, '/'),
      flags: buffer.readUInt16LE(at + 8),
      method: buffer.readUInt16LE(at + 10),
      crc: buffer.readUInt32LE(at + 16),
      packedSize: buffer.readUInt32LE(at + 20),
      size: buffer.readUInt32LE(at + 24),
      offset: buffer.readUInt32LE(at + 42)
    });
    at += 46 + nameLength + buffer.readUInt16LE(at + 30) + buffer.readUInt16LE(at + 32);
  }
  validateArchiveEntries(entries.map((entry) => entry.name));
  return entries.filter((entry) => !entry.name.endsWith('/')).map((entry) => {
    if(entry.flags & 1) throw new Error('Update package is encrypted');
    if(entry.offset + 30 > buffer.length || buffer.readUInt32LE(entry.offset) !== 0x04034b50) throw new Error('Update package is damaged');
    const start = entry.offset + 30 + buffer.readUInt16LE(entry.offset + 26) + buffer.readUInt16LE(entry.offset + 28);
    const packed = buffer.slice(start, start + entry.packedSize);
    let data;
    if(entry.method === 0) data = packed;
    else if(entry.method === 8) data = zlib.inflateRawSync(packed);
    else throw new Error('Unsupported ZIP compression');
    if(data.length !== entry.size || crc32(data) !== entry.crc) throw new Error('Update package is damaged: ' + entry.name);
    return {name: path.posix.normalize(entry.name), data};
  });
}

module.exports = {validateArchiveEntries, readZip, crc32};
