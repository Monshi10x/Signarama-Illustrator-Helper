const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');
const {mapPoint, plan, warp, readSvg} = require('../js/picture-warp');

const whole = [{u: 0, v: 0}, {u: 1, v: 0}, {u: 0, v: 1}];
const points = (...list) => list.map(([x, y]) => ({x, y}));
// Every pixel's colour says where it came from: red across, green down.
function chart(width, height, alpha) {
  const data = new Uint8ClampedArray(width * height * 4);
  for(let y = 0; y < height; y++) for(let x = 0; x < width; x++) data.set([(x + 0.5) / width * 255, (y + 0.5) / height * 255, 0, alpha === undefined ? 255 : alpha], (y * width + x) * 4);
  return {data, width, height};
}
async function bend(picture, target, limits) {
  const place = plan(picture, target, limits);
  const out = await warp(chart(picture.width, picture.height), picture, target, place, new Uint8ClampedArray(place.width * place.height * 4));
  const at = (x, y) => {const o = (Math.floor((place.top - y) * place.scale) * place.width + Math.floor((x - place.left) * place.scale)) * 4; return Array.from(out.slice(o, o + 4));};
  return {place, out, at};
}

for(const [name, target] of [
  ['a straight box', points([0, 100], [200, 100], [200, 0], [0, 0])],
  ['a sign seen at an angle', points([20, 180], [260, 150], [240, 40], [0, 10])],
  ['a slanted box', points([50, 100], [250, 100], [200, 0], [0, 0])],
  ['points clicked anticlockwise (mirrored)', points([200, 100], [0, 100], [20, 0], [180, 10])]
]) test('a picture lands where the vector artwork does: ' + name, async () => {
  const {at} = await bend({width: 200, height: 100, corners: whole}, target);
  for(const u of [0.1, 0.5, 0.9]) for(const v of [0.1, 0.5, 0.9]) {
    const p = mapPoint(u, v, target), got = at(p.x, p.y);
    assert.ok(Math.abs(got[0] - u * 255) < 5 && Math.abs(got[1] - v * 255) < 5 && got[3] === 255, [u, v, got].join(' '));
  }
});

test('outside the shape is clear, and its edge is smooth', async () => {
  const {out, at} = await bend({width: 200, height: 100, corners: whole}, points([20, 180], [260, 150], [240, 40], [0, 10]));
  assert.equal(at(2, 175)[3], 0);
  assert.equal(at(255, 45)[3], 0);
  const partly = out.filter((value, i) => i % 4 === 3 && value > 0 && value < 255).length;
  assert.ok(partly > 200, partly + ' soft edge pixels');
});

test('nothing is drawn past the corners', async () => {
  const target = points([100, 850], [1000, 700], [950, 250], [150, 100]);
  const {place, out} = await bend({width: 600, height: 400, corners: whole}, target);
  const corners = target.map(p => [(p.x - place.left) * place.scale, (place.top - p.y) * place.scale]);
  for(let y = 0; y < place.height; y++) for(let x = 0; x < place.width; x++) {
    if(!out[(y * place.width + x) * 4 + 3]) continue;
    corners.forEach((a, i) => {
      const b = corners[(i + 1) % 4], outside = -((b[0] - a[0]) * (y + 0.5 - a[1]) - (b[1] - a[1]) * (x + 0.5 - a[0])) / Math.hypot(b[0] - a[0], b[1] - a[1]);
      assert.ok(outside < 1.5, 'pixel ' + x + ',' + y + ' is ' + outside + ' outside');
    });
  }
});

test('a turned picture is read the right way round', async () => {
  // Turned a quarter: its top edge runs down the right-hand side.
  const {at} = await bend({width: 100, height: 200, corners: [{u: 1, v: 0}, {u: 1, v: 1}, {u: 0, v: 0}]}, points([0, 100], [200, 100], [200, 0], [0, 0]));
  const got = at(180, 80);
  assert.ok(Math.abs(got[0] - 0.2 * 255) < 5 && Math.abs(got[1] - 0.1 * 255) < 5, got.join(' '));
});

test('only the part of a cropped picture that shows is made, and a wholly hidden one is skipped', () => {
  const target = points([0, 100], [100, 100], [100, 0], [0, 0]);
  const place = plan({width: 4000, height: 4000, corners: [{u: -4, v: -4}, {u: 6, v: -4}, {u: -4, v: 6}]}, target);
  assert.ok(place.right - place.left < 105 && place.top - place.bottom < 105, JSON.stringify(place));
  assert.equal(plan({width: 10, height: 10, corners: [{u: 2, v: 2}, {u: 3, v: 2}, {u: 2, v: 3}]}, target), null);
});

test('huge pictures and huge targets stay within the limits', () => {
  for(const size of [50, 5000, 100000]) {
    const place = plan({width: 12000, height: 9000, corners: whole}, points([0, size], [size * 1.3, size * 1.1], [size * 1.3, 0], [0, 0]));
    assert.ok(place.width <= 4097 && place.height <= 4097 && place.width * place.height <= 12.1e6, JSON.stringify(place));
  }
  const small = plan({width: 100, height: 50, corners: whole}, points([0, 500], [1000, 500], [1000, 0], [0, 0]));
  assert.ok(small.width <= 101, 'a small picture is not blown up');
});

test('a large picture is bent quickly', async () => {
  const started = Date.now();
  const {place} = await bend({width: 4000, height: 3000, corners: whole}, points([0, 3000], [4000, 2700], [3900, 100], [100, 0]));
  assert.ok(place.width * place.height > 8e6);
  assert.ok(Date.now() - started < 15000, (Date.now() - started) + ' ms');
});

test('pictures are read out of the SVG by name', () => {
  const found = readSvg('<svg><image id="srhpic1" width="2" xlink:href="data:image/png;base64,AA\nBB" transform="x"></image><g><image  id="srhpic0_1_" xlink:href="data:image/jpeg;base64,CC=="/></g></svg>');
  assert.deepEqual(found, {srhpic1: {type: 'image/png', base64: 'AA\nBB'}, srhpic0: {type: 'image/jpeg', base64: 'CC=='}});
});

// Illustrator's side: which linked pictures the panel may read by itself.
const hostSource = fs.readFileSync(path.join(__dirname, '..', 'jsx', 'hostscript.jsx'), 'utf8');
const host = vm.createContext({Math});
['_srh_conceptReadImageFile', '_srh_conceptLinkedPicture', '_srh_conceptPictureCorners'].forEach((name) => {
  const start = hostSource.indexOf('function ' + name + '('), end = /\r?\n}\r?\n/.exec(hostSource.slice(start));
  assert.ok(start >= 0 && end, name);
  vm.runInContext(hostSource.slice(start, start + end.index + end[0].length), host);
});
function fakeFile(bytes) {
  const text = Buffer.from(bytes).toString('latin1');
  let at = 0;
  return {fsName: 'C:\\Jobs\\photo', open: () => true, close() {}, seek(to) {at = to;}, tell: () => at, read(count) {const part = text.slice(at, at + count); at += part.length; return part;}};
}
const be = (value) => [value >> 8, value & 255];
const segment = (marker, body) => [0xFF, marker, ...be(body.length + 2), ...body];
const jpg = (...segments) => [0xFF, 0xD8, ...segments.flat()];
const frame = (width, height, colours) => segment(0xC2, [8, ...be(height), ...be(width), colours, 0, 0, 0]);
const png = (width, height) => [0x89, 0x50, 0x4E, 0x47, 13, 10, 26, 10, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, ...be(width), 0, 0, ...be(height)];
const camera = (way) => segment(0xE1, [...Buffer.from('Exif\0\0MM\0*\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0'), way, 0, 0]);

test('a JPG or PNG is recognised by what is in it, and its size read', () => {
  const look = (bytes) => {const size = host._srh_conceptReadImageFile(fakeFile(bytes)); return size && [size.type, size.width, size.height].join(' ');};
  assert.equal(look(png(2400, 1600)), 'image/png 2400 1600');
  assert.equal(look(jpg(segment(0xE0, new Array(300).fill(0)), camera(1), segment(0xC4, [1, 2]), frame(6000, 4000, 3))), 'image/jpeg 6000 4000');
  assert.equal(look(jpg(camera(6), frame(600, 400, 3))), null, 'turned by the camera');
  assert.equal(look(jpg(frame(600, 400, 4))), null, 'CMYK');
  assert.equal(look(png(20000, 20000)), null, 'too large');
  for(const bytes of [[], [0xFF, 0xD8], jpg(segment(0xE0, [1])), Array.from(Buffer.from('%PDF-1.7 whatever'))]) assert.equal(look(bytes), null);
});

test('a linked picture gets its corners from Illustrator\'s numbers, or takes the slower way if they do not add up', () => {
  // As Illustrator 2025 gave them for a picture turned 25 degrees.
  const item = {typename: 'PlacedItem', file: fakeFile(png(2400, 1600)), boundingBox: [7591, 10241, 9991, 8641], geometricBounds: [35.346, 890.47, 524.654, 449.53]};
  const cos = Math.cos(25 * Math.PI / 180), sin = Math.sin(25 * Math.PI / 180), a = 400 / 2400, d = 300 / 1600;
  const m = {mValueA: a * cos, mValueB: -a * sin, mValueC: -d * sin, mValueD: -d * cos, mValueTX: 0, mValueTY: 0};
  m.mValueTX = 35.346 - m.mValueA * 7591 + m.mValueC * 8641; m.mValueTY = 721.423 + m.mValueB * 7591 - m.mValueD * 8641;
  item.matrix = m;
  const src = {left: 0, top: 1000, right: 1000, bottom: 0}, found = host._srh_conceptLinkedPicture(item, src);
  assert.equal(found.file, 'C:/Jobs/photo');
  [[35.346, 721.423], [397.869, 890.47], [162.132, 449.53]].forEach(([x, y], i) => {
    assert.ok(Math.abs(found.corners[i].u * 1000 - x) < 0.05 && Math.abs(1000 - found.corners[i].v * 1000 - y) < 0.05, JSON.stringify(found.corners[i]));
  });
  assert.equal(host._srh_conceptLinkedPicture(Object.assign({}, item, {geometricBounds: [0, 890, 500, 449]}), src), null);
  assert.equal(host._srh_conceptLinkedPicture({typename: 'RasterItem'}, src), null);
});
