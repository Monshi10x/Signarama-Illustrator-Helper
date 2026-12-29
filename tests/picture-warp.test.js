const assert = require('node:assert/strict');
const test = require('node:test');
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
