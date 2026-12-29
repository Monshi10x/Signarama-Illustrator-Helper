const assert = require('node:assert/strict');
const test = require('node:test');
const logic = require('../js/preflight-logic');

test('straight overlap detects partial and reversed coincident geometry only', () => {
  const a = {a: [0, 0], b: [100, 0]};
  const partial = logic.lineOverlap(a, {a: [130, 0], b: [40, 0]}, 0.03, 0.1);
  assert.ok(partial);
  assert.equal(partial.length, 60);
  assert.equal(logic.lineOverlap(a, {a: [40, 1], b: [130, 1]}, 0.03, 0.1), null);
  assert.equal(logic.lineOverlap(a, {a: [50, -10], b: [50, 10]}, 0.03, 0.1), null);
});

test('Bezier curves flatten and compare asynchronously through the spatial grid', async () => {
  const segment = {a: [0, 0], c1: [25, 40], c2: [75, 40], b: [100, 0]};
  const reverse = {a: [100, 0], c1: [75, 40], c2: [25, 40], b: [0, 0]};
  assert.ok(logic.flattenCurve([segment.a, segment.c1, segment.c2, segment.b], 0.1).length > 1);
  const result = await logic.findOverlapsAsync([
    {pathIndex: 0, segments: [segment]},
    {pathIndex: 1, segments: [reverse]}
  ], {tolerancePt: 0.1, minimumPt: 0.05, gridCellPt: 15});
  assert.ok(result.issues.length > 0);
  assert.ok(result.comparedPairs > 0);
});

const outline = (points, closed) => points.slice(0, closed === false ? -1 : undefined).map((a, i) => {const b = points[(i + 1) % points.length]; return {a, c1: a, c2: b, b};});
const box = (x, y, width, height) => ({closed: true, segments: outline([[x, y], [x + width, y], [x + width, y + height], [x, y + height]])});
const line = (...points) => ({closed: false, segments: outline(points, false)});
function circle(x, y, r) {
  const k = r * 0.5522847498, at = (dx, dy) => [x + dx, y + dy];
  return {closed: true, segments: [
    {a: at(r, 0), c1: at(r, k), c2: at(k, r), b: at(0, r)}, {a: at(0, r), c1: at(-k, r), c2: at(-r, k), b: at(-r, 0)},
    {a: at(-r, 0), c1: at(-r, -k), c2: at(-k, -r), b: at(0, -r)}, {a: at(0, -r), c1: at(k, -r), c2: at(r, -k), b: at(r, 0)}]};
}
const crossings = (...paths) => logic.findCrossingsAsync(paths.map((path, pathIndex) => Object.assign({pathIndex}, path)), {tolerancePt: 0.0567});

for(const [name, paths, expected] of [
  ['two boxes overlapping at a corner', [box(0, 0, 10, 10), box(5, 5, 10, 10)], [0, 1]],
  ['a cross of two long boxes', [box(0, 0, 100, 10), box(70, -10, 10, 70)], [0, 1]],
  ['boxes lined up exactly, half over each other', [box(0, 0, 10, 10), box(5, 0, 10, 10)], [0, 1]],
  ['a diamond through the corners of a box', [box(0, 0, 10, 10), {closed: true, segments: outline([[-5, -5], [15, 15], [20, 0]])}], [0, 1]],
  ['overlapping circles, with another clear of them', [circle(0, 0, 50), circle(500, 0, 50), circle(60, 0, 50)], [0, 2]],
  ['an open line through a box', [box(0, 0, 10, 10), line([-5, 5], [15, 5])], [0, 1]],
  ['two open lines crossing', [line([0, 0], [10, 10]), line([0, 10], [10, 0])], [0, 1]],
  ['a hole inside a shape', [box(0, 0, 100, 100), circle(50, 50, 20)], []],
  ['a hole touching the edge from inside', [box(0, 0, 100, 100), box(0, 20, 30, 30)], []],
  ['panels sharing an edge', [box(0, 0, 10, 10), box(10, 0, 10, 10)], []],
  ['circles just touching', [circle(0, 0, 50), circle(100, 0, 50)], []],
  ['the same line twice (check 1 finds that)', [circle(0, 0, 50), circle(0, 0, 50)], []],
  ['lines meeting at their ends', [line([0, 0], [10, 0]), line([10, 0], [10, 10])], []],
  ['no contours', [], []]
]) test('overlapping cut contours: ' + name, async () => assert.deepEqual(await crossings(...paths), expected));

test('thousands of cut contours are compared quickly', async () => {
  const paths = [box(-100, -100, 12000, 12000)];
  for(let i = 0; i < 2500; i++) paths.push(circle((i % 50) * 200, Math.floor(i / 50) * 200, 80));
  paths.push(circle(100, 0, 80));
  const started = Date.now();
  assert.deepEqual(await crossings(...paths), [1, 2, 2501]);
  assert.ok(Date.now() - started < 10000, 'took ' + (Date.now() - started) + ' ms');
});
