'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const read = (...p) => fs.readFileSync(path.join(__dirname, '..', ...p), 'utf8');
const main = read('js', 'main.js'), html = read('index.html'), host = read('jsx', 'hostscript.jsx');
const bleed = host.slice(host.indexOf('/* ---------------- Bleed + Cutline'), host.indexOf('function _srh_transform_getBounds'));

test('Bleed + Cutline selects one group per command and hides Illustrator warnings', () => {
  assert.equal((bleed.match(/\.selected = true/g) || []).length, 1);
  assert.match(bleed, /DONTDISPLAYALERTS/); assert.match(bleed, /finally \{\s*app\.userInteractionLevel = previousAlerts/);
  assert.ok(bleed.indexOf('sources[i].move(originalGroup') > bleed.indexOf('strokeGroup.remove()'), 'originals move last');
});

test('every bleed option in the panel is sent to Illustrator', () => {
  for(const id of ['pathBleedAmount', 'pathBleedCutline', 'pathBleedOutlineText', 'pathBleedOutlineStroke', 'pathBleedAutoWeld', 'pathBleedAutoCloseOpen', 'pathBleedWeedBorder', 'pathBleedWeedOffset', 'pathBleedWeedWidth', 'pathBleedStatus']) {assert.match(html, new RegExp('id="' + id + '"')); assert.ok(main.includes("$('" + id + "')"), id);}
  for(const key of ['weedBorder', 'weedOffsetMm', 'weedWidthMm']) assert.ok(main.includes(key + ': ' + key));
});

test('gradient stops move inwards by exactly the bleed', () => {
  const path4 = (l, r) => ({typename: 'PathItem', pathPoints: [[l, 0], [r, 0], [r, -10], [l, -10]].map((p) => ({anchor: p, leftDirection: p, rightDirection: p}))});
  const stops = [{rampPoint: 0, midPoint: 50}, {rampPoint: 50, midPoint: 30}, {rampPoint: 100, midPoint: 50}];
  const colour = (l, length, g) => ({typename: 'GradientColor', gradient: g, angle: 0, origin: [l, 0], length, matrix: {mValueA: 1, mValueB: 0, mValueC: 0, mValueD: 1, mValueTX: 0, mValueTY: 0}});
  const doc = {gradients: {add: () => {const list = [{}, {}]; list.add = () => list.push({}); return {gradientStops: list};}}};
  const context = vm.createContext({GradientType: {RADIAL: 'r', LINEAR: 'l'}, Math, Number}); vm.runInContext(bleed, context);
  const before = path4(100, 200), after = path4(90, 210); before.fillColor = colour(100, 100, {name: 'g', type: 'l', gradientStops: stops}); after.fillColor = colour(90, 120, before.fillColor.gradient);
  assert.equal(context._srh_bleedKeepGradient(doc, before, after, {}), true);
  assert.deepEqual(Array.from(after.fillColor.gradient.gradientStops, (s) => s.rampPoint), [8.333, 50, 91.667]);
});

test('Proofs only asks the server when someone opens the tab', () => {
  assert.doesNotMatch(main, /warmCorebridgeProxy|preloadCorebridgePartSearchEntries|executeSecondaryFetches: true/);
  assert.match(main, /activate\(t\.getAttribute\('data-tab'\), true\)/); assert.match(main, /if\(settings\.__activeTab && activateTabFn\) activateTabFn\(String\(settings\.__activeTab\)\);/);
  assert.match(main, /const CB_REUSE_MS = 10 \* 60 \* 1000;/); assert.match(main, /Date\.now\(\) - corebridgeLastFetchAt < CB_REUSE_MS\) return;/);
  assert.equal((main.match(/ensureCorebridgePartThicknesses\(\)/g) || []).length, 2, 'defined once, used once, when a proof is made');
  // Custom headers double every request with a permission check.
  assert.doesNotMatch(main, /pragma: 'no-cache'|'cache-control'/);
});
