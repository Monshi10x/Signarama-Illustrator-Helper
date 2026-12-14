const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const host = fs.readFileSync(path.join(__dirname, '..', 'jsx', 'hostscript.jsx'), 'utf8');
const main = fs.readFileSync(path.join(__dirname, '..', 'js', 'main.js'), 'utf8');
const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');

// Returns the source of a top-level hostscript function by matching braces.
function hostFunction(name) {
  const start = host.indexOf('function ' + name + '(');
  assert.notEqual(start, -1, name + ' must exist');
  let depth = 0;
  for(let i = host.indexOf('{', start); i < host.length; i++) {
    if(host[i] === '{') depth++;
    else if(host[i] === '}' && --depth === 0) return host.slice(start, i + 1);
  }
  throw new Error('unbalanced ' + name);
}

function loadHost(names, globals) {
  const ctx = vm.createContext(Object.assign({JSON, Math, Date, Number, String}, globals || {}));
  vm.runInContext(names.map(hostFunction).join('\n'), ctx);
  return ctx;
}

test('one-pass polyline sampling matches sampling each distance from the start', () => {
  const ctx = loadHost(['_srh_letter_pointAndTangentAtDistance', '_srh_letter_samplePolyline']);
  const points = [{x: 0, y: 0}, {x: 10, y: 0}, {x: 10, y: 0}, {x: 10, y: 5}, {x: -3, y: 9}, {x: -3, y: 9}];
  const distances = [0, 0.5, 9.99, 10, 12, 15, 20, 28.6, 40];
  const batch = ctx._srh_letter_samplePolyline(points, distances);
  distances.forEach((d, i) => {
    const single = ctx._srh_letter_pointAndTangentAtDistance(points, d);
    assert.deepEqual(JSON.parse(JSON.stringify(batch[i])), JSON.parse(JSON.stringify(single)), 'distance ' + d);
  });
  assert.deepEqual(Array.from(ctx._srh_letter_samplePolyline([{x: 1, y: 1}], [0, 1])), [null, null]);
});

test('path sampling reads each path point from Illustrator only once', () => {
  const ctx = loadHost(['_dim_dist2', '_dim_cubicPoint', '_dim_estimateCubicLength', '_dim_readPathPoints', '_dim_pathToPolygonPoints'], {
    _dim_mm2pt: mm => mm * 72 / 25.4
  });
  let reads = 0;
  const corner = (x, y) => ({anchor: [x, y], leftDirection: [x, y], rightDirection: [x, y]});
  const raw = [corner(0, 0), corner(100, 0), corner(100, 50), corner(0, 50)];
  const pathPoints = new Proxy(raw, {get(target, key) {
    if(/^\d+$/.test(String(key))) reads++;
    return target[key];
  }});
  const poly = ctx._dim_pathToPolygonPoints({pathPoints, closed: true}, {stepPt: 25});
  assert.equal(reads, 4);
  assert.equal(poly.length, 13);
  assert.deepEqual(JSON.parse(JSON.stringify(poly[poly.length - 1])), {x: 0, y: 0});
  assert.deepEqual(JSON.parse(JSON.stringify(poly[4])), {x: 100, y: 0});
});

function mockColourDoc() {
  const conversions = {count: 0};
  const visibleLayer = {typename: 'Layer', locked: false, visible: true, parent: {typename: 'Document'}};
  const hiddenParent = {typename: 'Layer', locked: false, visible: false, parent: {typename: 'Document'}};
  const hiddenChild = {typename: 'Layer', locked: false, visible: true, parent: hiddenParent};
  const cmyk = (c, m, y, k) => ({typename: 'CMYKColor', cyan: c, magenta: m, yellow: y, black: k});
  const pathItem = (fill, layer, extra) => Object.assign({typename: 'PathItem', filled: true, stroked: false, fillColor: fill, layer, locked: false, hidden: false}, extra || {});
  const pathItems = [];
  for(let i = 0; i < 300; i++) pathItems.push(pathItem(cmyk(0, 100, 100, 0), visibleLayer));
  pathItems.push(pathItem(cmyk(100, 0, 0, 0), visibleLayer, {stroked: true, strokeColor: cmyk(0, 0, 0, 100)}));
  pathItems.push(pathItem(cmyk(0, 0, 100, 0), hiddenChild));
  pathItems.push(pathItem(cmyk(0, 50, 0, 0), visibleLayer, {hidden: true}));
  const textFrames = [{typename: 'TextFrame', locked: false, hidden: false, layer: visibleLayer,
    textRange: {characterAttributes: {fillColor: cmyk(0, 100, 100, 0), strokeColor: {typename: 'NoColor'}}}}];
  const doc = {name: 'Mock.ai', documentColorSpace: 'CMYK', pathItems, textFrames, get fullName() {throw new Error('unsaved');}};
  const globals = {
    app: {documents: {length: 1}, activeDocument: doc, convertSampleColor(_from, values) {conversions.count++; return [255 - values[0], 255 - values[1], 255 - values[2]];}},
    DocumentColorSpace: {RGB: 'RGB', CMYK: 'CMYK'},
    ColorSpace: {CMYK: 'CMYK', RGB: 'RGB', GRAY: 'GRAY'},
    ColorConvertPurpose: {defaultpurpose: 'default'},
    _srh_round: (v, d) => Number(Number(v).toFixed(d))
  };
  return {globals, conversions, doc};
}

const colourScanFunctions = ['_srh_colorToCmyk', '_srh_colorToRgb', '_srh_cmykToHex', '_srh_rgbToHex', '_srh_colorKey', '_srh_rgbKey', '_srh_rgbLabel', '_srh_cmykLabel',
  '_srh_documentColourFingerprint', 'signarama_helper_getDocumentColorFingerprint', '_srh_colourRawKey', '_srh_colourScanConvert', '_srh_colourScanAdd',
  '_srh_colourScanLayerUsable', 'signarama_helper_beginDocumentColorScan', 'signarama_helper_stepDocumentColorScan'];

test('colour scan lists each colour once, converts each distinct colour once, and skips hidden layers', () => {
  const mock = mockColourDoc();
  const ctx = loadHost(colourScanFunctions, mock.globals);
  vm.runInContext('var _srhColourScanState = null;', ctx);
  const begin = JSON.parse(ctx.signarama_helper_beginDocumentColorScan());
  assert.equal(begin.total, 304);
  assert.equal(begin.done, false);
  let step;
  do {step = JSON.parse(ctx.signarama_helper_stepDocumentColorScan(150));} while(!step.done);
  const rows = step.colors.map(c => c.type + ' ' + c.key).sort();
  assert.deepEqual(rows, ['fill 0,100,100,0', 'fill 100,0,0,0', 'stroke 0,0,0,100']);
  assert.equal(mock.conversions.count, 3, 'one CMYK→hex conversion per distinct colour, not per object');
  assert.equal(step.fingerprint, 'Mock.ai|CMYK|303|1');
  assert.equal(ctx.signarama_helper_getDocumentColorFingerprint(), step.fingerprint);
});

test('colour scan step stops after its time budget and resumes', () => {
  const mock = mockColourDoc();
  const ctx = loadHost(colourScanFunctions, mock.globals);
  let now = 0;
  ctx.Date = class {getTime() {now += 5; return now;}};
  vm.runInContext('var _srhColourScanState = null;', ctx);
  ctx.signarama_helper_beginDocumentColorScan();
  const first = JSON.parse(ctx.signarama_helper_stepDocumentColorScan(20));
  assert.equal(first.done, false);
  assert.ok(first.position > 0 && first.position < 304, 'stopped part-way at ' + first.position);
  let step = first;
  while(!step.done) step = JSON.parse(ctx.signarama_helper_stepDocumentColorScan(20));
  assert.equal(step.position, 304);
});

test('LED artwork is imported once per run and duplicated for each LED', () => {
  assert.equal((host.match(/createFromFile\(svgFile\)/g) || []).length, 1);
  assert.match(hostFunction('_srh_letter_makeLedTemplate'), /createFromFile\(svgFile\)/);
  assert.match(hostFunction('_srh_letter_drawModule'), /ledTemplate\.duplicate\(ledLayer/);
  assert.match(hostFunction('signarama_helper_addLedsToPath'), /_srh_letter_removeLedTemplate\(ledTemplate, ledSvgFile\)/);
  assert.match(hostFunction('signarama_helper_drawLetterLayout'), /_srh_letter_removeLedTemplate\(ledTemplate, ledSvgFile\)/);
});

test('letter layout redraws once per offset pass and only logs steps when asked', () => {
  const layout = hostFunction('signarama_helper_drawLetterLayout');
  assert.equal((layout.match(/app\.redraw\(\)/g) || []).length, 1);
  assert.doesNotMatch(hostFunction('_srh_letter_prepareOffset') + hostFunction('_srh_letter_finishOffset'), /app\.redraw/);
  assert.match(layout, /_srh_letterDebugLines = opts\.debug \? \[\] : null;/);
  assert.match(layout, /doc\.selection = originalSelection;/);
  const unguarded = host.split('\n').filter(line => /_srh_letterDbg\(/.test(line) && !/if\(_srh_letterDebugLines\)|function _srh_letterDbg/.test(line));
  assert.deepEqual(unguarded, []);
  assert.match(html, /id="letterDebugLog"/);
  assert.match(main, /debug: !!\(\$\('letterDebugLog'\)/);
});

test('panel log appends lines instead of rewriting the whole log', () => {
  assert.doesNotMatch(main, /textContent \+= String\(line\)/);
  assert.match(main, /el\.appendChild\(document\.createTextNode\(String\(line\) \+ '\\n'\)\)/);
});

test('Colours tab reuses the last scan when opened and rich black only redraws', () => {
  assert.match(main, /tabId === 'tab-colours'[\s\S]{0,80}window\.refreshColours\(\{useCache: true\}\)/);
  assert.match(main, /signarama_helper_getDocumentColorFingerprint\(\)/);
  assert.match(main, /refreshColours\(\{rerenderOnly: true\}\)/);
  assert.match(main, /btnRefreshColours[\s\S]{0,80}refreshColours\(\{showToastOnComplete: true\}\)/);
  assert.doesNotMatch(main, /Colours: row values/);
});

test('letter offsets expand single paths and never place LEDs on the un-offset outline', () => {
  // PathItem has its own .length (the path length), so "items.length ? items : [items]"
  // treated a single path as a list and selected nothing to expand.
  assert.doesNotMatch(host, /var list = items\.length \? items : \[items\];/);
  assert.equal((host.match(/var list = \(items instanceof Array\) \? items : \[items\];/g) || []).length, 3);
  // Object > Expand after Expand Appearance left the selection invalid.
  assert.doesNotMatch(hostFunction('_srh_letterExpandSelection'), /'expand'\)/);
  const finish = hostFunction('_srh_letter_finishOffset');
  assert.match(finish, /if\(!expandedItems \|\| !expandedItems\.length\) \{[\s\S]{0,200}return \[\];/);
  assert.doesNotMatch(finish, /roots\.push\(working\)/);
  assert.match(finish, /_srh_letter_shapeKey\(found\[fi\]\)/);
});

test('letter offsets work on a fill-only copy so stroke-only letters still offset', () => {
  const prep = hostFunction('_srh_letter_prepareOffset');
  assert.ok(prep.indexOf('_srh_letter_makeFillOnly(working)') > -1);
  assert.ok(prep.indexOf('_srh_letter_makeFillOnly(working)') < prep.indexOf('applyEffect'));
  const fillOnly = hostFunction('_srh_letter_makeFillOnly');
  assert.match(fillOnly, /item\.filled = true/);
  assert.match(fillOnly, /item\.stroked = false/);
});

test('Colours Apply sends every change in one call and swaps colours correctly', () => {
  const ctx = loadHost(['_srh_colorToCmyk', '_srh_colorToRgb', '_srh_colorKey', '_srh_rgbKey', '_srh_rgbToHex', '_srh_colourRawKey',
    '_srh_colourScanLayerUsable', '_srh_rgbClose', '_srh_buildColourChange', 'signarama_helper_replaceColors'], {
    _srh_round: (v, d) => Number(Number(v).toFixed(d)),
    CMYKColor: class {constructor() {this.typename = 'CMYKColor';}},
    RGBColor: class {constructor() {this.typename = 'RGBColor';}},
    ColorSpace: {CMYK: 'CMYK', RGB: 'RGB', GRAY: 'GRAY'},
    ColorConvertPurpose: {defaultpurpose: 'default'},
    isNaN
  });
  const layer = {typename: 'Layer', locked: false, visible: true, parent: {typename: 'Document'}};
  const cmyk = (c, m, y, k) => ({typename: 'CMYKColor', cyan: c, magenta: m, yellow: y, black: k});
  const red = () => cmyk(0, 100, 100, 0), blue = () => cmyk(100, 100, 0, 0);
  const pathItems = [];
  for(let i = 0; i < 6; i++) pathItems.push({typename: 'PathItem', filled: true, stroked: false, fillColor: i % 2 ? red() : blue(), layer, locked: false, hidden: false});
  ctx.app = {documents: {length: 1}, activeDocument: {pathItems, textFrames: []}, convertSampleColor: () => [0, 0, 0]};
  const res = ctx.signarama_helper_replaceColors(JSON.stringify({changes: [
    {fromKey: '0,100,100,0', fromType: 'fill', fromMode: 'CMYK', toCmyk: {c: 100, m: 100, y: 0, k: 0}},
    {fromKey: '100,100,0,0', fromType: 'fill', fromMode: 'CMYK', toCmyk: {c: 0, m: 100, y: 100, k: 0}}
  ]}));
  assert.deepEqual(JSON.parse(res), {updated: 6, counts: [3, 3]});
  assert.deepEqual(pathItems.map(p => p.fillColor.cyan), [0, 100, 0, 100, 0, 100], 'red and blue swapped, not merged');
  assert.match(main, /signarama_helper_replaceColors\("' \+ payload \+ '"\)/);
  assert.equal((main.match(/signarama_helper_replaceColor\(/g) || []).length, 0, 'panel no longer replaces one colour per call');
  assert.match(main, /const result = parseHostResult\(res\);/);
});

test('bleed and nesting use the real Outline Stroke command', () => {
  assert.doesNotMatch(host, /executeMenuCommand\('Outline Stroke'\)/);
  assert.match(hostFunction('_srh_outlineStrokeSelection'), /executeMenuCommand\('OffsetPath v22'\)/);
});

test('selection is read once, and background polls do not pile up', () => {
  assert.doesNotMatch(host, /for\(var \w+ = 0; \w+ < doc\.selection\.length;/);
  assert.match(hostFunction('_srh_selectionArray'), /sel = doc \? doc\.selection : null/);
  assert.doesNotMatch(hostFunction('_srh_conceptDistortPath'), /pathItem\.pathPoints\[i\]/);
  assert.match(main, /if\(!force && isHostBusy\(\)\) return;/);
  assert.match(main, /if\(captureInFlight\) return;[\s\S]{0,300}captureInFlight = false;/);
  assert.match(main, /if\(applyInFlight\) return;[\s\S]{0,800}applyInFlight = false;/);
  assert.match(hostFunction('_srh_findAllLightboxData'), /_srh_getLightboxTag\(it, nm\)/);
});

test('Dimensions never scans every page item for the selection, and skips no-op restores', () => {
  const ctx = loadHost(['_srh_selectionArray', '_dim_captureSelection', '_dim_selectionMatches', '_dim_restoreSelection'], {Array});
  vm.runInContext('var _dim_lastSelectionCount = 0;', ctx);
  const a = {name: 'a'}, b = {name: 'b'};
  let assigned = 0;
  let current = [];
  const doc = {
    get pageItems() {throw new Error('pageItems must not be scanned');},
    get selection() {return current.slice();},
    set selection(v) {assigned++; current = v ? Array.from(v) : [];}
  };
  ctx.app = {activeDocument: doc};
  assert.equal(ctx._dim_captureSelection().length, 0, 'empty selection reads no page items');
  current = [a, b];
  const cap = ctx._dim_captureSelection();
  assert.equal(cap.length, 2);
  assert.equal(vm.runInContext('_dim_lastSelectionCount', ctx), 2);
  ctx._dim_restoreSelection(cap);
  assert.equal(assigned, 0, 'unchanged selection is not reassigned');
  current = [b];
  ctx._dim_restoreSelection(cap);
  assert.equal(assigned, 1, 'changed selection is restored');
  assert.deepEqual(current, [a, b]);
  current = {typename: 'TextRange', length: 5};
  assert.equal(ctx._dim_captureSelection().length, 0, 'a text selection is not objects');
  assert.doesNotMatch(host, /selectionCount: _dim_captureSelection\(\)/, 'measures reuse the captured count');
  assert.match(host, /this\.atlas_dimensions_hasSelection = function\(\) \{[\s\S]{0,200}sel instanceof Array && sel\.length/);
});

test('Create Proof for Selected uses the scaler\'s copy instead of scanning the document', () => {
  const scaler = hostFunction('signarama_helper_duplicateOutlineScaleA4');
  assert.match(scaler, /_srh_lastA4FitCopy = null;/);
  assert.match(scaler, /_srh_lastA4FitCopy = grp;/);
  assert.doesNotMatch(scaler, /seen\.push/, 'stroke walk is not quadratic');
  const proof = hostFunction('signarama_helper_corebridge_createProofForSelected');
  assert.match(proof, /var scaledCopy = _srh_lastA4FitCopy;/);
  assert.doesNotMatch(proof, /_collectNamedItems\(sourceDoc/);
});

test('QR placement never leaves an alert dialog or an empty placed item behind', () => {
  const ctx = loadHost(['_srh_placeFileQuietly'], {UserInteractionLevel: {DONTDISPLAYALERTS: 'quiet'}});
  const levels = [];
  let removed = 0;
  ctx.app = {userInteractionLevel: 'loud'};
  const doc = {placedItems: {add() {
    return {
      remove() {removed++;},
      set file(f) {levels.push(ctx.app.userInteractionLevel); if(f === 'bad.svg') throw new Error('cannot be placed');}
    };
  }}};
  assert.throws(() => ctx._srh_placeFileQuietly(doc, 'bad.svg'), /cannot be placed/);
  assert.equal(removed, 1);
  assert.equal(ctx.app.userInteractionLevel, 'loud', 'alert level restored after a failure');
  ctx._srh_placeFileQuietly(doc, 'good.png');
  assert.deepEqual(levels, ['quiet', 'quiet']);
  assert.equal(ctx.app.userInteractionLevel, 'loud');
  assert.equal((host.match(/placed\.file = tmpFile;/g) || []).length, 0);
});

test('Corebridge follow-up requests run in parallel and keep their order', () => {
  assert.match(main, /Promise\.all\(quoteLevelCalls\.map\(\(call\) => settle\(call, fetchCorebridgeQuoteLevelData\)\)\)/);
  assert.match(main, /Promise\.all\(productNotesCalls\.map\(\(call\) => settle\(call, fetchCorebridgeProductNotesAll\)\)\)/);
  assert.doesNotMatch(main, /const quoteData = await fetchCorebridgeQuoteLevelData\(call\);/);
});

test('the panel warms the Corebridge proxy on open unless the Proofs tab already fetches', () => {
  assert.match(main, /scheduleCorebridgeInitialFetch\(\);\r?\n    \} else \{\r?\n      warmCorebridgeProxy\(\);/);
  assert.match(main, /function warmCorebridgeProxy\(\) \{\r?\n      if\(corebridgeFetchPromise\) return;[\s\S]{0,200}corebridgePrimaryDataUrl\(\) \+ '\?warmup=1/);
});
