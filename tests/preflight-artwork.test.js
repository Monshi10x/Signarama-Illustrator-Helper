const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

// Preflight steps 2 to 5, run against a small stand-in for Illustrator.
const host = fs.readFileSync(path.join(__dirname, '..', 'jsx', 'hostscript.jsx'), 'utf8');
const cmyk = (cyan, magenta, yellow, black) => ({typename: 'CMYKColor', cyan, magenta, yellow, black});
const rgb = (red, green, blue) => ({typename: 'RGBColor', red, green, blue});
const spot = (name, color, tint) => ({typename: 'SpotColor', spot: {name, color}, tint});
const gradient = (...stops) => ({typename: 'GradientColor', gradient: {gradientStops: stops.map(([color, opacity]) => ({color, opacity: opacity === undefined ? 100 : opacity}))}});
const PLAIN = cmyk(0, 0, 0, 100), RICH = cmyk(60, 60, 60, 100);

function open({paths = [], texts = [], mode = 'CMYK', extra = {}}) {
  const doc = Object.assign({typename: 'Document', name: 'Sign.ai', documentColorSpace: mode, selection: []}, extra);
  const layer = {typename: 'Layer', name: 'Art', visible: true, printable: true, parent: doc};
  doc.pathItems = paths.map(item => Object.assign({typename: 'PathItem', filled: !!item.fillColor, stroked: !!item.strokeColor, parent: layer}, item));
  doc.textFrames = texts.map((item) => {
    const letters = (item.colours || [cmyk(0, 100, 0, 0)]).map(fillColor => ({characterAttributes: {fillColor}}));
    return Object.assign({typename: 'TextFrame', parent: layer, textRange: {characters: letters, characterAttributes: letters[0].characterAttributes}}, item);
  });
  const app = {documents: {length: 1}, activeDocument: doc, convertSampleColor(from, v, to) {
    if(to === 'RGB') return [0, 1, 2].map(i => 255 * (1 - v[i] / 100) * (1 - v[3] / 100));
    throw new Error('use the fallback');
  }};
  const context = {app, $: {global: {}, writeln() { }}, DocumentColorSpace: {RGB: 'RGB', CMYK: 'CMYK'}, ColorSpace: {RGB: 'RGB', CMYK: 'CMYK', GRAY: 'GRAY'}, ColorConvertPurpose: {}, JSON, Math};
  vm.createContext(context);
  vm.runInContext(host, context);
  const options = {cutColourName: 'CutContour', target: {c: 60, m: 60, y: 60, k: 100}};
  const scan = (check) => {
    let start = 0, hits = [], cutContours = 0, page;
    do {
      page = JSON.parse(context.signarama_helper_preflight_scan(JSON.stringify(Object.assign({check, start}, options))));
      assert.ok(page.done || page.position > start, 'moves on');
      hits = hits.concat(page.hits); cutContours += page.cutContours; start = page.position;
    } while(!page.done);
    return Object.assign(page, {hits, cutContours});
  };
  const select = (check, page) => context.signarama_helper_preflight_selectFound(JSON.stringify(Object.assign({check, indices: page.hits.map(h => h.index), fingerprint: page.fingerprint}, options)));
  return {doc, layer, scan, select};
}
const layerOf = (props) => Object.assign({typename: 'Layer', name: 'L', visible: true, printable: true, parent: {typename: 'Document'}}, props);

test('live text is found, but not empty, hidden, non-printing or our own label text', () => {
  const {scan} = open({texts: [
    {contents: 'Open 7 days'}, {contents: ' \r'}, {contents: 'Locked', locked: true}, {contents: 'Hidden', hidden: true},
    {contents: 'x', parent: {typename: 'GroupItem', hidden: true, parent: layerOf()}},
    {contents: 'x', parent: layerOf({visible: false})}, {contents: 'x', parent: layerOf({printable: false})}, {contents: 'x', parent: layerOf({name: 'SRH Cutfile Labels'})}
  ]});
  assert.deepEqual(scan('text').hits, [{index: 0, label: 'Open 7 days'}, {index: 2, label: 'Locked'}]);
});

test('artwork with all its text outlined passes, and says what it could not see into', () => {
  const page = open({paths: [{fillColor: RICH}], extra: {placedItems: [1, 2], symbolItems: [1], rasterItems: [1]}}).scan('text');
  assert.deepEqual(page.hits, []);
  assert.deepEqual(page.notChecked, ['2 linked files', '1 symbol']);
});

test('blacks that are not rich are found in fills, strokes, gradients and spots', () => {
  const {scan} = open({paths: [
    {fillColor: PLAIN}, {strokeColor: PLAIN}, {fillColor: gradient([cmyk(0, 100, 0, 0)], [PLAIN])}, {fillColor: spot('House black', PLAIN, 100)},
    {fillColor: cmyk(100, 0, 0, 100)}, {fillColor: cmyk(75, 68, 67, 90)}, {fillColor: PLAIN, locked: true}
  ]});
  const hits = scan('black').hits;
  assert.deepEqual(hits.map(h => h.index), [0, 1, 2, 3, 4, 5, 6]);
  assert.equal(hits[0].label, 'C0 M0 Y0 K100');
  assert.equal(hits[2].label, 'C0 M0 Y0 K100 in a gradient');
});

test('rich black, greys, colours, tints, cut lines, hidden and unused colours pass', () => {
  const {scan} = open({paths: [
    {fillColor: RICH}, {fillColor: cmyk(55, 65, 60, 98)}, {fillColor: cmyk(0, 0, 0, 60)}, {fillColor: cmyk(0, 100, 100, 0)}, {fillColor: cmyk(100, 90, 0, 40)},
    {fillColor: spot('House black', PLAIN, 20)}, {strokeColor: spot('cutcontour', PLAIN, 100)}, {fillColor: PLAIN, hidden: true}, {fillColor: PLAIN, filled: false},
    {fillColor: PLAIN, guides: true}, {fillColor: gradient([RICH], [PLAIN, 0])}
  ]});
  assert.deepEqual(scan('black').hits, []);
});

test('a black letter in the middle of coloured text is found, and RGB black always is', () => {
  assert.equal(open({texts: [{contents: 'abc', colours: [RICH, PLAIN, RICH]}]}).scan('black').hits.length, 1);
  const hits = open({mode: 'RGB', paths: [{fillColor: rgb(0, 0, 0)}, {fillColor: rgb(60, 60, 60)}]}).scan('black').hits;
  assert.deepEqual(hits, [{index: 0, label: 'RGB 0 0 0'}]);
});

test('Select Issues picks only what is still wrong, and refuses once artwork is added', () => {
  const {doc, scan, select} = open({paths: [{fillColor: RICH}, {fillColor: PLAIN}, {fillColor: PLAIN}, {fillColor: PLAIN, locked: true}]});
  const page = scan('black');
  doc.pathItems[2].fillColor = RICH;
  assert.equal(select('black', page), 'Selected 1 item. 1 is locked: unlock to select.');
  assert.deepEqual(doc.pathItems.map(p => !!p.selected), [false, true, false, false]);
  doc.pathItems.push({});
  assert.match(select('black', page), /^Error: The artwork has changed/);
});

test('large artwork is scanned once each, over several calls', () => {
  const {scan} = open({paths: Array.from({length: 5000}, () => ({fillColor: PLAIN}))});
  const hits = scan('black').hits;
  assert.equal(hits.length, 5000);
  assert.equal(new Set(hits.map(h => h.index)).size, 5000);
});

const cut = (points, props) => Object.assign({
  strokeColor: spot('CutContour', cmyk(0, 100, 0, 0), 100), closed: true,
  pathPoints: points.map(anchor => ({anchor, leftDirection: anchor, rightDirection: anchor}))
}, props);
const MM = 72 / 25.4;

test('cut contours that are not closed are found, with the size of the gap', () => {
  const box = [[0, 0], [100, 0], [100, 100], [0, 100]];
  const page = open({paths: [
    cut(box), cut(box, {closed: false}), cut(box.concat([[0, 0]]), {closed: false}), cut([[0, 0], [2.34 * MM, 0]], {closed: false, locked: true}),
    cut(box, {closed: false, hidden: true}), cut(box, {closed: false, strokeColor: PLAIN}), cut([[0, 0]], {closed: false}),
    cut(box, {closed: false, parent: layerOf({printable: false})}), cut(box, {closed: false, parent: layerOf({visible: false})})
  ]}).scan('open');
  assert.deepEqual(page.hits, [
    {index: 1, label: 'gap of 35.3 mm'}, {index: 2, label: 'ends touch but not joined'}, {index: 3, label: 'gap of 2.3 mm'}, {index: 7, label: 'gap of 35.3 mm'}
  ]);
  assert.equal(page.cutContours, 5);
});

test('every cut contour is read with its curves, and can be selected', () => {
  const {scan, select} = open({paths: [{fillColor: RICH}, cut([[0, 0], [10, 0], [10, 10]]), cut([[0, 0], [10, 0], [10, 10]], {closed: false})]});
  const page = scan('contour');
  assert.deepEqual(page.hits.map(h => [h.index, h.closed, h.segments.length]), [[1, true, 3], [2, false, 2]]);
  assert.deepEqual(page.hits[0].segments[2], {a: [10, 10], c1: [10, 10], c2: [0, 0], b: [0, 0]});
  assert.equal(select('contour', page), 'Selected 2 items.');
});
