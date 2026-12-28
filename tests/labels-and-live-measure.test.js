const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

// The host script itself, run against a small stand-in for Illustrator.
const host = fs.readFileSync(path.join(__dirname, '..', 'jsx', 'hostscript.jsx'), 'utf8');

function textFrame(name) {
  const frame = {name: name || '', note: '', contents: '', size: 12, scale: 1, x: 0, top: 0, writes: 0};
  const attributes = {
    get size() {return frame.size;},
    set size(value) {if(value > 1296 || value < 0.1) throw new Error('size out of range'); frame.size = value; frame.writes++;}
  };
  frame.textRange = {characterAttributes: attributes, paragraphAttributes: {}};
  Object.defineProperty(frame, 'visibleBounds', {get() {
    const height = frame.size * frame.scale;
    return [frame.x, frame.top, frame.x + frame.contents.length * height / 2, frame.top - height];
  }});
  frame.translate = (dx, dy) => {frame.x += dx; frame.top += dy; frame.writes++;};
  frame.resize = (percent) => {frame.scale *= percent / 100;};
  return frame;
}

function illustrator(options) {
  const layers = [];
  layers.getByName = (name) => {const found = layers.find(l => l.name === name); if(!found) throw new Error('none'); return found;};
  layers.add = () => {const frames = []; frames.add = () => {const f = textFrame(); frames.push(f); return f;}; const layer = {name: '', textFrames: frames, visible: true, locked: false, zOrder() { }}; layers.push(layer); doc.activeLayer = layer; return layer;};
  const doc = {fullName: {fsName: options.path || 'C:\\Jobs\\Sign.ai'}, artboards: (options.artboards || []).map(r => ({artboardRect: r})), layers, pathItems: {length: 0}, selection: []};
  layers.add().name = 'Layer 1';
  const app = {documents: {length: 1}, activeDocument: doc, selectTool() { }};
  const context = {app, $: {global: {}, fileName: '', writeln() { }}, Transformation: {CENTER: 0}, Justification: {CENTER: 0}, RGBColor: function() { }, ZOrderMethod: {}, JSON, Math, Array, console};
  vm.createContext(context);
  vm.runInContext(host, context);
  return {doc, app, context};
}

for(const [name, rect] of [['tiny', [0, 100, 60, 0]], ['A4', [0, 842, 595, 0]], ['wide sign', [0, 2000, 14000, 0]], ['tall banner', [500, 16000, 2500, 0]]]) {
  test('a file path label is 80% of a ' + name + ' artboard', () => {
    const {doc, context} = illustrator({artboards: [rect]});
    context.signarama_helper_addFilePathTextToArtboards();
    const label = doc.layers.getByName('SRH Cutfile Labels').textFrames[0];
    const b = label.visibleBounds;
    const width = rect[2] - rect[0];
    assert.ok(Math.abs((b[2] - b[0]) / width - 0.8) < 0.01, 'width ' + (b[2] - b[0]) / width);
    assert.ok(Math.abs((b[0] + b[2]) / 2 - (rect[0] + rect[2]) / 2) < width * 0.001);
    assert.ok(b[1] < rect[1] && b[3] > rect[3], 'inside the artboard');
  });
}

test('a short path on a huge artboard goes past the largest type size', () => {
  const {doc, context} = illustrator({artboards: [[0, 9000, 14000, 0]], path: 'A.ai'});
  context.signarama_helper_addFilePathTextToArtboards();
  const b = doc.layers.getByName('SRH Cutfile Labels').textFrames[0].visibleBounds;
  assert.ok(Math.abs((b[2] - b[0]) / 14000 - 0.8) < 0.01);
});

test('adding twice keeps one label per artboard, and refresh only touches what changed', () => {
  const {doc, context} = illustrator({artboards: [[0, 842, 595, 0], [700, 842, 1295, 0]]});
  const before = doc.activeLayer;
  context.signarama_helper_addFilePathTextToArtboards();
  context.signarama_helper_addFilePathTextToArtboards();
  const labels = doc.layers.getByName('SRH Cutfile Labels').textFrames;
  assert.equal(labels.length, 2);
  assert.equal(doc.activeLayer, before);
  const writes = labels[0].writes + labels[1].writes;
  context.signarama_helper_cutfile_refreshFilePathLabels();
  assert.equal(labels[0].writes + labels[1].writes, writes);
  doc.artboards[1].artboardRect = [700, 842, 1900, 0];
  doc.fullName.fsName = 'C:\\Jobs\\Customer\\Sign v2.ai';
  assert.match(context.signarama_helper_cutfile_refreshFilePathLabels(), /Updated 2/);
  const b = labels[1].visibleBounds;
  assert.equal(labels[1].contents, 'C:\\Jobs\\Customer\\Sign v2.ai');
  assert.ok(Math.abs((b[2] - b[0]) / 1200 - 0.8) < 0.01);
});

test('measure text never reads upside down, whichever way the line was drawn', () => {
  const {context} = illustrator({});
  const angle = context._dim_readableAngle;
  assert.equal(angle(0), 0);
  assert.equal(angle(180), 0);
  assert.equal(angle(-180), 0);
  assert.equal(angle(90), 90);
  assert.equal(angle(-90), 90);
  for(let a = -360; a <= 360; a += 0.5) {
    const read = angle(a);
    assert.ok(read > -89.01 && read < 91.01, a + ' gave ' + read);
    assert.equal(Math.round(Math.abs(read - a) * 2) % 360, 0, a + ' must stay on the line');
  }
  assert.match(host, /_dim_readableAngle\(Math\.atan2\(dy, dx\)/);
});

function live() {
  const it = illustrator({});
  const line = (points) => ({typename: 'PathItem', closed: false, pathPoints: {length: points || 2}});
  it.calls = [];
  it.context._dim_runLine = (opts) => {it.calls.push(opts); it.doc.pathItems.length += 6; it.doc.selection = []; return 'Added 1 line measure.';};
  it.line = line;
  it.tick = () => it.context.atlas_dimensions_liveTick('{"textPt":10}');
  it.doc.pathItems.length = 40;
  assert.equal(it.context.atlas_dimensions_liveStart(), 'ON');
  return it;
}

test('live measure turns each new line into a measure and stays on', () => {
  const it = live();
  assert.equal(it.tick(), 'WAIT');
  for(let i = 1; i <= 3; i++) {
    it.doc.pathItems.length++;
    it.doc.selection = [it.line()];
    assert.equal(it.tick(), 'MEASURED');
    assert.equal(it.tick(), 'WAIT');
    assert.equal(it.calls.length, i);
  }
  assert.ok(it.calls[0].replaceOriginal && it.calls[0].labelAbove);
});

test('undoing a live measure keeps the line and does not measure it again', () => {
  const it = live();
  it.doc.pathItems.length++;
  it.doc.selection = [it.line()];
  it.tick();
  it.doc.pathItems.length -= 6;
  it.doc.selection = [it.line()];
  assert.equal(it.tick(), 'WAIT');
  assert.equal(it.tick(), 'WAIT');
  assert.equal(it.calls.length, 1);
  it.doc.pathItems.length++;
  it.doc.selection = [it.line()];
  assert.equal(it.tick(), 'MEASURED');
});

test('live measure ends when another tool selects or draws something', () => {
  const picked = live();
  picked.doc.selection = [picked.line()];
  assert.equal(picked.tick(), 'OFF');
  assert.equal(picked.tick(), 'OFF');
  assert.equal(picked.calls.length, 0);

  const drew = live();
  drew.doc.pathItems.length++;
  drew.doc.selection = [drew.line(4)];
  assert.equal(drew.tick(), 'OFF');
  assert.equal(drew.calls.length, 0);

  const moved = live();
  moved.app.activeDocument = Object.assign({}, moved.doc);
  assert.equal(moved.tick(), 'OFF');
});

test('the call that crashes Illustrator is never made', () => {
  assert.doesNotMatch(host, /app\.getSelectedToolName/);
});

test('the weed border is two cut boxes, one gap and one width out', () => {
  assert.match(host, /weedWidthPt > 0 \? \[weedPt, weedPt \+ weedWidthPt\] : \[weedPt\]/);
});

test('when the mouse cannot be seen, a line is measured only once it stops moving', () => {
  const it = live();
  const look = (x) => {
    it.doc.selection = [Object.assign(it.line(), {pathPoints: {length: 2, 0: {anchor: [0, 0]}, 1: {anchor: [x, 0]}}})];
    return it.context.atlas_dimensions_liveTick('{}', true);
  };
  it.doc.pathItems.length++;
  assert.deepEqual([look(10), look(20), look(20), look(30), look(30)], ['WAIT', 'WAIT', 'WAIT', 'WAIT', 'WAIT']);
  assert.equal(look(30), 'MEASURED');
});

function fakeMouse() {
  const MouseWatch = require('../js/mouse-watch.js');
  const {EventEmitter} = require('node:events');
  const child = Object.assign(new EventEmitter(), {stdout: new EventEmitter(), killed: false, kill() {if(this.killed) return; this.killed = true; this.emit('exit');}});
  const seen = [];
  const watch = MouseWatch.start({
    spawn: (file, args, options) => {seen.push(options.windowsHide); return child;}, parentId: 7,
    onReady: works => seen.push('ready ' + works), onLost: () => seen.push('lost'), onChange: isDown => seen.push(isDown)
  });
  return {watch, child, seen, script: MouseWatch.buildScript(7)};
}

test('the mouse watcher runs hidden, reports each press and release, and stops for good', () => {
  const {watch, child, seen, script} = fakeMouse();
  child.stdout.emit('data', '0\r\n1');
  child.stdout.emit('data', '\r\n0\r\n');
  assert.deepEqual(seen, [true, 'ready true', false, true, false]);
  watch.stop();
  assert.ok(child.killed);
  child.stdout.emit('data', '1\r\n');
  assert.equal(seen.length, 5);
  assert.match(script, /\$parent=Get-Process -Id 7/);
  assert.match(script, /while\(-not \$parent\.HasExited\)/);
});

test('the panel is told when the mouse watcher fails to start or dies', () => {
  const failed = fakeMouse();
  failed.child.emit('error', new Error('blocked'));
  failed.child.emit('exit');
  assert.deepEqual(failed.seen, [true, 'ready false']);
  const died = fakeMouse();
  died.child.stdout.emit('data', '0\n');
  died.child.emit('exit');
  assert.deepEqual(died.seen, [true, 'ready true', false, 'lost']);
});
