(function(root, factory) {
  const api = factory();
  if(typeof module !== 'undefined' && module.exports) module.exports = api;
  if(root) root.PreflightLogic = api;
})(typeof self !== 'undefined' ? self : this, function() {
  function distance(a, b) {const x = b[0] - a[0], y = b[1] - a[1]; return Math.sqrt(x * x + y * y);}
  function pointLineDistance(p, a, b) {
    const len = distance(a, b);
    if(!len) return distance(p, a);
    return Math.abs((b[0] - a[0]) * (a[1] - p[1]) - (a[0] - p[0]) * (b[1] - a[1])) / len;
  }
  function splitCurve(c) {
    const mid = (a, b) => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
    const a = mid(c[0], c[1]), b = mid(c[1], c[2]), d = mid(c[2], c[3]);
    const e = mid(a, b), f = mid(b, d), g = mid(e, f);
    return [[c[0], a, e, g], [g, f, d, c[3]]];
  }
  function flattenCurve(curve, tolerance, out, depth) {
    out = out || []; depth = depth || 0;
    if(depth >= 12 || (pointLineDistance(curve[1], curve[0], curve[3]) <= tolerance && pointLineDistance(curve[2], curve[0], curve[3]) <= tolerance)) {
      out.push([curve[0], curve[3]]); return out;
    }
    const halves = splitCurve(curve);
    flattenCurve(halves[0], tolerance, out, depth + 1);
    flattenCurve(halves[1], tolerance, out, depth + 1);
    return out;
  }
  function lineOverlap(a, b, tolerance, minimum) {
    const alen = distance(a.a, a.b), blen = distance(b.a, b.b);
    if(!alen || !blen) return null;
    if(pointLineDistance(b.a, a.a, a.b) > tolerance || pointLineDistance(b.b, a.a, a.b) > tolerance) return null;
    const ux = (a.b[0] - a.a[0]) / alen, uy = (a.b[1] - a.a[1]) / alen;
    const project = p => (p[0] - a.a[0]) * ux + (p[1] - a.a[1]) * uy;
    const b0 = project(b.a), b1 = project(b.b);
    const start = Math.max(0, Math.min(b0, b1)), end = Math.min(alen, Math.max(b0, b1));
    if(end - start < minimum) return null;
    const overlapLength = end - start;
    return {length: overlapLength, kind: (overlapLength >= alen - tolerance && overlapLength >= blen - tolerance) ? 'full duplicate' : 'partial overlap', a: [a.a[0] + ux * start, a.a[1] + uy * start], b: [a.a[0] + ux * end, a.a[1] + uy * end]};
  }
  function prepareSegments(paths, tolerance) {
    const out = [];
    (paths || []).forEach(path => (path.segments || []).forEach((s, segmentIndex) => {
      const curve = [s.a, s.c1, s.c2, s.b];
      flattenCurve(curve, tolerance, []).forEach((line, flatIndex) => out.push({
        a: line[0], b: line[1], pathIndex: path.pathIndex, objectName: path.objectName,
        layerName: path.layerName, segmentIndex, flatIndex
      }));
    }));
    return out;
  }
  function findOverlapsAsync(paths, options) {
    const tolerance = options.tolerancePt, minimum = options.minimumPt, cell = options.gridCellPt;
    const segments = prepareSegments(paths, tolerance);
    const grid = {}, pairs = [], seen = {};
    segments.forEach((s, index) => {
      const minX = Math.min(s.a[0], s.b[0]) - tolerance, maxX = Math.max(s.a[0], s.b[0]) + tolerance;
      const minY = Math.min(s.a[1], s.b[1]) - tolerance, maxY = Math.max(s.a[1], s.b[1]) + tolerance;
      for(let x = Math.floor(minX / cell); x <= Math.floor(maxX / cell); x++) for(let y = Math.floor(minY / cell); y <= Math.floor(maxY / cell); y++) {
        const key = x + ':' + y, bucket = grid[key] || (grid[key] = []);
        bucket.forEach(other => {
          if(segments[other].pathIndex === s.pathIndex && segments[other].segmentIndex === s.segmentIndex) return;
          const pairKey = other < index ? other + ':' + index : index + ':' + other;
          if(!seen[pairKey]) {seen[pairKey] = true; pairs.push([other, index]);}
        });
        bucket.push(index);
      }
    });
    return new Promise(resolve => {
      const issues = []; let cursor = 0;
      function batch() {
        const stop = Math.min(cursor + 600, pairs.length);
        for(; cursor < stop; cursor++) {
          const a = segments[pairs[cursor][0]], b = segments[pairs[cursor][1]];
          const overlap = lineOverlap(a, b, tolerance, minimum);
          if(overlap) issues.push({a: overlap.a, b: overlap.b, lengthPt: overlap.length, kind: overlap.kind, pathIndices: [a.pathIndex, b.pathIndex], objects: [a.objectName, b.objectName], layers: [a.layerName, b.layerName]});
        }
        if(cursor < pairs.length) setTimeout(batch, 0); else resolve({issues, comparedPairs: pairs.length, segmentCount: segments.length});
      }
      batch();
    });
  }

  // Cut contours that cross each other. One fully inside another, sharing an edge
  // or just touching is fine, and lines on top of each other are findOverlapsAsync's.
  function pointDistance(p, a, b) {
    const x = b[0] - a[0], y = b[1] - a[1], square = x * x + y * y;
    const t = square ? Math.max(0, Math.min(1, ((p[0] - a[0]) * x + (p[1] - a[1]) * y) / square)) : 0;
    return distance(p, [a[0] + x * t, a[1] + y * t]);
  }
  // How far along a-b (0 to 1) it crosses c-d, or -1.
  function crossingAt(a, b, c, d) {
    const x1 = b[0] - a[0], y1 = b[1] - a[1], x2 = d[0] - c[0], y2 = d[1] - c[1], cross = x1 * y2 - y1 * x2;
    if(!cross) return -1;
    const t = ((c[0] - a[0]) * y2 - (c[1] - a[1]) * x2) / cross, u = ((c[0] - a[0]) * y1 - (c[1] - a[1]) * x1) / cross;
    return t >= 0 && t <= 1 && u >= 0 && u <= 1 ? t : -1;
  }
  function isInside(p, lines) {
    let inside = false;
    lines.forEach(line => {
      const a = line.a, b = line.b;
      if((a[1] > p[1]) !== (b[1] > p[1]) && p[0] < (b[0] - a[0]) * (p[1] - a[1]) / (b[1] - a[1]) + a[0]) inside = !inside;
    });
    return inside;
  }
  // Whether part of one contour is clearly inside a closed one and part is clearly outside.
  // It's cut where they meet and each piece is looked at, so shapes that line up exactly work too.
  function goesInAndOut(contour, closed, tolerance) {
    let isIn = false, isOut = false;
    for(const line of contour.lines) {
      const length = distance(line.a, line.b), cuts = [0, 1];
      if(!length) continue;
      closed.lines.forEach(other => {
        if(other.minX > line.maxX + tolerance || other.maxX < line.minX - tolerance || other.minY > line.maxY + tolerance || other.maxY < line.minY - tolerance) return;
        const t = crossingAt(line.a, line.b, other.a, other.b);
        if(t >= 0) cuts.push(t);
        if(pointDistance(other.a, line.a, line.b) <= tolerance) cuts.push(((other.a[0] - line.a[0]) * (line.b[0] - line.a[0]) + (other.a[1] - line.a[1]) * (line.b[1] - line.a[1])) / (length * length));
      });
      cuts.sort((a, b) => a - b);
      for(let i = 1; i < cuts.length; i++) {
        const t = (cuts[i - 1] + cuts[i]) / 2, p = [line.a[0] + (line.b[0] - line.a[0]) * t, line.a[1] + (line.b[1] - line.a[1]) * t];
        const inside = isInside(p, closed.lines);
        if(inside ? isIn : isOut) continue;
        if(closed.lines.some(other => pointDistance(p, other.a, other.b) <= tolerance)) continue;
        if(inside) isIn = true; else isOut = true;
        if(isIn && isOut) return true;
      }
    }
    return false;
  }
  // Two open lines have no inside: they overlap if they cross away from their ends.
  function linesCross(one, two, tolerance) {
    const ends = [one, two].reduce((all, path) => all.concat([path.lines[0].a, path.lines[path.lines.length - 1].b]), []);
    return one.lines.some(a => two.lines.some(b => {
      const t = crossingAt(a.a, a.b, b.a, b.b);
      if(t < 0) return false;
      const p = [a.a[0] + (a.b[0] - a.a[0]) * t, a.a[1] + (a.b[1] - a.a[1]) * t];
      return ends.every(end => distance(p, end) > tolerance);
    }));
  }
  function isTouching(a, b, tolerance) {
    return crossingAt(a.a, a.b, b.a, b.b) >= 0 || pointDistance(a.a, b.a, b.b) <= tolerance || pointDistance(a.b, b.a, b.b) <= tolerance ||
      pointDistance(b.a, a.a, a.b) <= tolerance || pointDistance(b.b, a.a, a.b) <= tolerance;
  }
  // Gives the pathIndex of each contour that crosses another.
  function findCrossingsAsync(paths, options) {
    const tolerance = options.tolerancePt, all = [];
    const contours = (paths || []).map((path, contour) => {
      const lines = prepareSegments([path], tolerance / 4).map(line => ({
        a: line.a, b: line.b, contour, minX: Math.min(line.a[0], line.b[0]), maxX: Math.max(line.a[0], line.b[0]),
        minY: Math.min(line.a[1], line.b[1]), maxY: Math.max(line.a[1], line.b[1])
      }));
      lines.forEach(line => all.push(line));
      return {pathIndex: path.pathIndex, closed: path.closed, lines};
    });
    all.sort((a, b) => a.minX - b.minX);
    const touching = new Map(), found = new Set();
    let active = [], cursor = 0;
    // Left to right, each line only meets the ones that reach it.
    function sweep() {
      const line = all[cursor++], stillActive = [];
      active.forEach(other => {
        if(other.maxX < line.minX - tolerance) return;
        stillActive.push(other);
        if(other.contour === line.contour || other.minY > line.maxY + tolerance || other.maxY < line.minY - tolerance) return;
        const key = Math.min(line.contour, other.contour) + ':' + Math.max(line.contour, other.contour);
        if(!touching.has(key) && isTouching(line, other, tolerance)) touching.set(key, [line.contour, other.contour]);
      });
      stillActive.push(line);
      active = stillActive;
    }
    let pairs = null;
    function compare() {
      const pair = pairs.pop(), one = contours[pair[0]], two = contours[pair[1]];
      if(found.has(one.pathIndex) && found.has(two.pathIndex)) return;
      const crosses = two.closed ? goesInAndOut(one, two, tolerance) : (one.closed ? goesInAndOut(two, one, tolerance) : linesCross(one, two, tolerance));
      if(crosses) {found.add(one.pathIndex); found.add(two.pathIndex);}
    }
    return new Promise((resolve, reject) => {
      function batch() {
        try {
          const started = Date.now();
          while(Date.now() - started < 25) {
            if(cursor < all.length) {sweep(); continue;}
            if(!pairs) pairs = Array.from(touching.values());
            if(!pairs.length) {resolve(Array.from(found).sort((a, b) => a - b)); return;}
            compare();
          }
          setTimeout(batch, 0);
        } catch(error) {reject(error);}
      }
      batch();
    });
  }
  return {flattenCurve, lineOverlap, findOverlapsAsync, findCrossingsAsync};
});
