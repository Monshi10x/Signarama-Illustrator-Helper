// Bends pictures for the Concept tab's 4 point distort. Illustrator scripts can't
// touch pixels, so the panel does it here, a slice at a time, and hands back a picture
// that's already the right shape. Uses the same mapping as _srh_conceptMapPoint in
// hostscript.jsx, so pictures and vector artwork stay lined up. Change both together.
//
// A picture is {width, height, corners}: its size in pixels and where its top-left,
// top-right and bottom-left corners sit across the artwork (0 to 1, from the top left).
// target is the four clicked points in document points: tl, tr, br, bl.
(function(root, factory) {
  const api = factory();
  if(typeof module !== 'undefined' && module.exports) module.exports = api;
  if(root) root.PictureWarp = api;
})(typeof self !== 'undefined' ? self : this, function() {
  'use strict';
  const MAX_SIDE = 4096;
  const MAX_PIXELS = 12e6;
  // A little past the artwork's edge, which a crop then cuts off.
  const SPARE = 0.02;

  function mapPoint(u, v, p) {
    const a = (1 - u) * (1 - v), b = u * (1 - v), c = u * v, d = (1 - u) * v;
    return {x: a * p[0].x + b * p[1].x + c * p[2].x + d * p[3].x, y: a * p[0].y + b * p[1].y + c * p[2].y + d * p[3].y};
  }

  // The part of the picture that's inside the artwork: a cropped picture is often much larger.
  function visibleShape(corners) {
    const tl = corners[0], tr = corners[1], bl = corners[2];
    let shape = [tl, tr, {u: tr.u + bl.u - tl.u, v: tr.v + bl.v - tl.v}, bl];
    [['u', -SPARE, 1], ['u', 1 + SPARE, -1], ['v', -SPARE, 1], ['v', 1 + SPARE, -1]].forEach((edge) => {
      const axis = edge[0], isIn = p => (p[axis] - edge[1]) * edge[2] >= 0, next = [];
      shape.forEach((p, i) => {
        const q = shape[(i + 1) % shape.length];
        if(isIn(p)) next.push(p);
        if(isIn(p) !== isIn(q)) {const t = (edge[1] - p[axis]) / (q[axis] - p[axis]); next.push({u: p.u + (q.u - p.u) * t, v: p.v + (q.v - p.v) * t});}
      });
      shape = next;
    });
    return shape;
  }

  // Works out where the bent picture goes and how many pixels it needs, or null if none of it shows.
  function plan(picture, target, limits) {
    const maxSide = (limits && limits.maxSide) || MAX_SIDE, maxPixels = (limits && limits.maxPixels) || MAX_PIXELS;
    const shape = visibleShape(picture.corners);
    if(shape.length < 3) return null;
    const tl = picture.corners[0], tr = picture.corners[1], bl = picture.corners[2];
    const across = {u: (tr.u - tl.u) / picture.width, v: (tr.v - tl.v) / picture.width}, down = {u: (bl.u - tl.u) / picture.height, v: (bl.v - tl.v) / picture.height};
    let left = Infinity, right = -Infinity, top = -Infinity, bottom = Infinity, finest = Infinity, coarsest = 0;
    const stretch = (p, step) => {
      const a = mapPoint(p.u, p.v, target), b = mapPoint(p.u + step.u, p.v + step.v, target);
      const size = Math.sqrt(Math.pow(b.x - a.x, 2) + Math.pow(b.y - a.y, 2));
      finest = Math.min(finest, size); coarsest = Math.max(coarsest, size);
    };
    shape.forEach((p, i) => {
      const q = shape[(i + 1) % shape.length];
      for(let t = 0; t < 1; t += 1 / 16) {
        const at = {u: p.u + (q.u - p.u) * t, v: p.v + (q.v - p.v) * t}, m = mapPoint(at.u, at.v, target);
        left = Math.min(left, m.x); right = Math.max(right, m.x); top = Math.max(top, m.y); bottom = Math.min(bottom, m.y);
        stretch(at, across); stretch(at, down);
      }
    });
    const width = right - left, height = top - bottom;
    if(!(width > 0) || !(height > 0)) return null;
    // Pixels per point: enough to keep the picture's own detail, within what stays quick.
    const scale = Math.min(1 / finest, maxSide / Math.max(width, height), Math.sqrt(maxPixels / (width * height)));
    const w = Math.max(1, Math.ceil(width * scale)), h = Math.max(1, Math.ceil(height * scale));
    return {left, top, right: left + w / scale, bottom: top - h / scale, scale, width: w, height: h, sourceScale: Math.min(1, coarsest * scale)};
  }

  // Fills out (RGBA) with the bent picture. source is {data, width, height}, at any size.
  function warp(source, picture, target, place, out, options) {
    const pause = (options && options.pause) || (next => setTimeout(next, 0));
    const corner = target.map(p => ({x: (p.x - place.left) * place.scale, y: (place.top - p.y) * place.scale}));
    const ax = corner[0].x, ay = corner[0].y;
    const bx = corner[1].x - ax, by = corner[1].y - ay, cx = corner[3].x - ax, cy = corner[3].y - ay;
    const dx = ax - corner[1].x + corner[2].x - corner[3].x, dy = ay - corner[1].y + corner[2].y - corner[3].y;
    const qa = dx * cy - dy * cx;
    // From a place in the artwork (u, v) to one in the picture (s, t), each 0 to 1.
    const tl = picture.corners[0], tr = picture.corners[1], bl = picture.corners[2];
    const au = tr.u - tl.u, av = tr.v - tl.v, du = bl.u - tl.u, dv = bl.v - tl.v, det = au * dv - av * du;
    const su = dv / det, sv = -du / det, tu = -av / det, tv = au / det;
    const data = source.data, sw = source.width, sh = source.height, width = place.width;
    const least = -SPARE, most = 1 + SPARE;
    const isIn = n => n >= least && n <= most;
    function row(y) {
      const qy = y + 0.5 - ay;
      let o = y * width * 4;
      for(let x = 0; x < width; x++, o += 4) {
        const qx = x + 0.5 - ax;
        // Solve point = u*b + v*c + u*v*d for v, then u.
        const qb = qx * dy - qy * dx - (cx * by - cy * bx), qc = qx * by - qy * bx;
        let u = NaN, v = NaN;
        const solve = (root) => {
          const ex = bx + dx * root, ey = by + dy * root;
          const across = Math.abs(ex) > Math.abs(ey) ? (qx - root * cx) / ex : (qy - root * cy) / ey;
          if(isIn(root) && isIn(across)) {u = across; v = root; return true;}
          return false;
        };
        if(Math.abs(qa) < 1e-9 * Math.abs(qb)) solve(-qc / qb);
        else {
          const inside = qb * qb - 4 * qa * qc;
          if(inside < 0) continue;
          const half = -0.5 * (qb + (qb < 0 ? -1 : 1) * Math.sqrt(inside));
          if(!solve(qc / half)) solve(half / qa);
        }
        if(!(u === u)) continue;
        const s = (u - tl.u) * su + (v - tl.v) * sv, t = (u - tl.u) * tu + (v - tl.v) * tv;
        // How many output pixels in from the picture's edge this is, for a smooth edge.
        const ux = bx + v * dx, uy = by + v * dy, vx = cx + u * dx, vy = cy + u * dy, area = ux * vy - uy * vx;
        if(!area) continue;
        const gux = vy / area, guy = -vx / area, gvx = -uy / area, gvy = ux / area;
        const slopeS = Math.sqrt(Math.pow(su * gux + sv * gvx, 2) + Math.pow(su * guy + sv * gvy, 2));
        const slopeT = Math.sqrt(Math.pow(tu * gux + tv * gvx, 2) + Math.pow(tu * guy + tv * gvy, 2));
        const coverS = Math.min(1, 0.5 + Math.min(s, 1 - s) / slopeS), coverT = Math.min(1, 0.5 + Math.min(t, 1 - t) / slopeT);
        if(!(coverS > 0 && coverT > 0)) continue;
        // Blend the four nearest pixels, by how solid each is so clear ones add no colour.
        const px = Math.max(0, Math.min(sw - 1, s * sw - 0.5)), py = Math.max(0, Math.min(sh - 1, t * sh - 0.5));
        const x0 = px | 0, y0 = py | 0, fx = px - x0, fy = py - y0;
        const i00 = (y0 * sw + x0) * 4, right = x0 + 1 < sw ? 4 : 0, below = y0 + 1 < sh ? sw * 4 : 0;
        const w00 = (1 - fx) * (1 - fy) * data[i00 + 3], w10 = fx * (1 - fy) * data[i00 + right + 3];
        const w01 = (1 - fx) * fy * data[i00 + below + 3], w11 = fx * fy * data[i00 + below + right + 3];
        const alpha = w00 + w10 + w01 + w11;
        if(!(alpha > 0)) continue;
        for(let k = 0; k < 3; k++) out[o + k] = (data[i00 + k] * w00 + data[i00 + right + k] * w10 + data[i00 + below + k] * w01 + data[i00 + below + right + k] * w11) / alpha + 0.5;
        out[o + 3] = alpha * coverS * coverT + 0.5;
      }
    }
    return new Promise((resolve, reject) => {
      let y = 0;
      function slice() {
        try {
          const started = Date.now();
          while(y < place.height && Date.now() - started < 40) row(y++);
        } catch(error) {reject(error); return;}
        if(y < place.height) pause(slice); else resolve(out);
      }
      slice();
    });
  }

  // The pictures in an SVG that Illustrator exported, by the names we gave them.
  function readSvg(text) {
    const found = {};
    let at = 0;
    while((at = text.indexOf('<image', at)) >= 0) {
      const start = text.indexOf('data:image/', at), end = start < 0 ? -1 : text.indexOf('"', start);
      if(end < 0) break;
      const name = /\sid="(srhpic\d+)/.exec(text.slice(at, start)), type = /^data:(image\/[\w+.-]+);base64,/.exec(text.slice(start, start + 60));
      if(name && type) found[name[1]] = {type: type[1], base64: text.slice(start + type[0].length, end)};
      at = end;
    }
    return found;
  }

  // Panel only from here: decoding and encoding are the browser's.
  // file is {type, base64} from the SVG, or {type, data} from disk.
  async function warpToPng(file, picture, target) {
    const place = plan(picture, target);
    if(!place) return null;
    const blob = new Blob([file.data || Buffer.from(file.base64, 'base64')], {type: file.type});
    // Shrinking a large picture first is quicker and keeps fine detail from shimmering.
    const width = Math.max(1, Math.min(picture.width, Math.ceil(picture.width * place.sourceScale))), height = Math.max(1, Math.min(picture.height, Math.ceil(picture.height * place.sourceScale)));
    const bitmap = await createImageBitmap(blob, width < picture.width || height < picture.height ? {resizeWidth: width, resizeHeight: height, resizeQuality: 'high'} : {});
    const canvas = document.createElement('canvas'), pen = canvas.getContext('2d');
    canvas.width = bitmap.width; canvas.height = bitmap.height;
    pen.drawImage(bitmap, 0, 0);
    bitmap.close();
    const source = pen.getImageData(0, 0, canvas.width, canvas.height);
    canvas.width = place.width; canvas.height = place.height;
    const image = pen.createImageData(place.width, place.height);
    await warp(source, picture, target, place, image.data);
    pen.putImageData(image, 0, 0);
    const png = await new Promise((resolve, reject) => canvas.toBlob(done => done ? resolve(done) : reject(new Error('The picture could not be saved.')), 'image/png'));
    canvas.width = canvas.height = 0;
    return {png: Buffer.from(await png.arrayBuffer()), bounds: [place.left, place.top, place.right, place.bottom]};
  }

  return {mapPoint, plan, warp, readSvg, warpToPng};
});
