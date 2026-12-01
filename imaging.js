/* Image processing for receipt photos: find the paper, straighten it, and clean it up. */
(() => {
  'use strict';

  const canvasOf = (w, h) => { const c = document.createElement('canvas'); c.width = w; c.height = h; return c; };

  function scaled(src, maxEdge) {
    const s = Math.min(1, maxEdge / Math.max(src.width, src.height));
    if (s === 1) return src;
    const c = canvasOf(Math.max(1, Math.round(src.width * s)), Math.max(1, Math.round(src.height * s)));
    const ctx = c.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(src, 0, 0, c.width, c.height);
    return c;
  }

  function grayOf(c) {
    const d = c.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, c.width, c.height).data;
    const g = new Float32Array(c.width * c.height);
    for (let i = 0, j = 0; j < g.length; i += 4, j++) g[j] = d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114;
    return g;
  }

  // ---------- Finding the receipt ----------
  // Returns four corners [tl, tr, br, bl] as fractions (0..1) of the image, or null.
  // Approach: on a small copy, separate bright paper from the darker background (Otsu),
  // smooth the mask, keep the largest bright region, then take its extreme corners.
  function detectQuad(src) {
    const small = scaled(src, 320);
    const W = small.width, H = small.height, N = W * H;
    const g = grayOf(small);

    // Otsu threshold.
    const hist = new Float64Array(256);
    for (let i = 0; i < N; i++) hist[Math.min(255, g[i] | 0)]++;
    let sum = 0; for (let v = 0; v < 256; v++) sum += v * hist[v];
    let wB = 0, sumB = 0, best = -1, thr = 128;
    for (let v = 0; v < 256; v++) {
      wB += hist[v]; if (!wB) continue;
      const wF = N - wB; if (!wF) break;
      sumB += v * hist[v];
      const mB = sumB / wB, mF = (sum - sumB) / wF;
      const between = wB * wF * (mB - mF) * (mB - mF);
      if (between > best) { best = between; thr = v; }
    }

    // Paper is bright AND evenly lit nearby; a 5x5 mean keeps speckled surfaces (wood,
    // granite, glare on a table) from passing.
    let mask = new Uint8Array(N);
    for (let y = 0; y < H; y++) {
      for (let x = 0; x < W; x++) {
        let s = 0, n = 0;
        for (let dy = -2; dy <= 2; dy++) {
          const yy = y + dy; if (yy < 0 || yy >= H) continue;
          for (let dx = -2; dx <= 2; dx++) {
            const xx = x + dx; if (xx < 0 || xx >= W) continue;
            s += g[yy * W + xx]; n++;
          }
        }
        mask[y * W + x] = s / n > thr ? 1 : 0;
      }
    }
    // Close small holes (printed text), then erode to cut thin bridges to bright background.
    const morph = (m, keep) => {
      const o = new Uint8Array(N);
      for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
        let all = true, any = false;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
          const yy = y + dy, xx = x + dx;
          const v = (yy < 0 || yy >= H || xx < 0 || xx >= W) ? keep : m[yy * W + xx];
          if (v) any = true; else all = false;
        }
        o[y * W + x] = keep ? (all ? 1 : 0) : (any ? 1 : 0);
      }
      return o;
    };
    mask = morph(morph(mask, 0), 0);           // dilate x2 (fills text gaps)
    mask = morph(morph(mask, 1), 1);           // erode x2 (back to size)
    mask = morph(morph(mask, 1), 1);           // erode x2 more (cut bridges)

    // Largest connected bright region.
    const label = new Int32Array(N).fill(-1);
    let bestId = -1, bestSize = 0;
    const stack = new Int32Array(N);
    for (let start = 0; start < N; start++) {
      if (!mask[start] || label[start] !== -1) continue;
      let sp = 0, size = 0; stack[sp++] = start; label[start] = start;
      while (sp) {
        const p = stack[--sp]; size++;
        const x = p % W, y = (p / W) | 0;
        if (x > 0 && mask[p - 1] && label[p - 1] === -1) { label[p - 1] = start; stack[sp++] = p - 1; }
        if (x < W - 1 && mask[p + 1] && label[p + 1] === -1) { label[p + 1] = start; stack[sp++] = p + 1; }
        if (y > 0 && mask[p - W] && label[p - W] === -1) { label[p - W] = start; stack[sp++] = p - W; }
        if (y < H - 1 && mask[p + W] && label[p + W] === -1) { label[p + W] = start; stack[sp++] = p + W; }
      }
      if (size > bestSize) { bestSize = size; bestId = start; }
    }
    if (bestId < 0 || bestSize < N * 0.08) return null;

    // Extreme corners of the region. The region was eroded by 2px, so push corners out a bit.
    let tl, tr, br, bl;
    let mTL = Infinity, mBR = -Infinity, mTR = -Infinity, mBL = Infinity;
    for (let p = 0; p < N; p++) {
      if (label[p] !== bestId) continue;
      const x = p % W, y = (p / W) | 0;
      if (x + y < mTL) { mTL = x + y; tl = [x, y]; }
      if (x + y > mBR) { mBR = x + y; br = [x, y]; }
      if (x - y > mTR) { mTR = x - y; tr = [x, y]; }
      if (x - y < mBL) { mBL = x - y; bl = [x, y]; }
    }
    const grow = 1;   // the mask was eroded; a small push keeps edges just inside the paper
    const out = [[tl[0] - grow, tl[1] - grow], [tr[0] + grow, tr[1] - grow], [br[0] + grow, br[1] + grow], [bl[0] - grow, bl[1] + grow]];
    const q = out.map(([x, y]) => [Math.min(1, Math.max(0, (x + 0.5) / W)), Math.min(1, Math.max(0, (y + 0.5) / H))]);
    // Sanity: a usable quad should cover a reasonable part of the photo.
    return quadArea(q) > 0.06 ? q : null;
  }

  function quadArea(q) {
    let a = 0;
    for (let i = 0; i < 4; i++) { const [x1, y1] = q[i], [x2, y2] = q[(i + 1) % 4]; a += x1 * y2 - x2 * y1; }
    return Math.abs(a) / 2;
  }

  const FULL = [[0, 0], [1, 0], [1, 1], [0, 1]];
  const isFull = (q) => !q || q.every((p, i) => Math.abs(p[0] - FULL[i][0]) < 1e-3 && Math.abs(p[1] - FULL[i][1]) < 1e-3);

  // ---------- Straightening (perspective warp) ----------
  // Solve the homography mapping the unit square to the quad (in pixels).
  function squareToQuad(q) {
    const [[x0, y0], [x1, y1], [x2, y2], [x3, y3]] = q;
    const dx1 = x1 - x2, dx2 = x3 - x2, dx3 = x0 - x1 + x2 - x3;
    const dy1 = y1 - y2, dy2 = y3 - y2, dy3 = y0 - y1 + y2 - y3;
    let g = 0, h = 0;
    if (Math.abs(dx3) > 1e-9 || Math.abs(dy3) > 1e-9) {
      const den = dx1 * dy2 - dx2 * dy1;
      g = (dx3 * dy2 - dx2 * dy3) / den;
      h = (dx1 * dy3 - dx3 * dy1) / den;
    }
    return [x1 - x0 + g * x1, x3 - x0 + h * x3, x0, y1 - y0 + g * y1, y3 - y0 + h * y3, y0, g, h];
  }

  // Cut the quad (fractions of src) out of src and flatten it into a rectangle.
  function warp(src, quadFrac, maxEdge) {
    if (isFull(quadFrac)) return scaled(src, maxEdge);
    const W = src.width, H = src.height;
    const q = quadFrac.map(([x, y]) => [x * W, y * H]);
    const dist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1]);
    let ow = Math.max(dist(q[0], q[1]), dist(q[3], q[2]));
    let oh = Math.max(dist(q[0], q[3]), dist(q[1], q[2]));
    const s = Math.min(1, maxEdge / Math.max(ow, oh));
    ow = Math.max(1, Math.round(ow * s)); oh = Math.max(1, Math.round(oh * s));

    const sd = src.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, W, H).data;
    const out = canvasOf(ow, oh);
    const octx = out.getContext('2d');
    const od = octx.createImageData(ow, oh);
    const o = od.data;
    const [a, b, c, d, e, f, g, h] = squareToQuad(q);
    for (let y = 0; y < oh; y++) {
      const v = (y + 0.5) / oh;
      for (let x = 0; x < ow; x++) {
        const u = (x + 0.5) / ow;
        const den = g * u + h * v + 1;
        let sx = (a * u + b * v + c) / den - 0.5;
        let sy = (d * u + e * v + f) / den - 0.5;
        sx = Math.min(W - 1.001, Math.max(0, sx)); sy = Math.min(H - 1.001, Math.max(0, sy));
        const x0 = sx | 0, y0 = sy | 0, fx = sx - x0, fy = sy - y0;
        const i00 = (y0 * W + x0) * 4, i10 = i00 + 4, i01 = i00 + W * 4, i11 = i01 + 4;
        const k = (y * ow + x) * 4;
        for (let ch = 0; ch < 3; ch++) {
          const top = sd[i00 + ch] + (sd[i10 + ch] - sd[i00 + ch]) * fx;
          const bot = sd[i01 + ch] + (sd[i11 + ch] - sd[i01 + ch]) * fx;
          o[k + ch] = top + (bot - top) * fy;
        }
        o[k + 3] = 255;
      }
    }
    octx.putImageData(od, 0, 0);
    return out;
  }

  // ---------- Scan filter ----------
  // Removes shadows and uneven lighting by dividing each pixel by the local paper
  // brightness, then darkens faint print and sharpens slightly.
  //   mode 'scan': clean grayscale (keeps faint thermal print readable)
  //   mode 'bw':   high-contrast black and white
  function cleanUp(c, mode) {
    const W = c.width, H = c.height, N = W * H;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    const img = ctx.getImageData(0, 0, W, H);
    const d = img.data;
    const g = new Float32Array(N);
    for (let i = 0, j = 0; j < N; i += 4, j++) g[j] = d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114;

    // Paper brightness map: shrink a lot, take the local maximum (paper is brighter than
    // ink), blur, then sample it back at full size.
    const k = Math.max(4, Math.round(Math.max(W, H) / 120));
    const sw = Math.ceil(W / k), sh = Math.ceil(H / k);
    let bg = new Float32Array(sw * sh);
    for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) {
      let m = 0;
      for (let yy = y * k; yy < Math.min(H, y * k + k); yy++)
        for (let xx = x * k; xx < Math.min(W, x * k + k); xx++) { const v = g[yy * W + xx]; if (v > m) m = v; }
      bg[y * sw + x] = m;
    }
    const passes = (arr, fn, n) => { for (let p = 0; p < n; p++) { const o = new Float32Array(arr.length);
      for (let y = 0; y < sh; y++) for (let x = 0; x < sw; x++) {
        let acc = fn === 'max' ? 0 : 0, cnt = 0;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
          const yy = y + dy, xx = x + dx; if (yy < 0 || yy >= sh || xx < 0 || xx >= sw) continue;
          const v = arr[yy * sw + xx];
          if (fn === 'max') { if (v > acc) acc = v; } else { acc += v; cnt++; }
        }
        o[y * sw + x] = fn === 'max' ? acc : acc / cnt;
      } arr = o; } return arr; };
    bg = passes(bg, 'max', 2);
    bg = passes(bg, 'mean', 3);

    const norm = new Float32Array(N);
    for (let y = 0; y < H; y++) {
      const fy = Math.min(sh - 1.001, Math.max(0, (y + 0.5) / k - 0.5)), y0 = fy | 0, ty = fy - y0;
      for (let x = 0; x < W; x++) {
        const fx = Math.min(sw - 1.001, Math.max(0, (x + 0.5) / k - 0.5)), x0 = fx | 0, tx = fx - x0;
        const i = y0 * sw + x0;
        const b = (bg[i] * (1 - tx) + bg[i + 1 < bg.length ? i + 1 : i] * tx) * (1 - ty)
          + (bg[i + sw < bg.length ? i + sw : i] * (1 - tx) + bg[i + sw + 1 < bg.length ? i + sw + 1 : i] * tx) * ty;
        norm[y * W + x] = Math.min(1.2, g[y * W + x] / Math.max(24, b));
      }
    }

    // Light sharpening (unsharp mask with a 3x3 blur).
    const sharp = new Float32Array(N);
    for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {
      let s = 0, n = 0;
      for (let dy = -1; dy <= 1; dy++) { const yy = y + dy; if (yy < 0 || yy >= H) continue;
        for (let dx = -1; dx <= 1; dx++) { const xx = x + dx; if (xx < 0 || xx >= W) continue; s += norm[yy * W + xx]; n++; } }
      const v = norm[y * W + x];
      sharp[y * W + x] = v + 0.8 * (v - s / n);
    }

    // Tone curve: paper (≈1.0) -> white; ink pulled toward black. The black point adapts
    // to how dark the darkest print is, so faded receipts get darker text.
    const hist = new Uint32Array(256);
    for (let i = 0; i < N; i++) hist[Math.max(0, Math.min(255, (sharp[i] * 200) | 0))]++;
    let acc = 0, lo = 0; for (let v = 0; v < 256; v++) { acc += hist[v]; if (acc >= N * 0.005) { lo = v / 200; break; } }
    const white = 0.88;
    const black = Math.min(lo + 0.05, white - 0.25);
    for (let i = 0, j = 0; j < N; i += 4, j++) {
      let t = (sharp[j] - black) / (white - black);
      t = Math.min(1, Math.max(0, t));
      let v;
      if (mode === 'bw') v = t > 0.62 ? 255 : (t < 0.42 ? 0 : Math.round((t - 0.42) / 0.2 * 255));
      else v = Math.round(Math.pow(t, 1.6) * 255);   // gamma > 1 darkens faint strokes
      d[i] = d[i + 1] = d[i + 2] = v;
    }
    ctx.putImageData(img, 0, 0);
    return c;
  }

  // Rotate a canvas by 0/90/180/270 degrees clockwise.
  function rotate(src, deg) {
    if (!deg) return src;
    const swap = deg % 180 !== 0;
    const c = canvasOf(swap ? src.height : src.width, swap ? src.width : src.height);
    const ctx = c.getContext('2d');
    ctx.translate(c.width / 2, c.height / 2);
    ctx.rotate(deg * Math.PI / 180);
    ctx.drawImage(src, -src.width / 2, -src.height / 2);
    return c;
  }

  // Rotate quad fractions to match an image rotated clockwise by `deg`.
  function rotateQuad(q, deg) {
    if (!q) return q;
    let r = q.map((p) => p.slice());
    for (let i = 0; i < ((deg / 90) % 4 + 4) % 4; i++) {
      r = r.map(([x, y]) => [1 - y, x]);
      r = [r[3], r[0], r[1], r[2]];   // keep corner order tl, tr, br, bl
    }
    return r;
  }

  window.Imaging = { detectQuad, warp, cleanUp, rotate, rotateQuad, scaled, isFull, FULL };
})();
