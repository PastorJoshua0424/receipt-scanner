/* Full-screen crop editor: drag four corners onto the receipt's edges. */
(() => {
  'use strict';

  const HANDLE = 14;        // drawn radius (CSS px)
  const HIT = 34;           // touch radius (CSS px)
  const LOUPE = 120;        // magnifier size (CSS px)
  const ZOOM = 2.5;

  let dlg, canvas, ctx, loupe, lctx;
  let img = null;           // preview canvas of the photo (already rotated)
  let quad = null;          // [[x,y] x4] as fractions of the image
  let view = null;          // { x, y, w, h, dpr } where the image sits inside the canvas
  let drag = -1;
  let autoQuad = null;
  let resolver = null;

  function build() {
    dlg = document.createElement('dialog');
    dlg.className = 'crop';
    dlg.innerHTML = `
      <div class="crop-top">Drag the corners to the edges of the receipt</div>
      <div class="crop-stage"><canvas></canvas><canvas class="loupe" width="10" height="10"></canvas></div>
      <div class="crop-bar">
        <button type="button" data-act="auto" class="secondary">Auto</button>
        <button type="button" data-act="full" class="secondary">Whole photo</button>
        <button type="button" data-act="cancel" class="secondary">Cancel</button>
        <button type="button" data-act="done">Done</button>
      </div>`;
    document.body.append(dlg);
    canvas = dlg.querySelector('.crop-stage canvas');
    ctx = canvas.getContext('2d');
    loupe = dlg.querySelector('.loupe');
    lctx = loupe.getContext('2d');
    dlg.querySelector('.crop-bar').addEventListener('click', (e) => {
      const act = e.target.dataset && e.target.dataset.act;
      if (!act) return;
      if (act === 'auto') { quad = (autoQuad || Imaging.FULL).map((p) => p.slice()); draw(); }
      if (act === 'full') { quad = Imaging.FULL.map((p) => p.slice()); draw(); }
      if (act === 'cancel') close(null);
      if (act === 'done') close(quad);
    });
    dlg.addEventListener('cancel', (e) => { e.preventDefault(); close(null); });
    canvas.addEventListener('pointerdown', onDown);
    canvas.addEventListener('pointermove', onMove);
    canvas.addEventListener('pointerup', onUp);
    canvas.addEventListener('pointercancel', onUp);
    window.addEventListener('resize', () => { if (dlg.open) layout(); });
  }

  function layout() {
    const stage = canvas.parentElement;
    const dpr = window.devicePixelRatio || 1;
    const cw = stage.clientWidth, ch = stage.clientHeight;
    canvas.width = Math.round(cw * dpr); canvas.height = Math.round(ch * dpr);
    canvas.style.width = cw + 'px'; canvas.style.height = ch + 'px';
    const pad = 24;  // room so corner handles at the photo edge are still grabbable
    const s = Math.min((cw - pad * 2) / img.width, (ch - pad * 2) / img.height);
    const w = img.width * s, h = img.height * s;
    view = { x: (cw - w) / 2, y: (ch - h) / 2, w, h, dpr };
    loupe.width = loupe.height = Math.round(LOUPE * dpr);
    loupe.style.width = loupe.style.height = LOUPE + 'px';
    draw();
  }

  const toScreen = ([fx, fy]) => [view.x + fx * view.w, view.y + fy * view.h];

  function draw() {
    const { dpr } = view;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, view.x, view.y, view.w, view.h);
    const pts = quad.map(toScreen);
    // Dim everything outside the crop.
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, 0, canvas.width / dpr, canvas.height / dpr);
    ctx.moveTo(pts[0][0], pts[0][1]);
    for (let i = 3; i >= 0; i--) ctx.lineTo(pts[i][0], pts[i][1]);
    ctx.closePath();
    ctx.fillStyle = 'rgba(0,0,0,.55)';
    ctx.fill('evenodd');
    ctx.restore();
    ctx.beginPath();
    pts.forEach(([x, y], i) => (i ? ctx.lineTo(x, y) : ctx.moveTo(x, y)));
    ctx.closePath();
    ctx.lineWidth = 2; ctx.strokeStyle = '#479ef5'; ctx.stroke();
    pts.forEach(([x, y], i) => {
      ctx.beginPath(); ctx.arc(x, y, HANDLE, 0, Math.PI * 2);
      ctx.fillStyle = i === drag ? 'rgba(71,158,245,.9)' : 'rgba(255,255,255,.85)';
      ctx.fill(); ctx.lineWidth = 3; ctx.strokeStyle = '#0f6cbd'; ctx.stroke();
    });
  }

  function pos(e) {
    const r = canvas.getBoundingClientRect();
    return [e.clientX - r.left, e.clientY - r.top];
  }

  function onDown(e) {
    const [x, y] = pos(e);
    let best = -1, bestD = HIT;
    quad.map(toScreen).forEach(([px, py], i) => { const d = Math.hypot(px - x, py - y); if (d < bestD) { bestD = d; best = i; } });
    if (best < 0) return;
    drag = best;
    canvas.setPointerCapture(e.pointerId);
    e.preventDefault();
    onMove(e);
  }

  function onMove(e) {
    if (drag < 0) return;
    const [x, y] = pos(e);
    quad[drag] = [
      Math.min(1, Math.max(0, (x - view.x) / view.w)),
      Math.min(1, Math.max(0, (y - view.y) / view.h)),
    ];
    draw();
    showLoupe(quad[drag], x, y);
  }

  function onUp() {
    if (drag < 0) return;
    drag = -1;
    loupe.style.display = 'none';
    draw();
  }

  // Magnified view of the area under the finger, shown above it.
  function showLoupe([fx, fy], x, y) {
    const { dpr } = view;
    const L = loupe.width;
    const srcSize = (LOUPE / ZOOM) * (img.width / view.w);
    lctx.setTransform(1, 0, 0, 1, 0, 0);
    lctx.fillStyle = '#000'; lctx.fillRect(0, 0, L, L);
    lctx.drawImage(img, fx * img.width - srcSize / 2, fy * img.height - srcSize / 2, srcSize, srcSize, 0, 0, L, L);
    lctx.strokeStyle = '#479ef5'; lctx.lineWidth = 2 * dpr;
    lctx.beginPath(); lctx.moveTo(L / 2, L / 2 - 14 * dpr); lctx.lineTo(L / 2, L / 2 + 14 * dpr);
    lctx.moveTo(L / 2 - 14 * dpr, L / 2); lctx.lineTo(L / 2 + 14 * dpr, L / 2); lctx.stroke();
    const stageW = canvas.clientWidth;
    let lx = x - LOUPE / 2, ly = y - LOUPE - 40;
    if (ly < 4) ly = y + 40;                       // no room above the finger: show below
    lx = Math.min(stageW - LOUPE - 4, Math.max(4, lx));
    loupe.style.left = lx + 'px'; loupe.style.top = ly + 'px';
    loupe.style.display = 'block';
  }

  function close(result) {
    dlg.close();
    const r = resolver; resolver = null;
    if (r) r(result ? result.map((p) => p.slice()) : null);
  }

  // image: the (rotated) photo; start: initial corners; auto: detected corners for "Auto".
  function open(image, start, auto) {
    if (!dlg) build();
    img = Imaging.scaled(image, 1600);
    autoQuad = auto;
    quad = (start || auto || Imaging.FULL).map((p) => p.slice());
    drag = -1;
    loupe.style.display = 'none';
    dlg.showModal();
    requestAnimationFrame(layout);
    return new Promise((res) => { resolver = res; });
  }

  window.Cropper = { open };
})();
