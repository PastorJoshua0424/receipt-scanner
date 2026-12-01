/* Receipt Scanner: capture receipts and upload them to a OneDrive folder via Microsoft Graph. */
(() => {
  'use strict';

  const GRAPH = 'https://graph.microsoft.com/v1.0';
  // Files.ReadWrite.All (not just Files.ReadWrite) so folders shared with you, and shortcuts to
  // church/SharePoint libraries in "My files", can be saved into too.
  const SCOPES = ['Files.ReadWrite.All', 'User.Read'];
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
    'August', 'September', 'October', 'November', 'December'];
  const MAX_EDGE = 2200;          // longest side, in pixels, of each stored page
  const JPEG_QUALITY = 0.82;

  const $ = (id) => document.getElementById(id);

  // ---------- Settings ----------
  // Compassion Church's app registration (public identifiers, not secrets: sign-in only
  // works from this site's address and only for accounts in the church's directory).
  const CHURCH = {
    clientId: '1876fc7c-4253-44d0-85b8-96ff4cbd17d0',
    tenant: 'dc8237ab-8ac9-494f-a239-0003ceef5a11',
    folder: 'Compassion Church/Church Finances/Receipts',
    depFolder: 'Compassion Church/Church Finances/Deposit Slips',
  };
  const DEFAULTS = {
    mode: 'onedrive',            // 'phone' = share/save on the device, 'onedrive' = upload directly
    clientId: CHURCH.clientId,
    tenant: CHURCH.tenant,
    folder: CHURCH.folder,
    sub: 'monthname',
    format: 'pdf',
    cats: 'Groceries, Fuel, Meals, Office, Travel, Utilities, Medical, Home, Other',
    depFolder: CHURCH.depFolder,
    depSub: 'monthname',
    accounts: 'Checking, Savings',
  };
  // Defaults from earlier versions, replaced by the church setup on first load of this version
  // unless they were changed by hand.
  const OLD_DEFAULTS = { clientId: '', tenant: '', folder: 'Receipts', depFolder: 'Deposits', sub: 'month', depSub: 'month' };
  function loadSettings() {
    try {
      const saved = JSON.parse(localStorage.getItem('rs.settings') || '{}');
      // Anyone who set up OneDrive before save modes existed keeps direct upload.
      if (!saved.mode && saved.clientId) saved.mode = 'onedrive';
      if (localStorage.getItem('rs.church') !== '1') {
        for (const [k, v] of Object.entries(OLD_DEFAULTS)) if (saved[k] === v) delete saved[k];
        if (!saved.clientId) delete saved.mode;     // never connected: switch to direct OneDrive
        localStorage.setItem('rs.church', '1');
        localStorage.setItem('rs.settings', JSON.stringify(saved));
      }
      return { ...DEFAULTS, ...saved };
    } catch { return { ...DEFAULTS }; }
  }
  const onedriveMode = () => settings.mode === 'onedrive';
  function storeSettings(s) {
    try { localStorage.setItem('rs.settings', JSON.stringify(s)); } catch { /* private mode */ }
  }
  let settings = loadSettings();

  // ---------- Document type (receipt / deposit slip) ----------
  let docType = 'receipt';
  try { if (localStorage.getItem('rs.type') === 'deposit') docType = 'deposit'; } catch { }
  const isDeposit = () => docType === 'deposit';

  function setType(t) {
    docType = t;
    try { localStorage.setItem('rs.type', t); } catch { }
    $('tReceipt').setAttribute('aria-checked', String(!isDeposit()));
    $('tDeposit').setAttribute('aria-checked', String(isDeposit()));
    $('scanLabel').textContent = isDeposit() ? 'Scan deposit slip' : 'Scan receipt';
    $('lMerchant').textContent = isDeposit() ? 'Memo (optional)' : 'Merchant';
    $('fMerchant').placeholder = isDeposit() ? 'e.g. Rent from tenant, check #1042' : 'e.g. Home Depot';
    $('catWrap').hidden = isDeposit();
    $('acctWrap').hidden = !isDeposit();
    renderPages();
  }

  // ---------- Auth (MSAL) ----------
  let msalApp = null;
  let account = null;

  async function initAuth() {
    if (!onedriveMode() || !settings.clientId) { renderAccount(); return; }
    msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: settings.clientId,
        // "common" lets both personal (outlook.com / hotmail) and work/school accounts sign in.
        // Blank tenant = any account. A tenant (directory) ID is needed only for apps
        // registered as "this organization only".
        authority: 'https://login.microsoftonline.com/' + (settings.tenant || 'common'),
        redirectUri: location.origin + location.pathname,
      },
      cache: { cacheLocation: 'localStorage' },
    });
    await msalApp.initialize();
    try {
      const res = await msalApp.handleRedirectPromise();
      if (res && res.account) account = res.account;
    } catch (e) {
      showStatus('err', 'Sign-in failed: ' + (e.errorMessage || e.message));
    }
    if (!account) account = msalApp.getAllAccounts()[0] || null;
    if (account) msalApp.setActiveAccount(account);
    renderAccount();
  }

  function renderAccount() {
    $('accountBar').hidden = !onedriveMode();
    $('saveBtn').textContent = onedriveMode() ? 'Save to OneDrive' : 'Save to phone';
    $('accountName').textContent = !settings.clientId
      ? 'Setup needed: open ⚙ Settings'
      : account ? (account.username || account.name) : 'Not signed in';
    $('signInBtn').hidden = !!account;
    $('signOutBtn').hidden = !account;
  }

  async function signIn() {
    if (!msalApp) { openSettings(); return; }
    await msalApp.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
  }

  async function signOut() {
    if (!msalApp || !account) return;
    await msalApp.logoutRedirect({ account, postLogoutRedirectUri: location.origin + location.pathname });
  }

  async function getToken() {
    if (!msalApp) throw new Error('Add your Client ID in Settings first.');
    if (!account) throw new Error('Please sign in first.');
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: SCOPES, account });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) {
        saveDraft();
        await msalApp.acquireTokenRedirect({ scopes: SCOPES, account });
      }
      throw e;
    }
  }

  async function graph(path, opts = {}) {
    const token = await getToken();
    const res = await fetch(GRAPH + path, {
      ...opts,
      headers: { Authorization: 'Bearer ' + token, ...(opts.headers || {}) },
    });
    if (!res.ok) {
      let msg = res.status + ' ' + res.statusText;
      try { const j = await res.json(); if (j.error) msg = j.error.message || j.error.code; } catch { }
      const err = new Error(msg); err.status = res.status; throw err;
    }
    return res.status === 204 ? null : res.json();
  }

  // ---------- Pages (captured images) ----------
  // Each page: { canvas: HTMLCanvasElement (original, downscaled), rotation: 0|90|180|270 }
  let pages = [];

  async function addFiles(fileList) {
    const files = [...fileList];
    if (!files.length) return;
    showStatus('busy', 'Processing photo' + (files.length > 1 ? 's' : '') + '…');
    try {
      for (const f of files) pages.push({ canvas: await fileToCanvas(f), rotation: 0 });
      hideStatus();
    } catch (e) {
      showStatus('err', 'Could not read that image: ' + e.message);
    }
    renderPages();
  }

  async function fileToCanvas(file) {
    let src;
    try {
      src = await createImageBitmap(file, { imageOrientation: 'from-image' });
    } catch {
      src = await new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => resolve(img);
        img.onerror = () => reject(new Error('unsupported format'));
        img.src = URL.createObjectURL(file);
      });
    }
    const w = src.width, h = src.height;
    const scale = Math.min(1, MAX_EDGE / Math.max(w, h));
    const c = document.createElement('canvas');
    c.width = Math.round(w * scale);
    c.height = Math.round(h * scale);
    const ctx = c.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(src, 0, 0, c.width, c.height);
    if (src.close) src.close();
    return c;
  }

  // Produce the final canvas for a page: applies rotation and optional enhancement.
  function renderPage(page, enhance) {
    const { canvas: src, rotation } = page;
    const swap = rotation % 180 !== 0;
    const out = document.createElement('canvas');
    out.width = swap ? src.height : src.width;
    out.height = swap ? src.width : src.height;
    const ctx = out.getContext('2d');
    ctx.translate(out.width / 2, out.height / 2);
    ctx.rotate(rotation * Math.PI / 180);
    ctx.drawImage(src, -src.width / 2, -src.height / 2);
    if (enhance) enhanceCanvas(out);
    return out;
  }

  // Grayscale + auto-levels + contrast curve: makes faded thermal receipts legible.
  function enhanceCanvas(c) {
    const ctx = c.getContext('2d');
    const img = ctx.getImageData(0, 0, c.width, c.height);
    const d = img.data;
    const n = d.length / 4;
    const gray = new Uint8ClampedArray(n);
    const hist = new Uint32Array(256);
    for (let i = 0, j = 0; i < d.length; i += 4, j++) {
      const g = (d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114) | 0;
      gray[j] = g; hist[g]++;
    }
    // Black and white points at the 1% / 60% percentiles: receipts are mostly paper,
    // so anything brighter than the median-ish tone becomes clean white.
    const pct = (p) => { let acc = 0, t = n * p; for (let v = 0; v < 256; v++) { acc += hist[v]; if (acc >= t) return v; } return 255; };
    const lo = pct(0.01);
    const hi = Math.max(lo + 30, pct(0.60));
    const lut = new Uint8ClampedArray(256);
    for (let v = 0; v < 256; v++) {
      let x = (v - lo) / (hi - lo);
      x = Math.min(1, Math.max(0, x));
      x = x * x * (3 - 2 * x);          // smoothstep for extra contrast
      lut[v] = Math.round(x * 255);
    }
    for (let i = 0, j = 0; i < d.length; i += 4, j++) {
      const v = lut[gray[j]];
      d[i] = d[i + 1] = d[i + 2] = v;
    }
    ctx.putImageData(img, 0, 0);
  }

  function renderPages() {
    const wrap = $('pages');
    wrap.innerHTML = '';
    const enhance = $('fEnhance').checked;
    pages.forEach((p, i) => {
      const thumb = renderPage(p, enhance);
      const el = document.createElement('div');
      el.className = 'page';
      const img = document.createElement('img');
      img.alt = 'Page ' + (i + 1);
      img.src = scaledDataUrl(thumb, 400);
      el.append(img);
      const num = document.createElement('span'); num.className = 'num'; num.textContent = i + 1;
      const tools = document.createElement('div'); tools.className = 'tools';
      tools.append(
        btn('⟲', 'Rotate left', () => { p.rotation = (p.rotation + 270) % 360; renderPages(); }),
        btn('⟳', 'Rotate right', () => { p.rotation = (p.rotation + 90) % 360; renderPages(); }),
        btn('✕', 'Remove page', () => { pages.splice(i, 1); renderPages(); }),
      );
      el.append(num, tools);
      wrap.append(el);
    });
    $('details').hidden = pages.length === 0;
    $('pagesHint').textContent = isDeposit()
      ? (pages.length
        ? 'Add photos of the deposited checks or the bank receipt as extra pages, or fill in the details below.'
        : 'Each photo becomes a page. You can add the deposited checks and the bank receipt too.')
      : (pages.length
        ? 'Add more photos for long receipts, or fill in the details below.'
        : 'Each photo becomes a page. Long receipts can use several photos.');
    updateDest();
  }

  function btn(label, title, onClick) {
    const b = document.createElement('button');
    b.type = 'button'; b.textContent = label; b.title = title; b.setAttribute('aria-label', title);
    b.onclick = onClick; return b;
  }

  function scaledDataUrl(canvas, maxEdge) {
    const s = Math.min(1, maxEdge / Math.max(canvas.width, canvas.height));
    const c = document.createElement('canvas');
    c.width = Math.round(canvas.width * s); c.height = Math.round(canvas.height * s);
    c.getContext('2d').drawImage(canvas, 0, 0, c.width, c.height);
    return c.toDataURL('image/jpeg', 0.7);
  }

  // ---------- Naming & destination ----------
  function cleanName(s) {
    return String(s).replace(/[\\/:*?"<>|#%~&{}]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^\.+|\.+$/g, '');
  }

  function baseName() {
    const date = $('fDate').value || today();
    const amt = $('fAmount').value.replace(/[^0-9.,]/g, '');
    if (isDeposit()) {
      const acct = cleanName($('fAccount').value);
      const memo = cleanName($('fMerchant').value);
      return [date, 'Deposit', acct, memo, amt].filter(Boolean).join(' - ');
    }
    const merchant = cleanName($('fMerchant').value) || 'Receipt';
    return [date, merchant, amt].filter(Boolean).join(' - ');
  }

  function folderPath() {
    const base = isDeposit() ? settings.depFolder : settings.folder;
    const sub = isDeposit() ? settings.depSub : settings.sub;
    const parts = base.split('/').map(cleanName).filter(Boolean);
    const date = $('fDate').value || today();
    const [y, m] = date.split('-');
    if (sub === 'year') parts.push(y);
    if (sub === 'month') parts.push(y, m);
    if (sub === 'monthname') parts.push(y, MONTHS[Number(m) - 1]);
    if (sub === 'category') parts.push(cleanName($('fCategory').value) || 'Other');
    if (sub === 'account') parts.push(cleanName($('fAccount').value) || 'Unassigned');
    return parts;
  }

  function updateDest() {
    const ext = settings.format === 'pdf' ? '.pdf' : (pages.length > 1 ? ' (1).jpg …' : '.jpg');
    if (onedriveMode()) {
      $('destLabel').textContent = 'Saves to:';
      $('destPreview').textContent = 'OneDrive/' + [...folderPath(), baseName() + ext].join('/');
    } else {
      // In phone mode, the folder is only a suggestion for where to move the file later.
      $('destLabel').textContent = 'File name:';
      $('destPreview').textContent = baseName() + ext + '  (suggested folder: ' + folderPath().join('/') + ')';
    }
  }

  function today() {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  }

  // ---------- Build files & upload ----------
  function canvasToBlob(c, type = 'image/jpeg', q = JPEG_QUALITY) {
    return new Promise((res) => c.toBlob(res, type, q));
  }

  async function buildFiles() {
    const enhance = $('fEnhance').checked;
    const rendered = pages.map((p) => renderPage(p, enhance));
    const name = baseName();
    if (settings.format === 'pdf') {
      const { jsPDF } = window.jspdf;
      let doc = null;
      for (const c of rendered) {
        const w = 595; // A4 width in points; height follows the photo's aspect ratio
        const h = Math.round(w * c.height / c.width);
        const orient = h >= w ? 'p' : 'l';
        if (!doc) doc = new jsPDF({ unit: 'pt', format: [w, h], orientation: orient, compress: true });
        else doc.addPage([w, h], orient);
        doc.addImage(c.toDataURL('image/jpeg', JPEG_QUALITY), 'JPEG', 0, 0, w, h, undefined, 'FAST');
      }
      doc.setProperties({
        title: name,
        subject: isDeposit() ? 'Deposit slip: ' + $('fAccount').value : 'Receipt: ' + $('fCategory').value,
        creator: 'Receipt Scanner',
      });
      return [{ name: name + '.pdf', blob: doc.output('blob'), type: 'application/pdf' }];
    }
    const out = [];
    for (let i = 0; i < rendered.length; i++) {
      const suffix = rendered.length > 1 ? ` (${i + 1})` : '';
      out.push({ name: name + suffix + '.jpg', blob: await canvasToBlob(rendered[i]), type: 'image/jpeg' });
    }
    return out;
  }

  // ---------- OneDrive locations ----------
  // A location is { driveId, itemId }, or null for the root of the signed-in user's OneDrive.
  // Folder paths are walked one step at a time because Graph can't address a path *through*
  // a shortcut (e.g. a church SharePoint library added to "My files"); each shortcut is
  // followed to the drive it points at.
  function itemUrl(loc, segs = []) {
    const base = loc ? `/drives/${loc.driveId}/items/${loc.itemId}` : '/me/drive/root';
    return segs.length ? `${base}:/${segs.map(encodeURIComponent).join('/')}:` : base;
  }
  function locOf(item) {
    const r = item.remoteItem;
    return r ? { driveId: r.parentReference.driveId, itemId: r.id }
      : { driveId: item.parentReference.driveId, itemId: item.id };
  }
  const isFolder = (i) => !!(i.folder || (i.remoteItem && i.remoteItem.folder));

  // Returns { trail: [{ name, loc }], rest: [segments that don't exist yet] }.
  const resolvedCache = new Map();
  async function resolvePath(segs) {
    const key = segs.join('/');
    if (resolvedCache.has(key)) return resolvedCache.get(key);
    const trail = [];
    let loc = null;
    let i = 0;
    for (; i < segs.length; i++) {
      try {
        const item = await graph(itemUrl(loc, [segs[i]]) + '?$select=id,name,folder,remoteItem,parentReference');
        loc = locOf(item);
        trail.push({ name: item.name, loc });
      } catch (e) {
        if (e.status === 404) break;
        throw e;
      }
    }
    const out = { trail, rest: segs.slice(i) };
    if (!out.rest.length) resolvedCache.set(key, out);
    return out;
  }

  async function uploadFile(parts, file) {
    // Resolve as much of the path as already exists, then PUT the rest: OneDrive creates any
    // missing folders (e.g. a new month), and "rename" avoids overwriting a same-named file.
    const { trail, rest } = await resolvePath(parts);
    const loc = trail.length ? trail[trail.length - 1].loc : null;
    return graph(`${itemUrl(loc, [...rest, file.name])}/content?@microsoft.graph.conflictBehavior=rename`, {
      method: 'PUT',
      headers: { 'Content-Type': file.type },
      body: file.blob,
    });
  }

  // ---------- Save on the phone (share menu / download) ----------
  let readyFiles = null;

  async function saveToPhone() {
    showStatus('busy', 'Preparing file…');
    readyFiles = await buildFiles();
    hideStatus();
    // Open the share menu right away. Some browsers refuse because preparing the file
    // took too long after the tap; then we show a button that opens it on the next tap.
    const ok = await shareReady();
    if (ok === null) {
      $('readyText').textContent = 'Your file is ready: ' + readyFiles.map((f) => f.name).join(', ');
      $('readyCard').hidden = false;
    }
  }

  // Returns true when saved, false when the person cancelled, null when it couldn't open.
  async function shareReady() {
    if (!readyFiles) return false;
    const files = readyFiles.map((f) => new File([f.blob], f.name, { type: f.type }));
    if (navigator.canShare && navigator.canShare({ files })) {
      try {
        await navigator.share({ files, title: readyFiles[0].name });
        finishPhoneSave();
        return true;
      } catch (e) {
        if (e.name === 'AbortError') return false;          // cancelled: keep the scan
        if (e.name !== 'NotAllowedError') { download(); return true; }
        return null;
      }
    }
    download();
    return true;
  }

  function download() {
    if (!readyFiles) return;
    for (const f of readyFiles) {
      const a = document.createElement('a');
      a.href = URL.createObjectURL(f.blob);
      a.download = f.name;
      document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    }
    finishPhoneSave();
  }

  function finishPhoneSave() {
    const names = readyFiles.map((f) => f.name).join(', ');
    readyFiles = null;
    $('readyCard').hidden = true;
    showStatus('ok', '✓ Saved: ' + names);
    resetForm();
  }

  async function save() {
    if (!pages.length) return;
    if (!onedriveMode()) {
      try { await saveToPhone(); }
      catch (e) { showStatus('err', 'Could not create the file: ' + (e.message || e)); }
      return;
    }
    const saveBtn = $('saveBtn');
    saveBtn.disabled = true;
    try {
      await getToken(); // fail fast (or redirect to sign in) before doing work
      showStatus('busy', 'Preparing file…');
      const files = await buildFiles();
      const parts = folderPath();
      const results = [];
      for (let i = 0; i < files.length; i++) {
        showStatus('busy', `Uploading ${files.length > 1 ? `${i + 1} of ${files.length}` : ''}…`);
        results.push(await uploadFile(parts, files[i]));
      }
      results.forEach(addRecent);
      showStatus('ok', `✓ Saved to OneDrive/${parts.join('/')}`);
      resetForm();
    } catch (e) {
      if (e && e.errorCode === 'interaction_in_progress') return;
      showStatus('err', 'Upload failed: ' + (e.message || e) + '. Your scan is still here, so you can try again.');
    } finally {
      saveBtn.disabled = false;
    }
  }

  function addRecent(item) {
    $('recentCard').hidden = false;
    const li = document.createElement('li');
    const a = document.createElement('a');
    a.href = item.webUrl; a.target = '_blank'; a.rel = 'noopener';
    a.textContent = item.name;
    li.append(a);
    $('recent').prepend(li);
  }

  function resetForm() {
    pages = [];
    $('fMerchant').value = '';
    $('fAmount').value = '';
    $('fDate').value = today();
    clearDraft();
    renderPages();
  }

  // Keep typed details across a sign-in redirect (images are too large to persist reliably).
  function saveDraft() {
    try {
      sessionStorage.setItem('rs.draft', JSON.stringify({
        date: $('fDate').value, amount: $('fAmount').value, merchant: $('fMerchant').value,
        cat: $('fCategory').value, acct: $('fAccount').value,
      }));
    } catch { }
  }
  function restoreDraft() {
    try {
      const d = JSON.parse(sessionStorage.getItem('rs.draft') || 'null');
      if (!d) return;
      $('fDate').value = d.date || today(); $('fAmount').value = d.amount || '';
      $('fMerchant').value = d.merchant || ''; if (d.cat) $('fCategory').value = d.cat;
      if (d.acct) $('fAccount').value = d.acct;
    } catch { }
  }
  function clearDraft() { try { sessionStorage.removeItem('rs.draft'); } catch { } }

  // ---------- Status ----------
  function showStatus(kind, text) {
    const s = $('status');
    s.hidden = false; s.className = 'status ' + kind; s.textContent = text;
    if (kind === 'ok') setTimeout(() => { if (s.textContent === text) s.hidden = true; }, 6000);
  }
  function hideStatus() { $('status').hidden = true; }

  // ---------- Settings dialog ----------
  function fillSelect(sel, list) {
    const cur = sel.value;
    sel.innerHTML = '';
    list.split(',').map((s) => s.trim()).filter(Boolean).forEach((c) => {
      const o = document.createElement('option'); o.value = o.textContent = c; sel.append(o);
    });
    if (cur && [...sel.options].some((o) => o.value === cur)) sel.value = cur;
  }
  function fillCategories() {
    fillSelect($('fCategory'), settings.cats);
    fillSelect($('fAccount'), settings.accounts);
  }

  function syncModeFields() {
    const od = $('sMode').value === 'onedrive';
    $('odSettings').hidden = !od;
    $('phoneHint').hidden = od;
    document.querySelectorAll('.browse-btn').forEach((b) => { b.hidden = !od; });
    if (!od) $('browser').hidden = true;
  }

  function openSettings() {
    $('sMode').value = settings.mode;
    syncModeFields();
    $('sClientId').value = settings.clientId;
    $('sTenant').value = settings.tenant;
    $('sFolder').value = settings.folder;
    $('sSub').value = settings.sub;
    $('sFormat').value = settings.format;
    $('sCats').value = settings.cats;
    $('sDepFolder').value = settings.depFolder;
    $('sDepSub').value = settings.depSub;
    $('sAccounts').value = settings.accounts;
    $('browser').hidden = true;
    $('settings').showModal();
  }

  async function onSettingsClose() {
    if ($('settings').returnValue !== 'save') return;
    const prevClient = settings.clientId;
    const prevMode = settings.mode;
    const prevTenant = settings.tenant;
    settings = {
      mode: $('sMode').value,
      clientId: $('sClientId').value.trim(),
      tenant: $('sTenant').value.trim(),
      folder: $('sFolder').value.trim().replace(/^\/+|\/+$/g, '') || 'Receipts',
      sub: $('sSub').value,
      format: $('sFormat').value,
      cats: $('sCats').value || DEFAULTS.cats,
      depFolder: $('sDepFolder').value.trim().replace(/^\/+|\/+$/g, '') || 'Deposits',
      depSub: $('sDepSub').value,
      accounts: $('sAccounts').value || DEFAULTS.accounts,
    };
    storeSettings(settings);
    fillCategories();
    updateDest();
    if (settings.clientId !== prevClient || settings.mode !== prevMode || settings.tenant !== prevTenant) {
      account = null; msalApp = null; await initAuth();
    }
  }

  // Simple OneDrive folder browser
  let browseTarget = 'sFolder';
  // trail: [{ name, loc }] from the OneDrive root down to the folder being shown.
  async function browse(trail) {
    const box = $('browser');
    box.hidden = false;
    box.textContent = 'Loading…';
    try {
      const loc = trail.length ? trail[trail.length - 1].loc : null;
      const names = trail.map((t) => t.name);
      const data = await graph(itemUrl(loc) + '/children?$select=id,name,folder,remoteItem,parentReference&$top=999');
      box.innerHTML = '';
      const use = document.createElement('div');
      use.className = 'use';
      use.textContent = '✓ Use "/' + (names.join('/') || '(OneDrive root)') + '"';
      use.onclick = () => { $(browseTarget).value = names.join('/'); box.hidden = true; };
      box.append(use);
      if (trail.length) {
        const up = document.createElement('div'); up.className = 'up'; up.textContent = '↑ Up';
        up.onclick = () => browse(trail.slice(0, -1)); box.append(up);
      }
      data.value.filter(isFolder).sort((a, b) => a.name.localeCompare(b.name)).forEach((f) => {
        const d = document.createElement('div');
        d.textContent = (f.remoteItem ? '🔗 ' : '📁 ') + f.name;
        d.onclick = () => browse([...trail, { name: f.name, loc: locOf(f) }]);
        box.append(d);
      });
    } catch (e) {
      box.textContent = 'Could not load folders: ' + e.message;
    }
  }

  // ---------- Wire up ----------
  $('cameraInput').addEventListener('change', (e) => { addFiles(e.target.files); e.target.value = ''; });
  $('fileInput').addEventListener('change', (e) => { addFiles(e.target.files); e.target.value = ''; });
  $('fEnhance').addEventListener('change', renderPages);
  ['fDate', 'fAmount', 'fMerchant', 'fCategory', 'fAccount'].forEach((id) => $(id).addEventListener('input', updateDest));
  $('saveBtn').addEventListener('click', save);
  $('discardBtn').addEventListener('click', () => { if (confirm('Discard this scan?')) resetForm(); });
  $('signInBtn').addEventListener('click', () => signIn().catch((e) => showStatus('err', e.message)));
  $('signOutBtn').addEventListener('click', () => signOut().catch((e) => showStatus('err', e.message)));
  $('settingsBtn').addEventListener('click', openSettings);
  $('settings').addEventListener('close', onSettingsClose);
  $('sMode').addEventListener('change', syncModeFields);
  $('shareBtn').addEventListener('click', () => shareReady());
  $('downloadBtn').addEventListener('click', download);
  $('tReceipt').addEventListener('click', () => setType('receipt'));
  $('tDeposit').addEventListener('click', () => setType('deposit'));
  document.querySelectorAll('.browse-btn').forEach((b) => b.addEventListener('click', () => {
    browseTarget = b.dataset.target;
    // Show the folder list right under the folder field being browsed.
    b.closest('label').after($('browser'));
    if (!account) { $('browser').hidden = false; $('browser').textContent = 'Sign in first to browse folders.'; return; }
    // Open at the deepest part of the typed folder that exists.
    const start = $(browseTarget).value.split('/').map((s) => s.trim()).filter(Boolean);
    resolvePath(start).then((r) => browse(r.trail)).catch(() => browse([]));
  }));

  fillCategories();
  $('fDate').value = today();
  restoreDraft();
  setType(docType);
  initAuth().catch((e) => showStatus('err', 'Sign-in setup failed: ' + e.message));
  if (onedriveMode() && !settings.clientId) setTimeout(openSettings, 300);

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').catch(() => { });
  }
})();
