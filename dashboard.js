// Link Status Checker - made by Amar
(() => {
  const MAX_LINKS = 1000;
  const $ = (id) => document.getElementById(id);
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  const LABEL = { '': 'Pending', checking: 'Checking…', working: 'Working', down: 'Down' };
  const XLS_LABEL = { '': 'Not checked', checking: 'Not checked', working: 'Working', down: 'Down' };

  let items = [];
  let nextId = 1;
  let running = false, paused = false, stopFlag = false;
  let filter = 'all';
  const rowMap = new Map();
  let saveTimer = null;

  /* ---------- storage ---------- */
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      chrome.storage.local.set({ ver: 3, items, settings: { conc: $('conc').value, wait: $('wait').value } });
    }, 300);
  }

  /* ---------- helpers ---------- */
  function setMsg(text, kind) {
    const m = $('msg');
    m.textContent = text || '';
    m.className = 'msg' + (kind ? ' ' + kind : '');
  }

  function ytId(u) {
    const m = String(u).match(/(?:youtube\.com\/(?:shorts\/|watch\?(?:.*&)?v=|embed\/|live\/|v\/)|youtu\.be\/)([\w-]{11})/i);
    return m ? m[1] : null;
  }

  function extractLinks(text) {
    const m = String(text || '').match(/https?:\/\/[^\s"'<>,;)\]]+/gi) || [];
    return m.map((s) => s.replace(/[.,]+$/, ''));
  }

  function bucket(it) {
    if (it.status === 'working') return 'working';
    if (it.status === 'down') return 'down';
    return 'pending';
  }

  /* ---------- adding links ---------- */
  function addLinks(urls) {
    const have = new Set(items.map((i) => i.url));
    let added = 0, dups = 0, over = 0, notYt = 0;
    for (const u of urls) {
      if (!ytId(u)) { notYt++; continue; }
      if (have.has(u)) { dups++; continue; }
      if (items.length >= MAX_LINKS) { over++; continue; }
      have.add(u);
      items.push({ id: nextId++, url: u, status: '', reason: '', checkedAt: '' });
      added++;
    }
    const parts = [added + ' link' + (added === 1 ? '' : 's') + ' added'];
    if (dups) parts.push(dups + ' duplicate' + (dups === 1 ? '' : 's') + ' skipped');
    if (notYt) parts.push(notYt + ' non-YouTube link' + (notYt === 1 ? '' : 's') + ' ignored');
    if (over) parts.push(over + ' ignored (limit is ' + MAX_LINKS + ' links at a time)');
    setMsg(parts.join(', ') + '.', over || (notYt && !added) ? 'err' : 'good');
    save();
    renderAll();
  }

  /* ---------- Excel / CSV import ---------- */
  async function readXlsx(file) {
    const zip = await JSZip.loadAsync(await file.arrayBuffer());
    const parser = new DOMParser();
    const out = [];

    const strs = [];
    const ssFile = zip.file('xl/sharedStrings.xml');
    if (ssFile) {
      const doc = parser.parseFromString(await ssFile.async('string'), 'application/xml');
      doc.querySelectorAll('si').forEach((si) => {
        strs.push([...si.querySelectorAll('t')].map((t) => t.textContent).join(''));
      });
    }

    const sheetNames = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
    for (const name of sheetNames) {
      const doc = parser.parseFromString(await zip.file(name).async('string'), 'application/xml');
      doc.querySelectorAll('c').forEach((c) => {
        const t = c.getAttribute('t');
        const vEl = c.querySelector('v');
        if (t === 's') {
          const idx = vEl ? parseInt(vEl.textContent, 10) : -1;
          if (strs[idx] !== undefined) out.push(strs[idx]);
        } else if (t === 'inlineStr') {
          out.push([...c.querySelectorAll('t')].map((x) => x.textContent).join(''));
        } else if (vEl) {
          out.push(vEl.textContent);
        }
      });
      // links stored as cell hyperlinks (display text can differ from the real URL)
      const relName = name.replace('worksheets/', 'worksheets/_rels/') + '.rels';
      const relFile = zip.file(relName);
      if (relFile) {
        const rdoc = parser.parseFromString(await relFile.async('string'), 'application/xml');
        rdoc.querySelectorAll('Relationship').forEach((r) => {
          if (/hyperlink$/.test(r.getAttribute('Type') || '')) out.push(r.getAttribute('Target') || '');
        });
      }
    }
    return out.join('\n');
  }

  async function importFile(file) {
    try {
      const ext = (file.name.split('.').pop() || '').toLowerCase();
      let text;
      if (ext === 'xlsx') text = await readXlsx(file);
      else if (ext === 'csv' || ext === 'txt') text = await file.text();
      else { setMsg('Only .xlsx, .csv or .txt files can be imported. Save old .xls files as .xlsx first.', 'err'); return; }
      const urls = extractLinks(text);
      if (!urls.length) { setMsg('No links (http / https) found in that file.', 'err'); return; }
      addLinks(urls);
    } catch (e) {
      setMsg('Could not read that file: ' + e.message, 'err');
    }
  }

  /* ---------- Excel export ---------- */
  const xmlEsc = (s) => String(s == null ? '' : s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  const sCell = (ref, val, style) =>
    `<c r="${ref}" s="${style || 0}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(val)}</t></is></c>`;
  const nCell = (ref, val) => `<c r="${ref}"><v>${val}</v></c>`;

  async function exportExcel() {
    const sel = $('exportSel').value;
    const rows = items.filter((it) => sel === 'all' || bucket(it) === sel);
    if (!rows.length) { setMsg('Nothing to export for that selection.', 'err'); return; }

    const header = ['S.No', 'Link', 'Status', 'Reason', 'Checked at'];
    const cols = 'ABCDE';
    let sheetRows = '<row r="1">' + header.map((h, i) => sCell(cols[i] + '1', h, 1)).join('') + '</row>';
    rows.forEach((it, i) => {
      const r = i + 2;
      const stStyle = it.status === 'working' ? 2 : it.status === 'down' ? 3 : 0;
      sheetRows += `<row r="${r}">` +
        nCell('A' + r, i + 1) +
        sCell('B' + r, it.url) +
        sCell('C' + r, XLS_LABEL[it.status] || '', stStyle) +
        sCell('D' + r, it.reason) +
        sCell('E' + r, it.checkedAt) +
        '</row>';
    });

    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="7" customWidth="1"/><col min="2" max="2" width="70" customWidth="1"/><col min="3" max="3" width="16" customWidth="1"/><col min="4" max="4" width="48" customWidth="1"/><col min="5" max="5" width="20" customWidth="1"/></cols><sheetData>${sheetRows}</sheetData><autoFilter ref="A1:E${rows.length + 1}"/></worksheet>`;

    const fill = (rgb) => `<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor indexed="64"/></patternFill></fill>`;
    const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('FF0F4C5C')}${fill('FFD6F0E0')}${fill('FFF8D7D4')}${fill('FFFBEBC8')}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

    const zip = new JSZip();
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
    zip.file('docProps/core.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Amar</dc:creator><dc:title>Link Status Checker - Made by Amar</dc:title></cp:coreProperties>`);
    zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="${NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Link Status" sheetId="1" r:id="rId1"/></sheets></workbook>`);
    zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file('xl/worksheets/sheet1.xml', sheet);
    zip.file('xl/styles.xml', styles);

    const blob = await zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const d = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const name = `link-status-${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}.xlsx`;
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    setMsg(rows.length + ' rows exported to ' + name, 'good');
  }

  /* ---------- rendering ---------- */
  function makeRow(it) {
    const tr = document.createElement('tr');
    tr.innerHTML = '<td class="n"></td><td class="u"><a target="_blank" rel="noopener noreferrer"></a></td><td class="s"><span class="pill"></span></td><td class="r"></td>';
    const a = tr.querySelector('a');
    a.textContent = it.url;
    a.href = it.url;
    rowMap.set(it.id, tr);
    paintRow(it, tr);
    return tr;
  }

  function paintRow(it, tr) {
    tr = tr || rowMap.get(it.id);
    if (!tr) return;
    const pill = tr.querySelector('.pill');
    pill.textContent = LABEL[it.status] || 'Pending';
    pill.className = 'pill ' + (it.status || '');
    tr.querySelector('.r').textContent = it.reason || '';
    tr.hidden = !(filter === 'all' || bucket(it) === filter);
  }

  function renumber() {
    let n = 0;
    for (const it of items) {
      const tr = rowMap.get(it.id);
      if (tr && !tr.hidden) tr.querySelector('.n').textContent = ++n;
    }
  }

  function renderAll() {
    const body = $('rows');
    body.textContent = '';
    rowMap.clear();
    const frag = document.createDocumentFragment();
    for (const it of items) frag.appendChild(makeRow(it));
    body.appendChild(frag);
    renumber();
    updateStats();
    syncButtons();
  }

  function updateRow(it) {
    paintRow(it);
    if (filter !== 'all') renumber();
    updateStats();
  }

  function updateStats() {
    let ok = 0, bad = 0;
    for (const it of items) {
      if (it.status === 'working') ok++;
      else if (it.status === 'down') bad++;
    }
    const total = items.length;
    $('sTotal').textContent = total;
    $('sDone').textContent = ok + bad;
    $('sOk').textContent = ok;
    $('sBad').textContent = bad;
    $('countNum').textContent = total;
    const pct = (n) => (total ? (n / total) * 100 : 0) + '%';
    $('bOk').style.width = pct(ok);
    $('bBad').style.width = pct(bad);
    $('empty').hidden = total > 0;
  }

  function syncButtons() {
    $('startBtn').disabled = running || !items.some((i) => !i.status);
    $('pauseBtn').disabled = !running;
    $('pauseBtn').textContent = paused ? 'Resume' : 'Pause';
    $('stopBtn').disabled = !running;
    $('recheckBtn').disabled = running || !items.some((i) => i.status === 'down');
    $('clearBtn').disabled = running;
    $('addBtn').disabled = running;
    $('conc').disabled = running;
  }

  /* ---------- the checker ---------- */

  // Runs INSIDE the opened YouTube page (MAIN world). Must stay self-contained.
  // "working" only when the REQUESTED video is really playing (time moving forward).
  function detectYT(id, final) {
    const S = (window.__lsc = window.__lsc || { t: null, c: null, n: 0, bad: 0, off: 0 });
    const href = location.href;

    // the YouTube player object (works for normal videos and Shorts)
    const player = [...document.querySelectorAll('#movie_player, #shorts-player, .html5-video-player')]
      .find((p) => typeof p.getVideoData === 'function');

    // 1. Did YouTube itself say the video can't be played?
    let status = '', why = '';
    try {
      const pr = window.ytInitialPlayerResponse;
      if (pr && pr.playabilityStatus && (!pr.videoDetails || pr.videoDetails.videoId === id)) {
        status = pr.playabilityStatus.status || '';
        why = pr.playabilityStatus.reason || '';
      }
    } catch (e) {}
    const errEl = document.querySelector('.ytp-error, yt-player-error-message-renderer');
    const errText = errEl ? (errEl.innerText || '').trim().split('\n')[0].slice(0, 80) : '';
    let badReason = '';
    if (status && status !== 'OK') badReason = 'YouTube: ' + (why || status).slice(0, 80);
    else if (errText) badReason = 'YouTube: ' + errText;

    // 2. Is the player on the SAME video we asked for? (removed shorts often redirect / show another one)
    let curId = '';
    try { curId = (player && player.getVideoData && player.getVideoData().video_id) || ''; } catch (e) {}
    const urlHasId = href.includes(id);
    const sameVideo = urlHasId && (!curId || curId === id);

    // 3. Start it (muted) and see if it is really playing
    S.n = (S.n || 0) + 1;
    const root = player || document;
    const vids = [...root.querySelectorAll('video')].filter((x) => !x.error);
    const v = vids.find((x) => x.readyState >= 1 && isFinite(x.duration) && x.duration > 0) || vids[0] || null;
    let ps = null, ct = null;
    try { if (player) { ps = player.getPlayerState(); ct = player.getCurrentTime(); } } catch (e) {}
    try { if (player && player.mute) player.mute(); } catch (e) {}
    try { if (player && ps !== 1 && player.playVideo) player.playVideo(); } catch (e) {}
    try {
      if (v) {
        v.muted = true;
        if (v.paused) { const p = v.play(); if (p && p.catch) p.catch(() => {}); }
      }
    } catch (e) {}
    if (S.n >= 3 && ps !== 1) {
      // still not playing: press the big play button like a human would
      const big = document.querySelector('.ytp-large-play-button');
      try { if (big && big.offsetParent !== null) big.click(); } catch (e) {}
    }
    let playing = false;
    if (v && S.t !== null && S.t !== undefined && v.currentTime > S.t + 0.2 && !v.paused) playing = true;
    if (ct !== null && S.c !== null && S.c !== undefined && ct > S.c + 0.2 && ps === 1) playing = true;
    S.t = v ? v.currentTime : S.t;
    S.c = ct !== null ? ct : S.c;
    const diag = 'rs=' + (v ? v.readyState : 'none') + ', state=' + ps + ', tab=' + document.visibilityState;

    if (playing && sameVideo && !badReason) return { state: 'working', reason: 'Video is playing' };

    if (badReason) {
      S.bad++;
      if (S.bad >= 2 || final) return { state: 'down', reason: badReason };
    } else {
      S.bad = 0;
    }
    if (!sameVideo) {
      S.off++;
      if (S.off >= 4 || final) {
        return { state: 'down', reason: urlHasId ? 'Another video is playing (this one is removed / unavailable)' : 'Redirected away (video removed / unavailable)' };
      }
    } else {
      S.off = 0;
    }

    if (final) return { state: 'down', reason: (v ? 'Video is not playing' : 'Video did not load') + ' (' + diag + ')' };
    return { state: 'pending', hidden: document.visibilityState === 'hidden' };
  }

  function navigate(tabId, url, timeoutMs) {
    return new Promise((resolve) => {
      let done = false;
      const finish = (r) => {
        if (done) return;
        done = true;
        clearTimeout(tm);
        chrome.tabs.onUpdated.removeListener(listener);
        resolve(r);
      };
      const listener = (id, info) => { if (id === tabId && info.status === 'complete') finish('complete'); };
      const tm = setTimeout(() => finish('timeout'), timeoutMs);
      chrome.tabs.onUpdated.addListener(listener);
      chrome.tabs.update(tabId, { url }).catch(() => finish('error'));
    });
  }

  const isErrPage = (url) => /^chrome-error:\/\//.test(url || '');

  async function checkUrl(url, w) {
    const id = ytId(url);
    if (!id) return { status: 'down', reason: 'Not a valid YouTube video link' };

    // Fast path: oEmbed 404/400 = removed / private / wrong ID
    try {
      const r = await fetch('https://www.youtube.com/oembed?format=json&url=' +
        encodeURIComponent('https://www.youtube.com/watch?v=' + id));
      if (r.status === 404 || r.status === 400) return { status: 'down', reason: 'Video removed or private (YouTube)' };
    } catch (e) { /* ignore, fall back to opening the page */ }
    if (stopFlag) return { aborted: true };

    const waitSec = parseInt($('wait').value, 10) || 15;
    await navigate(w.tabId, url, 25000);
    if (stopFlag) return { aborted: true };

    let lastTab = await chrome.tabs.get(w.tabId);
    if (isErrPage(lastTab.url)) return { status: 'down', reason: 'Page not reachable (DNS / network error)' };

    for (let i = 0; i < waitSec; i++) {
      if (stopFlag) return { aborted: true };
      const final = i === waitSec - 1;
      let r = null;
      try {
        const res = await chrome.scripting.executeScript({ target: { tabId: w.tabId }, world: 'MAIN', func: detectYT, args: [id, final] });
        r = res && res[0] && res[0].result;
      } catch (e) {
        lastTab = await chrome.tabs.get(w.tabId).catch(() => null);
        if (lastTab && isErrPage(lastTab.url)) return { status: 'down', reason: 'Page not reachable (DNS / network error)' };
      }
      if (r && r.state !== 'pending') return { status: r.state, reason: r.reason };
      // Chrome hides covered windows and YouTube won't play there: bring this window to the front
      if (r && r.hidden && (i === 1 || i % 4 === 3)) {
        chrome.windows.update(w.winId, { focused: true, drawAttention: false }).catch(() => {});
      }
      await sleep(1000);
    }
    return { status: 'down', reason: 'Video is not playing' };
  }

  // Normal muted windows spread over the screen. Each one stays partly visible, so YouTube really plays it.
  async function makeWorker(k, n) {
    const W = 500, H = 560;
    const cols = n <= 4 ? n : 4;
    const rows = Math.ceil(n / cols);
    const sl = screen.availLeft || 0, st = screen.availTop || 0;
    const stepX = cols > 1 ? Math.max(30, Math.floor((screen.availWidth - W) / (cols - 1))) : 0;
    const stepY = rows > 1 ? Math.max(30, Math.floor((screen.availHeight - H) / (rows - 1))) : 0;
    const win = await chrome.windows.create({
      url: 'about:blank', type: 'normal', focused: true,
      width: W, height: H, left: sl + (k % cols) * stepX, top: st + Math.floor(k / cols) * stepY
    });
    const tabId = win.tabs[0].id;
    await chrome.tabs.update(tabId, { muted: true }).catch(() => {});
    return { winId: win.id, tabId, k, n };
  }

  async function processItem(it, w) {
    it.status = 'checking';
    it.reason = '';
    updateRow(it);
    let res;
    try {
      res = await checkUrl(it.url, w);
    } catch (e) {
      if (/No tab with id|No window with id/i.test(String(e && e.message))) {
        try { Object.assign(w, await makeWorker(w.k, w.n)); } catch (e2) { /* ignore */ }
        res = { status: '', reason: '', aborted: true };
        it.retry = true;
      } else {
        res = { status: 'down', reason: 'Check error: ' + (e && e.message ? e.message : e) };
      }
    }
    if (res.aborted) {
      it.status = '';
      it.reason = '';
    } else {
      it.status = res.status;
      it.reason = res.reason;
      it.checkedAt = new Date().toLocaleString();
    }
    updateRow(it);
    save();
  }

  async function startRun() {
    if (running) return;
    const queue = items.filter((i) => !i.status);
    if (!queue.length) { setMsg('Nothing pending to check.', 'err'); return; }
    running = true; paused = false; stopFlag = false;
    syncButtons();
    setMsg('Checking ' + queue.length + ' link' + (queue.length === 1 ? '' : 's') + '…');

    const n = Math.min(parseInt($('conc').value, 10) || 10, queue.length);
    let workers = [];
    try {
      workers = await Promise.all(Array.from({ length: n }, (_, k) => makeWorker(k, n)));
      let qi = 0;
      await Promise.all(workers.map(async (w) => {
        while (!stopFlag) {
          while (paused && !stopFlag) await sleep(300);
          if (stopFlag) break;
          const it = queue[qi++];
          if (!it) break;
          await processItem(it, w);
          if (it.retry) { it.retry = false; queue.push(it); }
        }
      }));
    } catch (e) {
      setMsg('Could not run: ' + e.message, 'err');
    }
    for (const w of workers) chrome.windows.remove(w.winId).catch(() => {});
    for (const it of items) if (it.status === 'checking') it.status = '';
    running = false; paused = false;
    syncButtons();
    renderAll();
    save();
    const left = items.filter((i) => !i.status).length;
    setMsg(stopFlag ? 'Stopped. ' + left + ' link(s) still pending.' : 'Done. All links checked.', stopFlag ? '' : 'good');
  }

  /* ---------- events ---------- */
  $('addBtn').addEventListener('click', () => {
    const urls = extractLinks($('links').value);
    if (!urls.length) { setMsg('Paste at least one link starting with http:// or https://', 'err'); return; }
    addLinks(urls);
    $('links').value = '';
  });
  $('file').addEventListener('change', async (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (f) await importFile(f);
  });
  $('startBtn').addEventListener('click', startRun);
  $('pauseBtn').addEventListener('click', () => {
    paused = !paused;
    setMsg(paused ? 'Paused. Links already open will finish first.' : 'Resumed.');
    syncButtons();
  });
  $('stopBtn').addEventListener('click', () => { stopFlag = true; paused = false; setMsg('Stopping…'); });
  $('recheckBtn').addEventListener('click', () => {
    for (const it of items) if (it.status === 'down') { it.status = ''; it.reason = ''; }
    renderAll();
    startRun();
  });
  $('clearBtn').addEventListener('click', () => {
    if (!items.length) return;
    if (!confirm('Remove all ' + items.length + ' links and results?')) return;
    items = [];
    nextId = 1;
    save();
    renderAll();
    setMsg('Cleared.');
  });
  $('exportBtn').addEventListener('click', exportExcel);
  $('conc').addEventListener('change', save);
  $('wait').addEventListener('change', save);
  $('chips').addEventListener('click', (e) => {
    const b = e.target.closest('.chip');
    if (!b) return;
    filter = b.dataset.f;
    document.querySelectorAll('.chip').forEach((c) => c.classList.toggle('on', c === b));
    for (const it of items) paintRow(it);
    renumber();
  });
  window.addEventListener('beforeunload', (e) => {
    if (running) { e.preventDefault(); e.returnValue = ''; }
  });

  /* ---------- init ---------- */
  chrome.storage.local.get(['items', 'settings', 'ver']).then((st) => {
    if (st.settings) {
      if (st.settings.conc && st.ver === 3) $('conc').value = st.settings.conc;
      if (st.settings.wait && st.ver === 3) $('wait').value = st.settings.wait;
    }
    items = Array.isArray(st.items) ? st.items.filter((i) => ytId(i.url)) : [];
    if (st.ver !== 3) {
      // results from the old version were unreliable: keep the links, check them again
      for (const it of items) { it.status = ''; it.reason = ''; it.checkedAt = ''; delete it.platform; }
      chrome.storage.local.set({ ver: 3 });
    }
    for (const it of items) if (it.status === 'checking') it.status = '';
    nextId = items.reduce((m, i) => Math.max(m, i.id || 0), 0) + 1;
    renderAll();
  });
})();
