/* OneDrive Live .docx + Sidecar .dn.json + Offline Sync Plugin for DarsnameNegar */
(function () {
  'use strict';

  const OD_DB_NAME = 'dn-onedrive-sync';
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const SCOPES = 'Files.ReadWrite offline_access User.Read';
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const JSZIP_CDN = 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js';

  // ---------------- IndexedDB Helpers ----------------
  function openDB(name, storeName, keyPath) {
    return new Promise((res, rej) => {
      const r = indexedDB.open(name, 1);
      r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains(storeName)) r.result.createObjectStore(storeName, { keyPath }); };
      r.onsuccess = () => res(r.result);
      r.onerror = () => rej(r.error);
    });
  }
  async function odGet(key) {
    const db = await openDB(OD_DB_NAME, 'meta', 'k');
    return new Promise(res => { const tx = db.transaction('meta', 'readonly'); const r = tx.objectStore('meta').get(key); tx.oncomplete = () => res(r.result?.v ?? null); });
  }
  async function odSet(key, val) {
    const db = await openDB(OD_DB_NAME, 'meta', 'k');
    return new Promise(res => { const tx = db.transaction('meta', 'readwrite'); tx.objectStore('meta').put({ k: key, v: val }); tx.oncomplete = () => res(true); });
  }
  async function dnBooksDB() {
    return new Promise(res => { const r = indexedDB.open('darsnamenegar'); r.onsuccess = () => res(r.result); r.onerror = () => res(null); });
  }
  async function dnGetBook(id) {
    const db = await dnBooksDB(); if (!db) return null;
    return new Promise(res => { const tx = db.transaction('books', 'readonly'); const r = tx.objectStore('books').get(id); tx.oncomplete = () => res(r.result || null); });
  }
  async function dnPutBook(rec) {
    const db = await dnBooksDB(); if (!db) return null;
    return new Promise(res => { const tx = db.transaction('books', 'readwrite'); tx.objectStore('books').put(rec); tx.oncomplete = () => res(true); });
  }

  // ---------------- Load JSZip (with offline cache) ----------------
  function loadJSZip() {
    if (window.JSZip) return Promise.resolve(window.JSZip);
    return new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = JSZIP_CDN;
      s.onload = () => res(window.JSZip);
      s.onerror = () => rej(new Error('کتابخانه JSZip بارگیری نشد (یک بار با اینترنت باز کنید تا آفلاین ذخیره شود)'));
      document.head.appendChild(s);
    });
  }

  // ---------------- PKCE OAuth 2.0 for Microsoft OneDrive (SPA) ----------------
  const cfg = () => JSON.parse(localStorage.getItem('dn-od-cfg') || '{}');
  const saveCfg = o => localStorage.setItem('dn-od-cfg', JSON.stringify(Object.assign(cfg(), o)));

  function b64url(buf) {
    return btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  async function startLogin() {
    const c = cfg();
    if (!c.clientId) return alert('ابتدا Client ID مایکروسافت را در تنظیمات OneDrive وارد کنید.');
    const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
    const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier));
    const challenge = b64url(digest);
    sessionStorage.setItem('dn-od-verifier', verifier);
    const redirectUri = location.origin + location.pathname;
    const url = `https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize?client_id=${encodeURIComponent(c.clientId)}&response_type=code&redirect_uri=${encodeURIComponent(redirectUri)}&response_mode=query&scope=${encodeURIComponent(SCOPES)}&code_challenge=${challenge}&code_challenge_method=S256`;
    location.href = url;
  }

  async function handleOAuthCallback() {
    const params = new URLSearchParams(location.search);
    const code = params.get('code');
    if (!code) return;
    const verifier = sessionStorage.getItem('dn-od-verifier');
    const c = cfg();
    if (!verifier || !c.clientId) return;
    const redirectUri = location.origin + location.pathname;
    const body = new URLSearchParams({
      client_id: c.clientId,
      grant_type: 'authorization_code',
      code,
      redirect_uri: redirectUri,
      code_verifier: verifier,
      scope: SCOPES
    });
    const r = await fetch('https://login.microsoftonline.com/consumers/oauth2/v2.0/token', {
      method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body
    });
    const j = await r.json();
    if (j.access_token) {
      saveCfg({ accessToken: j.access_token, refreshToken: j.refresh_token || c.refreshToken, exp: Date.now() + (j.expires_in - 60) * 1000 });
      history.replaceState({}, '', redirectUri);
      uiToast('اتصال به OneDrive با موفقیت برقرار شد ✓');
    } else {
      alert('خطا در ورود به OneDrive: ' + (j.error_description || j.error));
    }
  }

  async function getToken() {
    const c = cfg();
    if (!c.accessToken) throw new Error('به OneDrive متصل نیستید.');
    if (Date.now() < (c.exp || 0)) return c.accessToken;
    if (!c.refreshToken || !c.clientId) throw new Error('نشست منقضی شده؛ دوباره وارد OneDrive شوید.');
    const body = new URLSearchParams({
      client_id: c.clientId, grant_type: 'refresh_token', refresh_token: c.refreshToken, scope: SCOPES
    });
    const r = await fetch('https://login.microsoftonline.com/consumers/oauth2/v2.0/token', {
      method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body
    });
    const j = await r.json();
    if (!j.access_token) throw new Error('تمدید توکن ناموفق بود؛ دوباره وارد شوید.');
    saveCfg({ accessToken: j.access_token, refreshToken: j.refresh_token || c.refreshToken, exp: Date.now() + (j.expires_in - 60) * 1000 });
    return j.access_token;
  }

  async function graphFetch(path, opts = {}) {
    const tok = await getToken();
    const headers = Object.assign({ Authorization: 'Bearer ' + tok }, opts.headers || {});
    return fetch(path.startsWith('http') ? path : GRAPH + path, Object.assign({}, opts, { headers }));
  }

  // ---------------- Smart OOXML Parser & In-Place Patcher ----------------
  function headingLevelOf(pEl) {
    const pPr = pEl.getElementsByTagNameNS(W_NS, 'pPr')[0];
    if (!pPr) return 0;
    const pStyle = pPr.getElementsByTagNameNS(W_NS, 'pStyle')[0];
    if (pStyle) {
      const val = pStyle.getAttributeNS(W_NS, 'val') || pStyle.getAttribute('w:val') || '';
      const m = val.match(/^(?:Heading|عنوان)\s*([1-9])$/i) || val.match(/^([1-9])$/);
      if (m) return +m[1];
    }
    const outline = pPr.getElementsByTagNameNS(W_NS, 'outlineLvl')[0];
    if (outline) {
      const v = +(outline.getAttributeNS(W_NS, 'val') || outline.getAttribute('w:val'));
      if (!isNaN(v) && v >= 0 && v <= 8) return v + 1;
    }
    return 0;
  }

  function pToHtml(pEl) {
    const runs = Array.from(pEl.getElementsByTagNameNS(W_NS, 'r'));
    let out = '';
    for (const r of runs) {
      const rPr = r.getElementsByTagNameNS(W_NS, 'rPr')[0];
      const isB = rPr && rPr.getElementsByTagNameNS(W_NS, 'b').length > 0;
      const isI = rPr && rPr.getElementsByTagNameNS(W_NS, 'i').length > 0;
      const isU = rPr && rPr.getElementsByTagNameNS(W_NS, 'u').length > 0;
      let txt = '';
      for (const ch of r.childNodes) {
        if (ch.localName === 't') txt += ch.textContent;
        else if (ch.localName === 'tab') txt += '    ';
        else if (ch.localName === 'br') txt += '\n';
      }
      if (!txt) continue;
      let safe = txt.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])).replace(/\n/g, '<br>');
      if (isB) safe = `<strong>${safe}</strong>`;
      if (isI) safe = `<em>${safe}</em>`;
      if (isU) safe = `<u>${safe}</u>`;
      out += safe;
    }
    return out.trim() ? `<p>${out}</p>` : '';
  }

  function plainTextOfP(pEl) {
    return Array.from(pEl.getElementsByTagNameNS(W_NS, 't')).map(t => t.textContent).join('').trim();
  }

  async function parseDocxToBook(arrayBuffer, fileName, sidecarJson) {
    const JSZip = await loadJSZip();
    const zip = await JSZip.loadAsync(arrayBuffer);
    const xmlStr = await zip.file('word/document.xml').async('string');
    const doc = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
    const children = Array.from(body.childNodes).filter(n => n.nodeType === 1 && n.localName !== 'sectPr');

    const nodes = [];
    let cur = null;
    const baseTitle = fileName.replace(/\.docx$/i, '');

    children.forEach((el, idx) => {
      if (el.localName === 'p') {
        const lvl = headingLevelOf(el);
        if (lvl > 0) {
          cur = {
            id: 'odn_' + idx,
            level: lvl,
            title: plainTextOfP(el) || '(بی‌عنوان)',
            html: '',
            qs: [],
            mastery: 0,
            lastReviewedAt: 0,
            status: '',
            _odRange: { headIdx: idx, bodyIdxs: [] }
          };
          nodes.push(cur);
          return;
        }
        const h = pToHtml(el);
        if (!cur) {
          cur = { id: 'odn_intro', level: 1, title: 'مقدمه', html: '', qs: [], mastery: 0, lastReviewedAt: 0, status: '', _odRange: { headIdx: -1, bodyIdxs: [] } };
          nodes.push(cur);
        }
        if (h) cur.html += h;
        cur._odRange.bodyIdxs.push(idx);
      } else if (el.localName === 'tbl') {
        if (!cur) {
          cur = { id: 'odn_intro', level: 1, title: 'مقدمه', html: '', qs: [], mastery: 0, lastReviewedAt: 0, status: '', _odRange: { headIdx: -1, bodyIdxs: [] } };
          nodes.push(cur);
        }
        const rows = Array.from(el.getElementsByTagNameNS(W_NS, 'tr')).map(tr =>
          '<tr>' + Array.from(tr.getElementsByTagNameNS(W_NS, 'tc')).map(tc => `<td>${plainTextOfP(tc)}</td>`).join('') + '</tr>'
        ).join('');
        cur.html += `<table data-od-tbl="1"><tbody>${rows}</tbody></table>`;
        cur._odRange.bodyIdxs.push(idx);
      }
    });

    if (!nodes.length) {
      nodes.push({ id: 'odn_0', level: 1, title: baseTitle, html: '<p><br></p>', qs: [], mastery: 0, lastReviewedAt: 0, status: '', _odRange: { headIdx: -1, bodyIdxs: [] } });
    }

    const side = sidecarJson || {};
    const nodeMetaMap = side.nodeMeta || {};
    nodes.forEach(n => {
      const m = nodeMetaMap[n.title];
      if (m) {
        n.qs = m.qs || [];
        n.mastery = m.mastery || 0;
        n.lastReviewedAt = m.lastReviewedAt || 0;
        n.status = m.status || '';
      }
      n._origHtml = n.html;
      n._origTitle = n.title;
    });

    return {
      id: side.bookId || ('od_' + fileName.replace(/[^a-zA-Z0-9]/g, '_')),
      schema: 5,
      createdAt: side.createdAt || Date.now(),
      savedAt: Date.now(),
      meta: Object.assign({ title: baseTitle, subtitles: [], guide: '<p>متصل به فایل ورد در OneDrive.</p>', author: '', lang: 'fa', dir: 'rtl', refs: [] }, side.meta || {}),
      nodes,
      settings: side.settings || {},
      trash: side.trash || [],
      learn: side.learn || { prog: {}, read: {}, days: [], nsrs: {}, recall: {}, own: {}, time: {}, log: {}, exams: [], plan: {} }
    };
  }

  function makeWordParagraph(doc, text, styleId) {
    const p = doc.createElementNS(W_NS, 'w:p');
    const pPr = doc.createElementNS(W_NS, 'w:pPr');
    if (styleId) {
      const ps = doc.createElementNS(W_NS, 'w:pStyle');
      ps.setAttributeNS(W_NS, 'w:val', styleId);
      pPr.appendChild(ps);
    }
    const bidi = doc.createElementNS(W_NS, 'w:bidi');
    pPr.appendChild(bidi);
    p.appendChild(pPr);

    const r = doc.createElementNS(W_NS, 'w:r');
    const rPr = doc.createElementNS(W_NS, 'w:rPr');
    const rtl = doc.createElementNS(W_NS, 'w:rtl');
    rPr.appendChild(rtl);
    r.appendChild(rPr);

    const t = doc.createElementNS(W_NS, 'w:t');
    t.setAttribute('xml:space', 'preserve');
    t.textContent = text;
    r.appendChild(t);
    p.appendChild(r);
    return p;
  }

  async function patchDocxInPlace(origBuffer, bookData) {
    const JSZip = await loadJSZip();
    const zip = await JSZip.loadAsync(origBuffer);
    const xmlStr = await zip.file('word/document.xml').async('string');
    const doc = new DOMParser().parseFromString(xmlStr, 'application/xml');
    const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
    const origChildren = Array.from(body.childNodes).filter(n => n.nodeType === 1 && n.localName !== 'sectPr');

    let patchedCount = 0;

    for (const node of bookData.nodes) {
      if (!node._odRange) continue;
      const headChanged = node.title !== node._origTitle;
      const bodyChanged = node.html !== node._origHtml;
      if (!headChanged && !bodyChanged) continue;

      if (headChanged && node._odRange.headIdx >= 0) {
        const hEl = origChildren[node._odRange.headIdx];
        if (hEl && hEl.parentNode === body) {
          const ts = hEl.getElementsByTagNameNS(W_NS, 't');
          if (ts.length) {
            ts[0].textContent = node.title;
            for (let k = 1; k < ts.length; k++) ts[k].textContent = '';
          }
          patchedCount++;
        }
      }

      if (bodyChanged) {
        const tmp = document.createElement('div');
        tmp.innerHTML = node.html || '';
        const newLines = Array.from(tmp.querySelectorAll('p, li, div.box, blockquote'))
          .map(el => el.textContent.trim()).filter(Boolean);
        if (!newLines.length && tmp.textContent.trim()) newLines.push(tmp.textContent.trim());

        const anchor = node._odRange.bodyIdxs.length
          ? origChildren[node._odRange.bodyIdxs[0]]
          : (node._odRange.headIdx >= 0 ? origChildren[node._odRange.headIdx].nextSibling : body.firstChild);

        const frag = doc.createDocumentFragment();
        newLines.forEach(line => frag.appendChild(makeWordParagraph(doc, line, null)));

        if (anchor && anchor.parentNode === body) body.insertBefore(frag, anchor);
        else body.appendChild(frag);

        node._odRange.bodyIdxs.forEach(bi => {
          const oldEl = origChildren[bi];
          if (oldEl && oldEl.parentNode === body && oldEl.localName === 'p') body.removeChild(oldEl);
        });
        patchedCount++;
      }
    }

    if (patchedCount === 0) return { buffer: origBuffer, patchedCount: 0 };
    const newXml = new XMLSerializer().serializeToString(doc);
    zip.file('word/document.xml', newXml);
    const outBuf = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
    return { buffer: outBuf, patchedCount };
  }

  function extractSidecar(bookData) {
    const nodeMeta = {};
    (bookData.nodes || []).forEach(n => {
      if ((n.qs && n.qs.length) || n.mastery || n.lastReviewedAt || n.status) {
        nodeMeta[n.title] = { qs: n.qs || [], mastery: n.mastery || 0, lastReviewedAt: n.lastReviewedAt || 0, status: n.status || '' };
      }
    });
    return {
      bookId: bookData.id,
      createdAt: bookData.createdAt,
      savedAt: Date.now(),
      meta: bookData.meta,
      settings: bookData.settings,
      trash: bookData.trash,
      learn: bookData.learn,
      nodeMeta
    };
  }

  // ---------------- OneDrive File Operations ----------------
  async function listDocxFiles() {
    const r = await graphFetch(`/me/drive/root/search(q='.docx')?$select=id,name,eTag,lastModifiedDateTime,parentReference,size&$top=40`);
    if (!r.ok) throw new Error('خطا در دریافت لیست فایل‌های OneDrive (' + r.status + ')');
    const j = await r.json();
    return (j.value || []).filter(f => /\.docx$/i.test(f.name));
  }

  async function openFromOneDrive(item) {
    uiToast('در حال دانلود فایل ورد از OneDrive…');
    const r = await graphFetch(`/me/drive/items/${item.id}/content`);
    if (!r.ok) throw new Error('دانلود فایل ورد ناموفق بود');
    const docxBuf = await r.arrayBuffer();

    const sideName = item.name.replace(/\.docx$/i, '.dn.json');
    const parentId = item.parentReference?.id || 'root';
    let sidecar = null;
    try {
      const sr = await graphFetch(`/me/drive/items/${parentId}:/${encodeURIComponent(sideName)}:/content`);
      if (sr.ok) sidecar = await sr.json();
    } catch (e) {}

    const book = await parseDocxToBook(docxBuf, item.name, sidecar);
    await dnPutBook({ id: book.id, title: book.meta.title, savedAt: Date.now(), data: book });
    await odSet('activeLink', {
      bookId: book.id,
      itemId: item.id,
      parentId,
      name: item.name,
      sideName,
      eTag: item.eTag,
      docxBuf,
      pendingSync: false,
      lastSyncedAt: Date.now()
    });

    const libBtn = document.querySelector('[data-act="library"]');
    if (libBtn) {
      libBtn.click();
      setTimeout(() => {
        const openBtn = document.querySelector(`[data-open-b="${book.id}"]`);
        if (openBtn) openBtn.click();
      }, 250);
    }
    updateSyncBadge();
    uiToast(`فایل «${item.name}» باز شد و برای مطالعهٔ آفلاین ذخیره گردید ✓`);
  }

  async function syncNow(forceOverwrite = false) {
    const link = await odGet('activeLink');
    if (!link) return uiToast('هنوز فایلی از OneDrive باز نشده است.');
    if (!navigator.onLine) {
      link.pendingSync = true;
      await odSet('activeLink', link);
      updateSyncBadge();
      return uiToast('آفلاین هستید؛ تغییرات روی گوشی محفوظ است و با وصل شدن اینترنت همگام می‌شود.');
    }

    try {
      uiToast('در حال بررسی و همگام‌سازی با OneDrive…');
      const metaRes = await graphFetch(`/me/drive/items/${link.itemId}?$select=eTag,lastModifiedDateTime`);
      if (!metaRes.ok) throw new Error('عدم دسترسی به فایل در OneDrive');
      const meta = await metaRes.json();

      if (!forceOverwrite && link.eTag && meta.eTag && meta.eTag !== link.eTag) {
        const ok = confirm('⚠ هشدار تعارض: این فایل ورد اخیراً در دستگاه دیگری (مثلاً لپ‌تاپ) تغییر کرده است!\n\nآیا می‌خواهید تغییرات فعلی را روی OneDrive بازنویسی کنید؟ (برای انصراف Cancel بزنید)');
        if (!ok) return;
      }

      const rec = await dnGetBook(link.bookId);
      if (!rec || !rec.data) throw new Error('دادهٔ کتاب در حافظه یافت نشد.');

      const { buffer, patchedCount } = await patchDocxInPlace(link.docxBuf, rec.data);
      if (patchedCount > 0) {
        const upDocx = await graphFetch(`/me/drive/items/${link.itemId}/content`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
          body: buffer
        });
        if (!upDocx.ok) throw new Error('خطا در ذخیره فایل ورد روی OneDrive (' + upDocx.status + ')');
        const upJson = await upDocx.json();
        link.eTag = upJson.eTag;
        link.docxBuf = buffer;
        rec.data.nodes.forEach(n => { n._origHtml = n.html; n._origTitle = n.title; });
        await dnPutBook(rec);
      }

      const sidecar = extractSidecar(rec.data);
      await graphFetch(`/me/drive/items/${link.parentId}:/${encodeURIComponent(link.sideName)}:/content`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(sidecar)
      });

      link.pendingSync = false;
      link.lastSyncedAt = Date.now();
      await odSet('activeLink', link);
      updateSyncBadge();
      uiToast(patchedCount > 0 ? 'تغییرات متن روی فایل ورد و داده‌های مطالعه در OneDrive ذخیره شد ✓' : 'داده‌های مطالعه (.dn.json) با OneDrive همگام شد ✓');
    } catch (err) {
      uiToast('خطای همگام‌سازی: ' + (err.message || err));
    }
  }

  // ---------------- UI Bar & Modal ----------------
  function uiToast(msg) {
    const t = document.getElementById('toast');
    if (t) { t.textContent = msg; t.classList.add('on'); clearTimeout(t._t); t._t = setTimeout(() => t.classList.remove('on'), 3200); }
    else console.log('[OneDrive]', msg);
  }

  async function updateSyncBadge() {
    const btn = document.getElementById('odSyncBtn');
    if (!btn) return;
    const link = await odGet('activeLink');
    if (!link) { btn.textContent = '☁ OneDrive'; btn.style.background = '#0284c7'; return; }
    if (!navigator.onLine) { btn.textContent = '☁ آفلاین (ذخیره محلی)'; btn.style.background = '#d97706'; }
    else if (link.pendingSync) { btn.textContent = '☁ همگام‌سازی (در انتظار)'; btn.style.background = '#e11d48'; }
    else { btn.textContent = '☁ همگام ✓'; btn.style.background = '#16a34a'; }
  }

  function openOdModal() {
    const c = cfg();
    const m = document.getElementById('modal');
    if (!m) return;
    m.hidden = false;
    m.innerHTML = `<div class="dlg"><header>☁ اتصال مستقیم به OneDrive (.docx + .dn.json)<button class="x" id="odClose">×</button></header>
      <div class="body">
        <div class="fld"><label>Microsoft Client ID (فقط یک‌بار وارد کنید)</label><input id="odCid" class="ltr" value="${c.clientId || ''}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"></div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px">
          <button class="btn pri" id="odLogin">🔑 ورود به حساب OneDrive</button>
          <button class="btn" id="odList">📂 نمایش فایل‌های ورد (.docx)</button>
          <button class="btn" id="odDoSync">🔄 همگام‌سازی الان</button>
        </div>
        <div id="odFiles" class="note">پس از ورود، روی «نمایش فایل‌های ورد» کلیک کنید تا فایل‌های .docx شما از OneDrive فهرست شوند.</div>
      </div></div>`;
    document.getElementById('odClose').onclick = () => { m.hidden = true; };
    document.getElementById('odCid').onchange = e => saveCfg({ clientId: e.target.value.trim() });
    document.getElementById('odLogin').onclick = () => { saveCfg({ clientId: document.getElementById('odCid').value.trim() }); startLogin(); };
    document.getElementById('odDoSync').onclick = () => { m.hidden = true; syncNow(); };
    document.getElementById('odList').onclick = async () => {
      const box = document.getElementById('odFiles');
      box.innerHTML = '<span class="spin"></span> در حال دریافت لیست فایل‌ها…';
      try {
        const files = await listDocxFiles();
        if (!files.length) { box.textContent = 'فایل .docx در OneDrive یافت نشد.'; return; }
        box.innerHTML = files.map(f => `<div class="lib"><span class="t"><b>${f.name}</b><br><small>${new Date(f.lastModifiedDateTime).toLocaleString('fa-IR')}</small></span><button class="btn sm pri" data-od-open="${f.id}">باز کردن</button></div>`).join('');
        box.onclick = e => {
          const b = e.target.closest('[data-od-open]');
          if (!b) return;
          const item = files.find(x => x.id === b.dataset.odOpen);
          if (item) { m.hidden = true; openFromOneDrive(item); }
        };
      } catch (err) { box.innerHTML = `<span style="color:var(--bad)">${err.message}</span>`; }
    };
  }

  function injectButton() {
    const status = document.getElementById('status');
    if (!status || document.getElementById('odSyncBtn')) return;
    const btn = document.createElement('button');
    btn.id = 'odSyncBtn';
    btn.style.cssText = 'border:0;color:#fff;background:#0284c7;border-radius:6px;padding:2px 10px;font-size:11.5px;cursor:pointer;font-weight:700';
    btn.textContent = '☁ OneDrive';
    btn.onclick = openOdModal;
    status.insertBefore(btn, status.firstChild);
    updateSyncBadge();
  }

  document.addEventListener('input', async e => {
    if (e.target.closest('.content, .ptitle')) {
      const link = await odGet('activeLink');
      if (link && !link.pendingSync) { link.pendingSync = true; await odSet('activeLink', link); updateSyncBadge(); }
    }
  });
  window.addEventListener('online', () => { updateSyncBadge(); syncNow(); });
  window.addEventListener('offline', () => updateSyncBadge());

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }

  window.addEventListener('DOMContentLoaded', () => {
    handleOAuthCallback();
    setTimeout(injectButton, 400);
  });
})();
