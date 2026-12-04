
const state = {
  docs: [],
  activeDocId: null,
  pageIndex: 0,
  zoom: 1.25,
  settings: {},
  isWindows: false,
  cmpLeftPage: 0,
  cmpRightPage: 0,
  cmpSyncing: false,
  auditRows: [],
  editorObjects: [],
  stampArmed: false,
  selectedStampIdx: null,
  clipboardRegion: null,
  unlockedSignedDocs: {},
};

const $ = (id) => document.getElementById(id);
function setStatus(msg) { $('status-text').textContent = '● ' + msg; }

async function api(path, opts = {}) {
  const res = await fetch(path, { headers: { 'Content-Type': 'application/json' }, ...opts });
  const data = await res.json();
  if (!res.ok || data.ok === false) throw new Error(data.error || '請求失敗');
  return data;
}

function pdfDocs() { return state.docs.filter((d) => d.kind === 'pdf'); }
function activeDoc() { return state.docs.find((d) => d.id === state.activeDocId) || null; }

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result || '').split(',')[1] || '');
    r.onerror = reject;
    r.readAsDataURL(file);
  });
}

function switchView(name) {
  document.querySelectorAll('.nav-btn').forEach((b) => b.classList.toggle('active', b.dataset.view === name));
  document.querySelectorAll('.view').forEach((v) => v.classList.toggle('active', v.id === 'view-' + name));
  if (name === 'compare') refreshCompareSelectors();
  if (name === 'organize') refreshOrganizeSelectors();
  if (name === 'editor') loadEditorPage();
  if (name === 'mermaid' && $('mermaid-iframe').src === 'about:blank') loadMermaidIframe();
  if (name === 'settings') { refreshPlugins(); refreshOutlookAddinStatus(); }
}

document.querySelectorAll('.nav-btn').forEach((b) => b.addEventListener('click', () => switchView(b.dataset.view)));

// ---------------- Profiles ----------------
function renderProfileSelect() {
  const sel = $('profile-select');
  sel.innerHTML = '';
  const profiles = state.settings.profiles || { '橫簽': {}, '直簽': {} };
  Object.keys(profiles).forEach((name) => {
    const opt = document.createElement('option');
    opt.value = name; opt.textContent = name;
    sel.appendChild(opt);
  });
  sel.value = state.settings.active_profile || Object.keys(profiles)[0] || '橫簽';
}

$('profile-select').addEventListener('change', async () => {
  state.settings.active_profile = $('profile-select').value;
  await api('/api/settings', { method: 'POST', body: JSON.stringify({ active_profile: state.settings.active_profile }) });
  setStatus(`已切換簽名 Profile：${state.settings.active_profile}`);
});

$('btn-add-profile').onclick = async () => {
  const name = prompt('輸入新 Profile 名稱：');
  if (!name || !name.trim()) return;
  const profiles = { ...(state.settings.profiles || {}) };
  profiles[name.trim()] = { signature_png_b64: '', rotation: 0, width_pct: 22, date_dx: 0, date_dy: 4, date_enabled: true };
  const res = await api('/api/settings', { method: 'POST', body: JSON.stringify({ profiles, active_profile: name.trim() }) });
  state.settings = res.settings;
  renderProfileSelect();
  setStatus(`已新增 Profile：${name.trim()}`);
};

$('btn-del-profile').onclick = async () => {
  const cur = $('profile-select').value;
  if (cur === '橫簽' || cur === '直簽') return alert('內建「橫簽」與「直簽」不可刪除。');
  const profiles = { ...(state.settings.profiles || {}) };
  delete profiles[cur];
  const res = await api('/api/settings', { method: 'POST', body: JSON.stringify({ profiles, active_profile: '橫簽' }) });
  state.settings = res.settings;
  renderProfileSelect();
};

// ---------------- Tabs & Rendering ----------------
function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function syncToolbarForActiveDoc() {
  const cur = activeDoc();
  const tb = $('sign-toolbar');
  const viewBtn = $('btn-view-signoff');
  const panel = $('sign-history-panel');
  if (!tb) return;
  const isSignedMinimal = !!(cur && cur.is_signed && !state.unlockedSignedDocs[cur.id]);
  tb.classList.toggle('signed-minimal', isSignedMinimal);
  if (isSignedMinimal && state.stampArmed) {
    setStampArmed(false);
  }
  if (viewBtn) {
    viewBtn.disabled = !cur;
    const isOpen = !!(panel && !panel.classList.contains('hidden'));
    viewBtn.classList.toggle('active', isOpen);
  }
}

function renderDocTabs() {
  const bars = Array.from(document.querySelectorAll('[data-doc-tabs]'));
  bars.forEach((bar) => { bar.innerHTML = ''; });
  if (!state.docs.length) {
    bars.forEach((bar) => {
      bar.innerHTML = '<span class="muted">尚未開啟文件，請點右上角「開啟文件」或直接拖曳 PDF／Office 至此視窗。</span>';
    });
    $('btn-save-pdf').disabled = true;
    $('btn-ca-seal').disabled = true;
    $('empty-dropzone').classList.remove('hidden');
    $('office-panel').classList.add('hidden');
    $('page-wrapper').classList.add('hidden');
    $('editor-wrapper').classList.add('hidden');
    if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
    $('page-total-lbl').textContent = '/ —';
    syncToolbarForActiveDoc();
    return;
  }
  const cur = activeDoc();
  $('btn-save-pdf').disabled = !cur || cur.kind !== 'pdf';
  $('btn-ca-seal').disabled = !cur || cur.kind !== 'pdf' || !state.isWindows;

  const pdfSvg = '<svg class="ui-ico" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>';
  const offSvg = '<svg class="ui-ico" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M8 7h8M8 12h8M8 17h5"/></svg>';

  state.docs.forEach((doc) => {
    const iconSvg = doc.kind === 'office' ? offSvg : pdfSvg;
    const fullName = String(doc.name ?? '');
    const shortName = Array.from(fullName).slice(0, 10).join('');
    const badgeHtml = doc.is_signed ? `<span class="doc-tab-sig-badge">${escapeHtml(doc.sig_badge || '已簽署')}</span>` : '';
    bars.forEach((bar) => {
      const el = document.createElement('div');
      el.className = 'doc-tab' + (doc.id === state.activeDocId ? ' active' : '');
      el.dataset.docId = doc.id;
      el.innerHTML = `<span class="doc-tab-name" title="${escapeHtml(fullName)}" style="display:inline-flex;align-items:center;gap:5px;">${iconSvg}${escapeHtml(shortName)}</span>${badgeHtml}<span class="close-x" title="關閉">✕</span>`;
      el.addEventListener('click', (e) => {
        if (e.target.classList.contains('close-x')) {
          closeDoc(doc.id);
          return;
        }
        const editorActive = $('view-editor').classList.contains('active');
        state.activeDocId = doc.id;
        state.pageIndex = 0;
        if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
        renderDocTabs();
        if (editorActive && doc.kind === 'pdf') loadEditorPage();
        else {
          if (editorActive) switchView('sign');
          renderPage();
        }
        syncToolbarForActiveDoc();
      });
      bar.appendChild(el);
    });
  });
  syncToolbarForActiveDoc();
}

async function closeDoc(docId) {
  const editorActive = $('view-editor').classList.contains('active');
  await api(`/api/doc/${docId}/close`, { method: 'POST', body: '{}' });
  state.docs = state.docs.filter((d) => d.id !== docId);
  if (state.activeDocId === docId) {
    state.activeDocId = state.docs.length ? state.docs[0].id : null;
    state.pageIndex = 0;
  }
  renderDocTabs();
  const next = activeDoc();
  if (editorActive && next && next.kind === 'pdf') loadEditorPage();
  else {
    if (editorActive && next && next.kind !== 'pdf') switchView('sign');
    renderPage();
  }
}

function renderPage() {
  const doc = activeDoc();
  if (!doc) return;
  $('empty-dropzone').classList.add('hidden');
  if (doc.kind === 'office') {
    $('page-wrapper').classList.add('hidden');
    $('office-panel').classList.remove('hidden');
    $('office-filename').textContent = doc.name;
    $('office-filepath').textContent = doc.path || '';
    $('page-total-lbl').textContent = '/ Office';
    return;
  }
  $('office-panel').classList.add('hidden');
  $('page-wrapper').classList.remove('hidden');
  state.pageIndex = Math.max(0, Math.min(state.pageIndex, doc.page_count - 1));
  $('page-jump-input').value = String(state.pageIndex + 1);
  $('page-total-lbl').textContent = `/ ${doc.page_count}`;
  $('zoom-indicator').textContent = `${Math.round(state.zoom * 100)}%`;
  const img = $('pdf-page-img');
  img.src = `/api/doc/${doc.id}/page/${state.pageIndex}?scale=${state.zoom}&t=${Date.now()}`;
  img.onload = () => renderStamps();
}

function currentStamps() {
  const doc = activeDoc();
  if (!doc || doc.kind !== 'pdf') return [];
  const k = String(state.pageIndex);
  if (!doc.stamps[k]) doc.stamps[k] = [];
  return doc.stamps[k];
}

async function syncStamps() {
  const doc = activeDoc();
  if (!doc || doc.kind !== 'pdf') return;
  await api(`/api/doc/${doc.id}/stamps`, {
    method: 'POST',
    body: JSON.stringify({ page: state.pageIndex, stamps: currentStamps() }),
  });
}

function applyStampVisualContent(box, st, boxW, boxH) {
  // Remove old visual children but keep control handles if present
  box.querySelectorAll('.stamp-visual, .stamp-date-tag').forEach((n) => n.remove());
  const color = st.color || '#B3262D';
  const minSide = Math.max(16, Math.min(boxW, boxH));
  const bw = Math.max(2, Math.round(minSide * 0.045));
  const dateScale = Math.max(0.3, Math.min(3, Number(st.date_size_pct ?? 100) / 100));

  const prof = (state.settings.profiles || {})[st.profile || state.settings.active_profile] || {};
  const imgB64 = st.image_b64 || prof.signature_png_b64 || state.settings.signature_png_b64;

  box.style.color = color;
  box.style.fontWeight = '700';
  box.style.borderRadius = (st.kind === 'round' || st.kind === 'round_date') ? '50%' : (st.kind === 'rect' ? `${Math.max(4, bw * 2)}px` : '0');

  const visual = document.createElement('div');
  visual.className = 'stamp-visual';
  visual.style.cssText = 'width:100%;height:100%;display:flex;flex-direction:column;align-items:center;justify-content:center;pointer-events:none;overflow:hidden;';

  if (st.kind === 'image' && imgB64) {
    const sImg = document.createElement('img');
    sImg.src = imgB64.startsWith('data:') ? imgB64 : `data:image/png;base64,${imgB64}`;
    sImg.style.cssText = 'width:100%;height:100%;object-fit:contain;pointer-events:none;';
    visual.appendChild(sImg);
  } else if (st.kind === 'round' || st.kind === 'round_date') {
    visual.style.border = `${bw}px solid ${color}`;
    visual.style.borderRadius = '50%';
    if (st.kind === 'round_date') {
      const lblSize = Math.max(9, Math.round(boxH * 0.20));
      const dtSize = Math.max(5, Math.round(boxH * 0.16 * dateScale));
      const dtTxt = st.date_text || new Date().toISOString().slice(0, 10).replace(/-/g, '/');
      visual.innerHTML = `<div style="font-size:${lblSize}px;line-height:1.1;">${st.text || '簽署確認'}</div>
        <div style="width:78%;border-top:${Math.max(1, Math.round(bw * 0.6))}px solid ${color};border-bottom:${Math.max(1, Math.round(bw * 0.6))}px solid ${color};font-size:${dtSize}px;text-align:center;margin-top:${Math.max(2, Math.round(boxH * 0.04))}px;padding:1px 0;">${dtTxt}</div>`;
    } else {
      const fs = Math.max(10, Math.round(minSide * 0.28));
      visual.innerHTML = `<span style="font-size:${fs}px;line-height:1.1;">${st.text || '核准'}</span>`;
    }
  } else if (st.kind === 'rect') {
    visual.style.border = `${bw}px solid ${color}`;
    visual.style.borderRadius = `${Math.max(4, bw * 2)}px`;
    const fs = Math.max(10, Math.round(boxH * 0.42));
    visual.innerHTML = `<span style="font-size:${fs}px;line-height:1.1;">${st.text || '核准章'}</span>`;
  } else if (st.kind === 'check' || st.kind === 'cross') {
    const fs = Math.max(14, Math.round(minSide * 0.82));
    visual.innerHTML = `<span style="font-size:${fs}px;line-height:1;">${st.kind === 'check' ? '✓' : '✕'}</span>`;
  } else {
    const fs = Math.max(10, Math.round(boxH * 0.52));
    visual.innerHTML = `<span style="font-size:${fs}px;line-height:1.1;">${st.text || '簽署'}</span>`;
  }
  box.prepend(visual);

  if (st.date_enabled && st.kind !== 'round_date') {
    const dt = document.createElement('div');
    dt.className = 'stamp-date-tag';
    dt.style.color = color;
    dt.style.fontSize = `${Math.max(5, Math.round(boxH * 0.26 * dateScale))}px`;
    dt.style.left = `${st.date_dx || 0}px`;
    dt.style.top = `calc(100% + ${st.date_dy ?? 4}px)`;
    dt.textContent = st.date_text || new Date().toISOString().slice(0, 10).replace(/-/g, '/');
    dt.title = '拖曳可單獨微調日期位置';
    dt.onmousedown = (e) => {
      e.stopPropagation();
      const sx = e.clientX, sy = e.clientY;
      const ox = st.date_dx || 0, oy = st.date_dy ?? 4;
      const onM = (me) => {
        st.date_dx = Math.round(ox + me.clientX - sx);
        st.date_dy = Math.round(oy + me.clientY - sy);
        dt.style.left = `${st.date_dx}px`;
        dt.style.top = `calc(100% + ${st.date_dy}px)`;
      };
      const onU = () => {
        window.removeEventListener('mousemove', onM);
        window.removeEventListener('mouseup', onU);
        const presets = { ...(state.settings.stamp_presets || {}) };
        presets[st.kind] = { ...(presets[st.kind] || {}), date_dx: st.date_dx, date_dy: st.date_dy };
        state.settings.stamp_presets = presets;
        api('/api/settings', { method: 'POST', body: JSON.stringify({ stamp_presets: presets }) }).catch(() => {});
        syncStamps();
      };
      window.addEventListener('mousemove', onM); window.addEventListener('mouseup', onU);
    };
    box.appendChild(dt);
  }
}

function renderStamps() {
  const layer = $('stamp-layer');
  layer.innerHTML = '';
  const img = $('pdf-page-img');
  const pw = img.clientWidth || 1, ph = img.clientHeight || 1;
  const stamps = currentStamps();

  stamps.forEach((st, idx) => {
    const box = document.createElement('div');
    box.className = 'stamp-box' + (state.selectedStampIdx === idx ? ' selected' : '');
    box.dataset.stampIdx = String(idx);
    const boxW = st.w * pw, boxH = st.h * ph;
    box.style.left = `${st.x * pw}px`; box.style.top = `${st.y * ph}px`;
    box.style.width = `${boxW}px`; box.style.height = `${boxH}px`;

    applyStampVisualContent(box, st, boxW, boxH);

    const del = document.createElement('button');
    del.className = 'stamp-del'; del.textContent = '✕';
    del.onclick = (e) => {
      e.stopPropagation();
      stamps.splice(idx, 1);
      state.selectedStampIdx = null;
      renderStamps(); syncStamps();
    };
    box.appendChild(del);

    const rz = document.createElement('div');
    rz.className = 'stamp-resize';
    rz.onmousedown = (e) => {
      e.stopPropagation();
      state.selectedStampIdx = idx;
      const sx = e.clientX, sy = e.clientY, sw = st.w * pw, sh = st.h * ph;
      const aspect = Math.max(0.2, sw / Math.max(1, sh));
      const onM = (me) => {
        const delta = Math.abs(me.clientX - sx) >= Math.abs(me.clientY - sy)
          ? (me.clientX - sx)
          : (me.clientY - sy) * aspect;
        const targetWpx = Math.max(24, Math.min(pw * 0.8, sw + delta));
        const targetHpx = Math.max(18, Math.min(ph * 0.6, targetWpx / aspect));
        st.w = targetWpx / pw;
        st.h = targetHpx / ph;
        const nw = st.w * pw, nh = st.h * ph;
        box.style.width = `${nw}px`;
        box.style.height = `${nh}px`;
        applyStampVisualContent(box, st, nw, nh);
      };
      const onU = () => {
        window.removeEventListener('mousemove', onM);
        window.removeEventListener('mouseup', onU);
        const sizes = { ...(state.settings.stamp_sizes || {}) };
        sizes[st.kind] = { w: Number(st.w.toFixed(4)), h: Number(st.h.toFixed(4)) };
        state.settings.stamp_sizes = sizes;
        api('/api/settings', { method: 'POST', body: JSON.stringify({ stamp_sizes: sizes }) }).catch(() => {});
        renderStamps();
        syncStamps();
        setStatus(`已記憶「${st.kind}」圖章尺寸 (${Math.round(st.w * 100)}% × ${Math.round(st.h * 100)}%)`);
      };
      window.addEventListener('mousemove', onM); window.addEventListener('mouseup', onU);
    };
    box.appendChild(rz);

    box.onmousedown = (e) => {
      if (e.target === del || e.target === rz || e.target.classList.contains('stamp-date-tag')) return;
      state.selectedStampIdx = idx;
      layer.querySelectorAll('.stamp-box.selected').forEach((el) => el.classList.remove('selected'));
      box.classList.add('selected');
      const sx = e.clientX, sy = e.clientY, ox = st.x * pw, oy = st.y * ph;
      const onM = (me) => {
        st.x = Math.max(0, Math.min(1 - st.w, (ox + me.clientX - sx) / pw));
        st.y = Math.max(0, Math.min(1 - st.h, (oy + me.clientY - sy) / ph));
        box.style.left = `${st.x * pw}px`; box.style.top = `${st.y * ph}px`;
      };
      const onU = () => { window.removeEventListener('mousemove', onM); window.removeEventListener('mouseup', onU); syncStamps(); };
      window.addEventListener('mousemove', onM); window.addEventListener('mouseup', onU);
    };
    layer.appendChild(box);
  });
}

// ---------------- Open / Upload / Blank / Office ----------------
async function uploadFile(file) {
  const b64 = await fileToBase64(file);
  const res = await api('/api/doc/upload', { method: 'POST', body: JSON.stringify({ filename: file.name, data_b64: b64 }) });
  state.docs.push(res.doc);
  state.activeDocId = res.doc.id;
  state.pageIndex = 0;
  switchView('sign');
  renderDocTabs();
  renderPage();
  if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
  syncToolbarForActiveDoc();
  setStatus(`已開啟：${res.doc.name}`);
}

$('file-upload-input').addEventListener('change', async (e) => {
  for (const f of e.target.files) { try { await uploadFile(f); } catch (err) { alert(err.message); } }
  e.target.value = '';
});

$('btn-new-blank').onclick = async () => {
  const res = await api('/api/doc/new_blank', { method: 'POST', body: '{}' });
  state.docs.push(res.doc);
  state.activeDocId = res.doc.id;
  state.pageIndex = 0;
  switchView('sign');
  renderDocTabs();
  renderPage();
};

$('canvas-stage').addEventListener('dragover', (e) => e.preventDefault());
$('canvas-stage').addEventListener('drop', async (e) => {
  e.preventDefault();
  for (const f of e.dataTransfer.files) { try { await uploadFile(f); } catch (err) { alert(err.message); } }
});

$('btn-office-open').onclick = async () => {
  const doc = activeDoc();
  if (doc) await api(`/api/doc/${doc.id}/office_open`, { method: 'POST', body: '{}' });
};
$('btn-office-sign').onclick = async () => {
  const doc = activeDoc();
  if (!doc) return;
  try {
    setStatus('正在呼叫原生 Office 數位簽章…');
    const res = await api(`/api/doc/${doc.id}/office_sign`, { method: 'POST', body: '{}' });
    state.docs.push(res.doc);
    state.activeDocId = res.doc.id;
    renderDocTabs();
    renderPage();
    alert('Office 數位簽章完成：\n' + res.result.path);
  } catch (err) { alert('Office 簽章失敗：' + err.message); }
};

// ---------------- Navigation / Zoom / Rotate / Stamps ----------------
$('btn-prev-page').onclick = () => { const d = activeDoc(); if (d && state.pageIndex > 0) { state.pageIndex--; renderPage(); } };
$('btn-next-page').onclick = () => { const d = activeDoc(); if (d && state.pageIndex < d.page_count - 1) { state.pageIndex++; renderPage(); } };
$('page-jump-input').addEventListener('change', () => {
  const d = activeDoc();
  const n = parseInt($('page-jump-input').value, 10) - 1;
  if (d && n >= 0 && n < d.page_count) { state.pageIndex = n; renderPage(); }
});
$('btn-zoom-in').onclick = () => { state.zoom = Math.min(2.5, state.zoom + 0.2); renderPage(); };
$('btn-zoom-out').onclick = () => { state.zoom = Math.max(0.5, state.zoom - 0.2); renderPage(); };
$('btn-zoom-fit').onclick = () => { state.zoom = 1.25; renderPage(); };

async function rotateCurrent(deg) {
  const d = activeDoc();
  if (!d || d.kind !== 'pdf') return;
  const res = await api(`/api/doc/${d.id}/rotate`, { method: 'POST', body: JSON.stringify({ page: state.pageIndex, degrees: deg }) });
  Object.assign(d, res.doc);
  renderPage();
}
$('btn-rot-left').onclick = () => rotateCurrent(-90);
$('btn-rot-right').onclick = () => rotateCurrent(90);

function setStampArmed(armed) {
  state.stampArmed = !!armed;
  $('btn-add-stamp').classList.toggle('active', state.stampArmed);
  $('stamp-layer').style.cursor = state.stampArmed ? 'crosshair' : 'default';
  if (state.stampArmed) {
    setStatus($('stamp-continuous-chk').checked ? '連續放置模式：直接點擊 PDF 頁面即可連續插入（再按一次取消）。' : '點擊放置模式：請在 PDF 頁面上點一下放置。');
  } else {
    setStatus('就緒');
  }
}

function placeStampAt(normX, normY) {
  const d = activeDoc();
  if (!d || d.kind !== 'pdf') return;
  const kind = $('stamp-kind-select').value;
  const profName = $('profile-select').value || '橫簽';
  const prof = (state.settings.profiles || {})[profName] || {};
  if (kind === 'image' && !prof.signature_png_b64 && !state.settings.signature_png_b64) {
    setStampArmed(false);
    return alert('尚未上傳簽名 PNG 圖檔，請先點「上傳簽名 PNG」。');
  }
  const remembered = (state.settings.stamp_sizes || {})[kind];
  const defW = remembered ? remembered.w : ((kind === 'check' || kind === 'cross') ? 0.06 : (kind === 'round' || kind === 'round_date') ? 0.14 : (prof.width_pct || 22) / 100);
  const defH = remembered ? remembered.h : ((kind === 'check' || kind === 'cross') ? 0.05 : (kind === 'round' || kind === 'round_date') ? 0.10 : 0.08);
  const x = Math.max(0, Math.min(1 - defW, normX - defW * 0.5));
  const y = Math.max(0, Math.min(1 - defH, normY - defH * 0.5));
  currentStamps().push({
    kind, profile: profName,
    text: $('stamp-text-input').value.trim(),
    color: $('stamp-color-input').value,
    date_enabled: $('stamp-date-chk').checked,
    date_text: state.settings.date_auto === false && state.settings.date_value ? state.settings.date_value : new Date().toISOString().slice(0, 10).replace(/-/g, '/'),
    date_dx: ((state.settings.stamp_presets || {})[kind] || {}).date_dx ?? prof.date_dx ?? 0,
    date_dy: ((state.settings.stamp_presets || {})[kind] || {}).date_dy ?? prof.date_dy ?? 4,
    date_size_pct: ((state.settings.stamp_presets || {})[kind] || {}).date_size_pct ?? prof.date_size_pct ?? 100,
    x, y, w: defW, h: defH,
  });
  renderStamps();
  syncStamps();
  if (!$('stamp-continuous-chk').checked) setStampArmed(false);
}

function syncToolbarFromStampKind() {
  const kind = $('stamp-kind-select').value;
  const preset = (state.settings.stamp_presets || {})[kind];
  if (!preset) return;
  $('stamp-text-input').value = preset.text ?? '';
  $('stamp-color-input').value = preset.color || '#B3262D';
  $('stamp-date-chk').checked = preset.date_enabled !== false;
}
$('stamp-kind-select').addEventListener('change', syncToolbarFromStampKind);

$('btn-add-stamp').onclick = () => {
  const d = activeDoc();
  if (!d || d.kind !== 'pdf') return alert('請先開啟 PDF 文件。');
  setStampArmed(!state.stampArmed);
};

$('stamp-layer').addEventListener('mousedown', (e) => {
  if (!state.stampArmed || e.target !== $('stamp-layer')) return;
  const rect = $('stamp-layer').getBoundingClientRect();
  const nx = (e.clientX - rect.left) / Math.max(1, rect.width);
  const ny = (e.clientY - rect.top) / Math.max(1, rect.height);
  placeStampAt(nx, ny);
});

$('sig-png-input').addEventListener('change', async (e) => {
  const f = e.target.files[0];
  if (!f) return;
  const b64 = await fileToBase64(f);
  const profName = $('profile-select').value || '橫簽';
  const profiles = { ...(state.settings.profiles || {}) };
  profiles[profName] = { ...(profiles[profName] || {}), signature_png_b64: 'data:image/png;base64,' + b64 };
  const res = await api('/api/settings', { method: 'POST', body: JSON.stringify({ profiles, signature_png_b64: 'data:image/png;base64,' + b64 }) });
  state.settings = res.settings;
  setStatus(`已更新「${profName}」的簽名 PNG 圖檔。`);
  e.target.value = '';
});

// ---------------- Save / Stage Signoff / CA Seal / Verify / OCR / Outlook ----------------
$('btn-save-pdf').onclick = async () => {
  const d = activeDoc(); if (!d) return;
  try {
    await syncStamps();
    const res = await api(`/api/doc/${d.id}/save`, { method: 'POST', body: '{}' });
    d.saved_path = res.path;
    setStatus(`已儲存：${res.path}`);
    alert('PDF 已儲存：\n' + res.path);
  } catch (err) { alert('儲存失敗：' + err.message); }
};

$('btn-stage-signoff').onclick = async () => {
  const d = activeDoc(); if (!d) return;
  const action = prompt('輸入本次階段簽署意圖：', '已審閱並確認簽名');
  if (!action) return;
  try {
    await syncStamps();
    const res = await api(`/api/doc/${d.id}/stage_signoff`, { method: 'POST', body: JSON.stringify({ action }) });
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    renderDocTabs(); renderPage();
    auditCache.delete(res.doc.id);
    if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
    syncToolbarForActiveDoc();
    alert(`階段簽署留證完成（${res.method}）：\n${res.path}`);
  } catch (err) { alert('階段簽署失敗：' + err.message); }
};

$('btn-ca-seal').onclick = async () => {
  const d = activeDoc(); if (!d) return;
  const btn = $('btn-ca-seal');
  btn.disabled = true;
  try {
    setStatus('正在壓平並執行 Windows CA 數位簽章…');
    await syncStamps();
    const res = await api(`/api/doc/${d.id}/seal`, { method: 'POST', body: '{}' });
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    renderDocTabs(); renderPage();
    auditCache.delete(res.doc.id);
    if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
    syncToolbarForActiveDoc();
    setStatus(`CA 數位簽章完成（共 ${res.sig_count || 1} 筆 /Sig）`);
    alert(`Windows CA 數位簽章已完成並驗證（/Sig 筆數：${res.sig_count || 1}）：\n${res.path}`);
  } catch (err) {
    setStatus('CA 數位簽章失敗');
    alert('CA 數位簽章失敗：' + err.message);
  } finally {
    btn.disabled = false;
  }
};

$('btn-close-audit-modal').onclick = () => $('audit-modal').classList.add('hidden');
$('audit-modal').addEventListener('click', (e) => { if (e.target === $('audit-modal')) $('audit-modal').classList.add('hidden'); });

const auditCache = new Map();

function buildTimelineHtml(res, docId) {
  let html = '';
  const isOk = res.overall_ok !== false;
  html += `<div class="sig-summary-box">
    <div style="font-weight:700;margin-bottom:4px;">${res.is_signed ? (isOk ? '✅ ' : '⚠️ ') : 'ℹ️ '}${escapeHtml(res.headline || '')}</div>`;

  if (res.changed_pages && res.changed_pages.length) {
    html += `<div style="margin-top:6px;"><span>簽署變動頁碼（點擊跳轉）：</span><div style="margin-top:4px;">`;
    res.changed_pages.forEach((pno) => {
      html += `<button class="sig-page-chip" data-jump-page="${pno - 1}">第 ${pno} 頁</button>`;
    });
    html += `</div></div>`;
  } else if (res.has_embedded_original) {
    html += `<div class="muted" style="margin-top:4px;">與簽署前原稿比對：頁面無額外視覺變動（隱藏式留證／簽章）。</div>`;
  }

  if (res.has_embedded_original || (res.embedded_branches && res.embedded_branches.length)) {
    html += `<div class="form-row" style="margin-top:8px;flex-wrap:wrap;">`;
    if (res.has_embedded_original) {
      html += `<button class="tool-btn" data-compare-orig="${escapeHtml(docId)}">🔍 開啟簽署前原稿左右比對</button>`;
    }
    html += `</div>`;
  }
  html += `</div>`;

  const timeline = res.timeline || [];
  if (!timeline.length) {
    html += `<div class="muted" style="padding:6px 2px;">此文件尚未包含任何數位簽章 (/Sig)、階段簽署留證或平行會簽紀錄。</div>`;
    return html;
  }

  html += `<div class="sig-timeline">`;
  timeline.forEach((item) => {
    const ok = item.status_ok !== false;
    html += `<div class="sig-step-card ${ok ? '' : 'warn'}">
      <div class="sig-step-top">
        <span class="sig-step-cat">步驟 ${item.step}｜${escapeHtml(item.category)}</span>
        <span class="${ok ? 'audit-badge-ok' : 'audit-badge-warn'}">${escapeHtml(item.method_badge || (ok ? '有效' : '注意'))}</span>
      </div>
      <div class="sig-step-row"><strong>簽署人：</strong>${escapeHtml(item.signer)}</div>
      ${item.signer_detail ? `<div class="sig-step-row muted">${escapeHtml(item.signer_detail)}</div>` : ''}
      <div class="sig-step-row"><strong>簽署時間：</strong>${escapeHtml(item.time || '—')}</div>
      <div class="sig-step-row"><strong>簽署內容／意圖：</strong>${escapeHtml(item.action || '—')}</div>
      ${item.location ? `<div class="sig-step-row"><strong>簽章範圍：</strong>${escapeHtml(item.location)} ${item.page_jump ? `<button class="sig-page-chip" data-jump-page="${item.page_jump - 1}">跳至第 ${item.page_jump} 頁</button>` : ''}</div>` : ''}
      ${item.branch_attachment ? `<div class="sig-step-row" style="margin-top:6px;"><button class="tool-btn" data-open-branch="${escapeHtml(item.branch_attachment)}" data-doc-id="${escapeHtml(docId)}">📄 開啟此會簽分支檢視簽章</button></div>` : ''}
      ${(item.notes && item.notes.length) ? `<div class="sig-step-notes">${item.notes.map((n) => `<div>• ${escapeHtml(n)}</div>`).join('')}</div>` : ''}
    </div>`;
  });
  html += `</div>`;
  return html;
}

function bindHistoryActions(container) {
  if (!container) return;
  container.querySelectorAll('[data-jump-page]').forEach((btn) => {
    btn.onclick = () => {
      const idx = parseInt(btn.dataset.jumpPage, 10);
      const d = activeDoc();
      if (d && d.kind === 'pdf' && idx >= 0 && idx < d.page_count) {
        state.pageIndex = idx;
        switchView('sign');
        renderPage();
        $('audit-modal').classList.add('hidden');
        setStatus(`已跳轉至簽署頁：第 ${idx + 1} 頁`);
      }
    };
  });
  container.querySelectorAll('[data-compare-orig]').forEach((btn) => {
    btn.onclick = () => compareWithEmbeddedOriginal(btn.dataset.compareOrig);
  });
  container.querySelectorAll('[data-open-branch]').forEach((btn) => {
    btn.onclick = async () => {
      try {
        setStatus('正在開啟平行會簽分支…');
        const r = await api(`/api/doc/${btn.dataset.docId}/open_embedded_branch`, {
          method: 'POST',
          body: JSON.stringify({ attachment_name: btn.dataset.openBranch }),
        });
        state.docs.push(r.doc);
        state.activeDocId = r.doc.id;
        state.pageIndex = 0;
        $('audit-modal').classList.add('hidden');
        switchView('sign');
        renderDocTabs();
        renderPage();
        if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
  syncToolbarForActiveDoc();
      } catch (err) { alert('開啟會簽分支失敗：' + err.message); }
    };
  });
}

async function compareWithEmbeddedOriginal(docId) {
  const signedId = docId || state.activeDocId;
  if (!signedId) return;
  try {
    setStatus('正在擷取內嵌簽署前原稿…');
    const r = await api(`/api/doc/${signedId}/open_embedded_original`, { method: 'POST', body: '{}' });
    state.docs.push(r.doc);
    renderDocTabs();
    $('audit-modal').classList.add('hidden');
    switchView('compare');
    $('cmp-left-doc').value = r.doc.id;
    $('cmp-right-doc').value = signedId;
    state.cmpLeftPage = 0;
    state.cmpRightPage = 0;
    renderCompare();
    setStatus('已開啟「簽署前原稿（左）」與「已簽署文件（右）」進行同步比對！');
  } catch (err) { alert('無法開啟原稿：' + err.message); }
}

async function inspectActiveSigningHistory({ force = false, openModal = false } = {}) {
  const d = activeDoc();
  const panel = $('sign-history-panel');
  const panelBody = $('sign-history-body');
  if (!d) {
    if (panel) panel.classList.add('hidden');
    syncToolbarForActiveDoc();
    return null;
  }
  try {
    setStatus('正在讀取簽核內容與歷程…');
    let res = !force ? auditCache.get(d.id) : null;
    if (!res) {
      res = await api(`/api/doc/${d.id}/verify_audit`, { method: 'POST', body: '{}' });
      auditCache.set(d.id, res);
    }
    d.is_signed = !!res.is_signed;
    if (res.timeline && res.timeline.length) {
      d.sig_badge = `已簽署 (${res.timeline.length})`;
      renderDocTabs();
    }

    if (panelBody) {
      panelBody.innerHTML = buildTimelineHtml(res, d.id);
      bindHistoryActions(panelBody);
    }

    if (openModal) {
      const mBody = $('audit-modal-body');
      mBody.innerHTML = `<div class="audit-section"><strong>文件名稱：</strong>${escapeHtml(d.name)}</div>` + buildTimelineHtml(res, d.id);
      bindHistoryActions(mBody);
      $('audit-modal').classList.remove('hidden');
    }
    syncToolbarForActiveDoc();
    setStatus('簽核歷程載入完成');
    return res;
  } catch (err) {
    alert('檢視簽核失敗：' + err.message);
    return null;
  }
}

async function toggleSignoffHistoryPanel(forceOpen = null) {
  const d = activeDoc();
  if (!d) return alert('請先開啟文件。');
  const panel = $('sign-history-panel');
  if (!panel) return;
  const shouldOpen = forceOpen !== null ? forceOpen : panel.classList.contains('hidden');
  panel.classList.toggle('hidden', !shouldOpen);
  syncToolbarForActiveDoc();
  if (shouldOpen) {
    await inspectActiveSigningHistory({ force: false });
  }
}

if ($('btn-view-signoff')) {
  $('btn-view-signoff').onclick = () => toggleSignoffHistoryPanel();
}
if ($('btn-close-history')) {
  $('btn-close-history').onclick = () => {
    $('sign-history-panel').classList.add('hidden');
    syncToolbarForActiveDoc();
  };
}
if ($('btn-refresh-history')) {
  $('btn-refresh-history').onclick = () => inspectActiveSigningHistory({ force: true });
}

$('btn-run-ocr').onclick = async () => {
  const d = activeDoc(); if (!d || d.kind !== 'pdf') return alert('請先開啟 PDF。');
  let engine = 'local';
  if (state.settings.ai_url && state.settings.ai_url.trim()) {
    const c = prompt('已設定外部 API，請選擇 OCR 方式：\n1 = 本機 Tesseract\n2 = AI PC MinerU\n3 = AI PC PaddleOCR', '1');
    if (!c) return;
    engine = c === '2' ? 'mineru' : c === '3' ? 'paddle' : 'local';
  }
  try {
    setStatus(`正在執行 OCR（${engine}）…`);
    const res = await api(`/api/doc/${d.id}/ocr`, { method: 'POST', body: JSON.stringify({ engine }) });
    if (!res.doc) {
      setStatus(res.message || '未辨識到可新增的文字');
      alert(res.message || '未辨識到可新增的文字（此 PDF 可能原本就已有文字層）。');
      return;
    }
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    renderDocTabs(); renderPage();
    setStatus(`OCR 完成（辨識 ${res.pages_recognized} 頁）`);
  } catch (err) { alert('OCR 失敗：' + err.message); }
};

$('btn-outlook-import').onclick = async () => {
  try {
    const res = await api('/api/outlook/import', { method: 'POST', body: '{}' });
    res.docs.forEach((d) => state.docs.push(d));
    state.activeDocId = res.docs[0].id; state.pageIndex = 0;
    renderDocTabs(); renderPage(); if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden'); syncToolbarForActiveDoc();
    setStatus(`已從 Outlook 匯入 ${res.docs.length} 份文件`);
  } catch (err) { alert('Outlook 匯入失敗：' + err.message); }
};

$('btn-outlook-reply').onclick = async () => {
  const mode = prompt('輸入回覆選項：\n1 = 回覆附檔（目前文件）\n2 = 全部回覆附檔\n3 = 取消簽署／退回原件', '1');
  if (!mode) return;
  try {
    await api('/api/outlook/reply', {
      method: 'POST',
      body: JSON.stringify({
        doc_ids: state.activeDocId ? [state.activeDocId] : [],
        reply_all: mode === '2',
        unsigned_original: mode === '3',
      }),
    });
    setStatus('已開啟 Outlook 回覆草稿（不會自動寄出）。');
  } catch (err) { alert('建立回覆草稿失敗：' + err.message); }
};

$('btn-ca-check').onclick = async () => {
  setStatus('正在檢查 Windows 個人簽章憑證…');
  try {
    const res = await api('/api/ca/status');
    const st = res.eligibility && res.eligibility.status;
    if (st === 'ready') {
      setStatus('已找到可用的個人簽章憑證');
      alert('已找到可用的個人簽章憑證：\n' + (res.summary || res.eligibility.message || ''));
    } else {
      setStatus('目前沒有可用的個人簽章憑證');
      alert('目前沒有可用的個人簽章憑證：\n' + (res.summary || (res.eligibility && res.eligibility.message) || ''));
    }
  } catch (err) {
    setStatus('簽章憑證檢查失敗');
    alert('簽章憑證檢查失敗：' + err.message);
  }
};

$('btn-ca-enroll').onclick = async () => {
  setStatus('正在確認是否需要申請簽章憑證…');
  try {
    const before = await api('/api/ca/status');
    if (before.eligibility && before.eligibility.status === 'ready') {
      setStatus('已有可用的個人簽章憑證，無須重複申請');
      alert('這台電腦已經有可用的個人簽章憑證，無須重複申請：\n' + (before.summary || before.eligibility.message || ''));
      return;
    }
    if (!confirm('目前沒有可用的個人簽章憑證。\n\n是否向公司 AD CS 申請？申請會使用目前登入的 Windows 帳號。')) {
      setStatus('已取消簽章憑證申請');
      return;
    }
    setStatus('正在向公司 AD CS 申請簽章憑證…');
    const response = await api('/api/ca/enroll', { method: 'POST', body: '{}' });
    const result = response.result || {};
    const after = await api('/api/ca/status');
    const ready = after.eligibility && after.eligibility.status === 'ready';
    setStatus(ready ? '簽章憑證已申請並安裝完成' : '簽章憑證申請尚未就緒');
    alert((ready ? '簽章憑證已可使用。' : '簽章憑證目前尚未就緒。')
      + '\n\n申請結果：' + (result.message || '未提供結果')
      + '\n\n重新檢查：' + (after.summary || (after.eligibility && after.eligibility.message) || ''));
  } catch (err) {
    setStatus('簽章憑證申請失敗');
    alert('簽章憑證申請失敗：' + err.message);
  }
};

// ---------------- 2. Side-by-Side Split Compare (Sync Scroll) ----------------
function refreshCompareSelectors() {
  const docs = pdfDocs();
  [$('cmp-left-doc'), $('cmp-right-doc')].forEach((sel, i) => {
    const prev = sel.value;
    sel.innerHTML = '';
    docs.forEach((d) => { const o = document.createElement('option'); o.value = d.id; o.textContent = d.name; sel.appendChild(o); });
    if (docs.some((d) => d.id === prev)) sel.value = prev;
    else if (docs[i]) sel.value = docs[i].id;
    else if (docs[0]) sel.value = docs[0].id;
  });
  renderCompare();
}

function renderCompare() {
  const lDoc = state.docs.find((d) => d.id === $('cmp-left-doc').value);
  const rDoc = state.docs.find((d) => d.id === $('cmp-right-doc').value);
  if (lDoc) {
    state.cmpLeftPage = Math.max(0, Math.min(state.cmpLeftPage, lDoc.page_count - 1));
    $('cmp-left-img').src = `/api/doc/${lDoc.id}/page/${state.cmpLeftPage}?scale=1.2&t=${Date.now()}`;
    $('cmp-left-page').textContent = `第 ${state.cmpLeftPage + 1} / ${lDoc.page_count} 頁`;
  }
  if (rDoc) {
    state.cmpRightPage = Math.max(0, Math.min(state.cmpRightPage, rDoc.page_count - 1));
    $('cmp-right-img').src = `/api/doc/${rDoc.id}/page/${state.cmpRightPage}?scale=1.2&t=${Date.now()}`;
    $('cmp-right-page').textContent = `第 ${state.cmpRightPage + 1} / ${rDoc.page_count} 頁`;
  }
}

function bindSyncScroll(src, dst) {
  src.addEventListener('scroll', () => {
    if (!$('cmp-sync-chk').checked || state.cmpSyncing) return;
    state.cmpSyncing = true;
    dst.scrollTop = src.scrollTop;
    dst.scrollLeft = src.scrollLeft;
    requestAnimationFrame(() => { state.cmpSyncing = false; });
  });
}
bindSyncScroll($('cmp-left-pane'), $('cmp-right-pane'));
bindSyncScroll($('cmp-right-pane'), $('cmp-left-pane'));
$('cmp-left-doc').onchange = renderCompare;
$('cmp-right-doc').onchange = renderCompare;
$('cmp-refresh-btn').onclick = renderCompare;
$('cmp-prev-btn').onclick = () => { state.cmpLeftPage--; if ($('cmp-sync-chk').checked) state.cmpRightPage--; renderCompare(); };
$('cmp-next-btn').onclick = () => { state.cmpLeftPage++; if ($('cmp-sync-chk').checked) state.cmpRightPage++; renderCompare(); };

// ---------------- 3. Drag-and-Drop Page Organizer & Batch Tools ----------------
let dragPayload = null;

function refreshOrganizeSelectors() {
  const docs = pdfDocs();
  [$('org-left-doc'), $('org-right-doc')].forEach((sel, i) => {
    const prev = sel.value;
    sel.innerHTML = '';
    docs.forEach((d) => { const o = document.createElement('option'); o.value = d.id; o.textContent = d.name; sel.appendChild(o); });
    if (docs.some((d) => d.id === prev)) sel.value = prev;
    else if (docs[i]) sel.value = docs[i].id;
    else if (docs[0]) sel.value = docs[0].id;
  });
  renderOrganizeLists();
}

function renderOrganizeLists() {
  [['left', $('org-left-doc').value, $('org-left-list')], ['right', $('org-right-doc').value, $('org-right-list')]].forEach(([side, docId, container]) => {
    container.innerHTML = '';
    const doc = state.docs.find((d) => d.id === docId);
    if (!doc) { container.innerHTML = '<div class="muted">請先開啟 PDF 文件</div>'; return; }
    for (let i = 0; i < doc.page_count; i++) {
      const card = document.createElement('div');
      card.className = 'page-card';
      card.draggable = true;
      card.innerHTML = `<span>☰ 第 ${i + 1} 頁</span><button class="tool-btn" data-del="${i}">刪除</button>`;
      card.addEventListener('dragstart', () => { dragPayload = { docId, pageIdx: i, side }; });
      card.addEventListener('dragover', (e) => { e.preventDefault(); card.classList.add('drag-over'); });
      card.addEventListener('dragleave', () => card.classList.remove('drag-over'));
      card.addEventListener('drop', async (e) => {
        e.preventDefault(); card.classList.remove('drag-over');
        if (!dragPayload) return;
        try {
          if (dragPayload.docId === docId) {
            const res = await api(`/api/doc/${docId}/move_page`, { method: 'POST', body: JSON.stringify({ from_idx: dragPayload.pageIdx, to_idx: i }) });
            Object.assign(doc, res.doc);
            setStatus(`已調整頁序：第 ${dragPayload.pageIdx + 1} 頁 → 第 ${i + 1} 頁`);
          } else {
            const cut = document.querySelector('input[name="org-mode"]:checked').value === 'cut';
            const res = await api('/api/doc/transfer_page', { method: 'POST', body: JSON.stringify({ src_id: dragPayload.docId, dst_id: docId, src_page: dragPayload.pageIdx, dst_index: i, cut }) });
            Object.assign(state.docs.find((d) => d.id === dragPayload.docId), res.src_doc);
            Object.assign(doc, res.dst_doc);
            setStatus(cut ? '已剪下移動頁面至目標 PDF' : '已複製頁面至目標 PDF');
          }
          renderOrganizeLists(); renderPage();
        } catch (err) { alert(err.message); }
        dragPayload = null;
      });
      card.querySelector('[data-del]').onclick = async () => {
        if (!confirm(`確定刪除第 ${i + 1} 頁？`)) return;
        try {
          const res = await api(`/api/doc/${docId}/delete_page`, { method: 'POST', body: JSON.stringify({ page: i }) });
          Object.assign(doc, res.doc);
          renderOrganizeLists(); renderPage();
        } catch (err) { alert(err.message); }
      };
      container.appendChild(card);
    }
  });
}
$('org-left-doc').onchange = renderOrganizeLists;
$('org-right-doc').onchange = renderOrganizeLists;

$('org-insert-blank').onclick = async () => {
  const id = $('org-left-doc').value; if (!id) return;
  const res = await api(`/api/doc/${id}/insert_blank`, { method: 'POST', body: JSON.stringify({ index: 0 }) });
  Object.assign(state.docs.find((d) => d.id === id), res.doc);
  renderOrganizeLists(); renderPage();
};
$('org-merge-input').addEventListener('change', async (e) => {
  const f = e.target.files[0], id = $('org-left-doc').value;
  if (!f || !id) return;
  try {
    const res = await api(`/api/doc/${id}/merge`, { method: 'POST', body: JSON.stringify({ data_b64: await fileToBase64(f) }) });
    Object.assign(state.docs.find((d) => d.id === id), res.doc);
    renderOrganizeLists(); renderPage();
    setStatus(`已合併 ${f.name}`);
  } catch (err) { alert(err.message); }
  e.target.value = '';
});
$('org-extract-btn').onclick = async () => {
  const id = $('org-left-doc').value; if (!id) return;
  const rng = prompt('輸入要擷取的頁碼範圍（例如 1-2）：', '1-1');
  if (!rng) return;
  const [s, e] = rng.split('-').map((x) => parseInt(x.trim(), 10) - 1);
  try {
    const res = await api(`/api/doc/${id}/extract`, { method: 'POST', body: JSON.stringify({ start: s, end: isNaN(e) ? s : e }) });
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    renderDocTabs(); refreshOrganizeSelectors();
    alert(`已擷取新分頁：${res.doc.name}`);
  } catch (err) { alert(err.message); }
};
$('org-export-png').onclick = async () => {
  const id = $('org-left-doc').value; if (!id) return;
  const res = await api(`/api/doc/${id}/export_pngs`, { method: 'POST', body: JSON.stringify({ dpi: 150 }) });
  alert(`已匯出 ${res.count} 張 PNG 至：\n${res.folder}`);
};
$('org-optimize-btn').onclick = async () => {
  const id = $('org-left-doc').value; if (!id) return;
  const res = await api(`/api/doc/${id}/optimize`, { method: 'POST', body: '{}' });
  alert('最佳化壓縮完成：\n' + res.path);
};
$('org-encrypt-btn').onclick = async () => {
  const id = $('org-left-doc').value; if (!id) return;
  const u = prompt('輸入 PDF 開啟密碼：'); if (!u) return;
  const o = prompt('輸入擁有者密碼：', u); if (!o) return;
  const res = await api(`/api/doc/${id}/encrypt`, { method: 'POST', body: JSON.stringify({ user_pw: u, owner_pw: o }) });
  alert('AES-256 加密完成：\n' + res.path);
};

// ---------------- 4. PDF Editor (Adobe / Word WYSIWYG + Marquee Multi-Select + Batch Delete) ----------------
const edState = {
  mode: 'select',
  selectedObjs: [],
  bold: false,
  italic: false,
  inlineEl: null,
  loadToken: 0,
};

function setEditorMode(mode) {
  edState.mode = mode;
  document.querySelectorAll('.ed-mode-btn').forEach((b) => b.classList.toggle('active', b.dataset.edMode === mode));
  const overlay = $('editor-overlay');
  if (overlay) {
    overlay.style.cursor = mode === 'select' ? 'default' : mode === 'text' ? 'text' : 'crosshair';
  }
  if (mode === 'highlight') $('ed-color').value = '#FFDF55';
  else if (mode === 'rect' || mode === 'circle' || mode === 'arrow') $('ed-color').value = '#245E9F';
  else if (mode === 'text') $('ed-color').value = '#172B46';
  setStatus(`PDF 編輯模式：${{select:'選取（可拖曳框選多筆／按 Delete 批次刪除）／雙擊原地改字',text:'點擊頁面直接打字',highlight:'拖曳畫螢光筆',rect:'拖曳畫框線',circle:'拖曳畫圓形',arrow:'拖曳畫箭頭',note:'點擊放置便利貼',crop_copy:'拖曳框選區域複製'}[mode] || mode}`);
}

document.querySelectorAll('.ed-mode-btn').forEach((b) => b.addEventListener('click', () => setEditorMode(b.dataset.edMode)));
$('ed-bold-btn').onclick = () => { edState.bold = !edState.bold; $('ed-bold-btn').classList.toggle('active', edState.bold); };
$('ed-italic-btn').onclick = () => { edState.italic = !edState.italic; $('ed-italic-btn').classList.toggle('active', edState.italic); };

function clearInlineEditor() {
  if (edState.inlineEl) { edState.inlineEl.remove(); edState.inlineEl = null; }
}

function syncEditorSelectionUI() {
  const overlay = $('editor-overlay');
  if (!overlay) return;
  const set = new Set(edState.selectedObjs);
  overlay.querySelectorAll('.ed-obj-box').forEach((el) => {
    const idx = parseInt(el.dataset.objIdx, 10);
    el.classList.toggle('selected', set.has(state.editorObjects[idx]));
  });
  if (edState.selectedObjs.length > 0) {
    setStatus(`已選取 ${edState.selectedObjs.length} 個物件（按 Delete 可批次刪除，Ctrl+A 全選，Esc 取消）`);
  }
}

async function loadEditorPage() {
  const loadToken = ++edState.loadToken;
  clearInlineEditor();
  edState.selectedObjs = [];
  const d = activeDoc();
  if (!d || d.kind !== 'pdf') { $('editor-wrapper').classList.add('hidden'); return; }
  $('editor-wrapper').classList.remove('hidden');
  const img = $('editor-page-img');
  img.src = `/api/doc/${d.id}/page/${state.pageIndex}?scale=${state.zoom}&t=${Date.now()}`;
  img.onload = async () => {
    if (loadToken !== edState.loadToken || activeDoc()?.id !== d.id) return;
    try {
      const res = await api(`/api/doc/${d.id}/editor/objects`, { method: 'POST', body: JSON.stringify({ page: state.pageIndex }) });
      if (loadToken !== edState.loadToken || activeDoc()?.id !== d.id) return;
      state.editorObjects = res.objects || [];
      renderEditorOverlay(d);
    } catch (err) { setStatus('載入編輯物件失敗：' + err.message); }
  };
}

function editorScales(doc) {
  const pInfo = doc.pages[state.pageIndex];
  const img = $('editor-page-img');
  return {
    sx: (img.clientWidth || 1) / (pInfo.width || 595),
    sy: (img.clientHeight || 1) / (pInfo.height || 842),
    pw: pInfo.width || 595,
    ph: pInfo.height || 842,
  };
}

function openInlineEditForSpan(doc, sp) {
  clearInlineEditor();
  const { sx, sy } = editorScales(doc);
  const [x0, y0, x1, y1] = sp.rect;
  const inp = document.createElement('input');
  inp.type = 'text';
  inp.className = 'ed-inline-input';
  inp.value = sp.text || '';
  inp.style.left = `${x0 * sx - 2}px`;
  inp.style.top = `${y0 * sy - 2}px`;
  inp.style.width = `${Math.max(120, (x1 - x0) * sx + 40)}px`;
  inp.style.height = `${Math.max(24, (y1 - y0) * sy + 6)}px`;
  inp.style.fontSize = `${Math.max(11, Math.round((sp.fontsize || 12) * sy))}px`;
  inp.style.fontWeight = edState.bold ? 'bold' : 'normal';
  inp.style.fontStyle = edState.italic ? 'italic' : 'normal';
  inp.style.color = $('ed-color').value;

  let committed = false;
  const commit = async () => {
    if (committed) return;
    committed = true;
    const val = inp.value;
    clearInlineEditor();
    if (val === sp.text || !val.trim()) return;
    try {
      setStatus('正在即時更新 PDF 原文…');
      const res = await api(`/api/doc/${doc.id}/editor/replace_text`, {
        method: 'POST',
        body: JSON.stringify({
          page: state.pageIndex, span: sp, new_text: val,
          fontsize: parseFloat($('ed-fontsize').value) || sp.fontsize,
          color: $('ed-color').value, bold: edState.bold, italic: edState.italic,
        }),
      });
      Object.assign(doc, res.doc);
      await loadEditorPage();
      setStatus('已即時更新文字。');
    } catch (err) { alert('修改失敗：' + err.message); }
  };

  inp.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); commit(); }
    if (e.key === 'Escape') { committed = true; clearInlineEditor(); }
  });
  inp.addEventListener('blur', commit);
  $('editor-overlay').appendChild(inp);
  edState.inlineEl = inp;
  inp.focus();
  inp.select();
}

function openInlineNewText(doc, px, py) {
  clearInlineEditor();
  const { sx, sy } = editorScales(doc);
  const ta = document.createElement('textarea');
  ta.className = 'ed-inline-input';
  ta.placeholder = '直接輸入文字… (點空白處完成，Esc 取消)';
  ta.style.left = `${px}px`;
  ta.style.top = `${py}px`;
  ta.style.width = '220px';
  ta.style.height = '44px';
  ta.style.fontSize = `${Math.max(11, Math.round((parseFloat($('ed-fontsize').value) || 13) * sy))}px`;
  ta.style.color = $('ed-color').value;
  ta.style.fontWeight = edState.bold ? 'bold' : 'normal';
  ta.style.fontStyle = edState.italic ? 'italic' : 'normal';

  let committed = false;
  const commit = async () => {
    if (committed) return;
    committed = true;
    const val = ta.value.trim();
    clearInlineEditor();
    if (!val) return;
    try {
      const res = await api(`/api/doc/${doc.id}/editor/add_text`, {
        method: 'POST',
        body: JSON.stringify({
          page: state.pageIndex, x: px / sx, y: py / sy, text: val,
          fontsize: parseFloat($('ed-fontsize').value) || 13,
          color: $('ed-color').value, bold: edState.bold, italic: edState.italic,
        }),
      });
      Object.assign(doc, res.doc);
      setEditorMode('select');
      await loadEditorPage();
      setStatus('已新增文字至 PDF。');
    } catch (err) { alert('新增失敗：' + err.message); }
  };
  ta.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') { committed = true; clearInlineEditor(); }
    if (e.key === 'Enter' && (e.ctrlKey || !e.shiftKey)) { e.preventDefault(); commit(); }
  });
  ta.addEventListener('blur', commit);
  $('editor-overlay').appendChild(ta);
  edState.inlineEl = ta;
  ta.focus();
}

function renderEditorOverlay(doc) {
  const overlay = $('editor-overlay');
  overlay.innerHTML = '';
  const { sx, sy } = editorScales(doc);

  state.editorObjects.forEach((obj, objIdx) => {
    if (!obj.rect || obj.rect.length !== 4) return;
    const [x0, y0, x1, y1] = obj.rect;
    const box = document.createElement('div');
    box.className = 'ed-obj-box';
    box.dataset.objIdx = String(objIdx);
    box.style.left = `${x0 * sx}px`;
    box.style.top = `${y0 * sy}px`;
    box.style.width = `${Math.max(10, (x1 - x0) * sx)}px`;
    box.style.height = `${Math.max(10, (y1 - y0) * sy)}px`;
    box.title = obj.kind === 'text' ? `點選／Ctrl多選／雙擊改字：${obj.text}` : `點選／拖曳移動 (${obj.kind})`;

    box.addEventListener('mousedown', (e) => {
      if (edState.mode !== 'select') return;
      e.stopPropagation();
      if (e.ctrlKey || e.shiftKey) {
        const i = edState.selectedObjs.indexOf(obj);
        if (i >= 0) edState.selectedObjs.splice(i, 1);
        else edState.selectedObjs.push(obj);
      } else if (!edState.selectedObjs.includes(obj)) {
        edState.selectedObjs = [obj];
      }
      if (obj.fontsize) $('ed-fontsize').value = String(Math.round(obj.fontsize));
      syncEditorSelectionUI();

      const startX = e.clientX, startY = e.clientY;
      const origLeft = x0 * sx, origTop = y0 * sy;
      let moved = false;
      const onM = (me) => {
        const ddx = me.clientX - startX, ddy = me.clientY - startY;
        if (Math.abs(ddx) > 3 || Math.abs(ddy) > 3) moved = true;
        if (moved) {
          box.style.left = `${origLeft + ddx}px`;
          box.style.top = `${origTop + ddy}px`;
        }
      };
      const onU = async (ue) => {
        window.removeEventListener('mousemove', onM);
        window.removeEventListener('mouseup', onU);
        if (!moved) return;
        const dxPt = (ue.clientX - startX) / sx;
        const dyPt = (ue.clientY - startY) / sy;
        try {
          const res = await api(`/api/doc/${doc.id}/editor/transform`, {
            method: 'POST',
            body: JSON.stringify({ page: state.pageIndex, selections: edState.selectedObjs, dx: dxPt, dy: dyPt, scale: 1.0 }),
          });
          Object.assign(doc, res.doc);
          await loadEditorPage();
          setStatus('已移動選取物件。');
        } catch (err) { alert('移動失敗：' + err.message); loadEditorPage(); }
      };
      window.addEventListener('mousemove', onM);
      window.addEventListener('mouseup', onU);
    });

    box.addEventListener('dblclick', (e) => {
      if (edState.mode !== 'select' || obj.kind !== 'text') return;
      e.stopPropagation();
      openInlineEditForSpan(doc, obj);
    });

    overlay.appendChild(box);
  });
}

// Canvas click / marquee-select / drag-to-draw
$('editor-overlay').addEventListener('mousedown', (e) => {
  const doc = activeDoc();
  if (!doc || doc.kind !== 'pdf') return;
  if (e.target !== $('editor-overlay')) return;
  const rect = $('editor-overlay').getBoundingClientRect();
  const x = e.clientX - rect.left, y = e.clientY - rect.top;

  // Marquee multi-select in select mode!
  if (edState.mode === 'select') {
    const preview = $('ed-draw-preview');
    preview.classList.remove('hidden');
    preview.style.left = `${x}px`; preview.style.top = `${y}px`;
    preview.style.width = '2px'; preview.style.height = '2px';
    preview.style.borderColor = '#245e9f';
    preview.style.background = 'rgba(36,94,159,0.14)';
    preview.style.borderRadius = '0';

    const onM = (me) => {
      const cx = me.clientX - rect.left, cy = me.clientY - rect.top;
      preview.style.left = `${Math.min(x, cx)}px`;
      preview.style.top = `${Math.min(y, cy)}px`;
      preview.style.width = `${Math.abs(cx - x)}px`;
      preview.style.height = `${Math.abs(cy - y)}px`;
    };
    const onU = (ue) => {
      window.removeEventListener('mousemove', onM);
      window.removeEventListener('mouseup', onU);
      preview.classList.add('hidden');
      const cx = ue.clientX - rect.left, cy = ue.clientY - rect.top;
      if (Math.abs(cx - x) < 5 && Math.abs(cy - y) < 5) {
        edState.selectedObjs = [];
        syncEditorSelectionUI();
        return;
      }
      const { sx, sy } = editorScales(doc);
      const mx0 = Math.min(x, cx) / sx, my0 = Math.min(y, cy) / sy;
      const mx1 = Math.max(x, cx) / sx, my1 = Math.max(y, cy) / sy;
      edState.selectedObjs = state.editorObjects.filter((obj) => {
        if (!obj.rect || obj.rect.length !== 4) return false;
        const [ox0, oy0, ox1, oy1] = obj.rect;
        return !(ox1 < mx0 || ox0 > mx1 || oy1 < my0 || oy0 > my1);
      });
      syncEditorSelectionUI();
    };
    window.addEventListener('mousemove', onM);
    window.addEventListener('mouseup', onU);
    return;
  }

  if (edState.mode === 'text') { openInlineNewText(doc, x, y); return; }
  if (edState.mode === 'note') {
    const { sx, sy } = editorScales(doc);
    const ta = document.createElement('textarea');
    ta.className = 'ed-inline-input';
    ta.placeholder = '輸入便利貼註解… (點空白處儲存)';
    ta.style.left = `${x}px`; ta.style.top = `${y}px`; ta.style.width = '200px'; ta.style.height = '64px';
    let done = false;
    const saveNote = async () => {
      if (done) return; done = true;
      const txt = ta.value.trim(); ta.remove();
      if (!txt) return;
      const r = await api(`/api/doc/${doc.id}/editor/annotate`, {
        method: 'POST',
        body: JSON.stringify({ page: state.pageIndex, kind: 'note', rect: [x / sx, y / sy, x / sx + 20, y / sy + 20], text: txt }),
      });
      Object.assign(doc, r.doc); setEditorMode('select'); loadEditorPage();
    };
    ta.addEventListener('blur', saveNote);
    $('editor-overlay').appendChild(ta);
    ta.focus();
    return;
  }

  const preview = $('ed-draw-preview');
  preview.classList.remove('hidden');
  preview.style.left = `${x}px`; preview.style.top = `${y}px`;
  preview.style.width = '2px'; preview.style.height = '2px';
  preview.style.borderColor = $('ed-color').value;
  preview.style.background = edState.mode === 'highlight' ? 'rgba(255,223,85,0.45)' : 'rgba(36,94,159,0.12)';
  preview.style.borderRadius = edState.mode === 'circle' ? '50%' : '0';

  const onM = (me) => {
    const cx = me.clientX - rect.left, cy = me.clientY - rect.top;
    preview.style.left = `${Math.min(x, cx)}px`;
    preview.style.top = `${Math.min(y, cy)}px`;
    preview.style.width = `${Math.abs(cx - x)}px`;
    preview.style.height = `${Math.abs(cy - y)}px`;
  };
  const onU = async (ue) => {
    window.removeEventListener('mousemove', onM);
    window.removeEventListener('mouseup', onU);
    preview.classList.add('hidden');
    const cx = ue.clientX - rect.left, cy = ue.clientY - rect.top;
    if (Math.abs(cx - x) < 6 && Math.abs(cy - y) < 6) return;
    const { sx, sy } = editorScales(doc);
    const pdfRect = [Math.min(x, cx) / sx, Math.min(y, cy) / sy, Math.max(x, cx) / sx, Math.max(y, cy) / sy];
    if (edState.mode === 'crop_copy') {
      try {
        setStatus('正在擷取框選範圍…');
        const r = await api(`/api/doc/${doc.id}/editor/crop_region`, {
          method: 'POST',
          body: JSON.stringify({ page: state.pageIndex, rect: pdfRect, dpi: 220 }),
        });
        state.clipboardRegion = { data_b64: r.data_b64, width_pt: r.width_pt, height_pt: r.height_pt };
        $('ed-paste-region-btn').disabled = false;
        setEditorMode('select');
        setStatus('已複製框選範圍！可切換到其他頁或「空白 PDF」按「貼上選取範圍」或 Ctrl+V。');
      } catch (err) { alert('框選複製失敗：' + err.message); }
      return;
    }
    try {
      const r = await api(`/api/doc/${doc.id}/editor/annotate`, {
        method: 'POST',
        body: JSON.stringify({ page: state.pageIndex, kind: edState.mode, rect: pdfRect, color: $('ed-color').value }),
      });
      Object.assign(doc, r.doc);
      setEditorMode('select');
      await loadEditorPage();
      setStatus('已繪製標記。');
    } catch (err) { alert('繪製失敗：' + err.message); }
  };
  window.addEventListener('mousemove', onM);
  window.addEventListener('mouseup', onU);
});

$('ed-img-input').addEventListener('change', async (e) => {
  const f = e.target.files[0], d = activeDoc();
  if (!f || !d) return;
  try {
    const r = await api(`/api/doc/${d.id}/editor/insert_image`, {
      method: 'POST',
      body: JSON.stringify({ page: state.pageIndex, x: 80, y: 80, width: 180, data_b64: await fileToBase64(f) }),
    });
    Object.assign(d, r.doc);
    await loadEditorPage();
    setStatus('已插入圖片，可在畫面上拖曳移動。');
  } catch (err) { alert('插圖失敗：' + err.message); }
  e.target.value = '';
});

$('ed-apply-fmt-btn').onclick = async () => {
  const d = activeDoc();
  const textObjs = edState.selectedObjs.filter((o) => o.kind === 'text');
  if (!d || !textObjs.length) return alert('請先點選或框選文字。');
  try {
    const r = await api(`/api/doc/${d.id}/editor/reformat`, {
      method: 'POST',
      body: JSON.stringify({
        page: state.pageIndex, spans: textObjs,
        color: $('ed-color').value, bold: edState.bold, italic: edState.italic,
        fontsize: parseFloat($('ed-fontsize').value) || textObjs[0].fontsize,
      }),
    });
    Object.assign(d, r.doc);
    await loadEditorPage();
    setStatus(`已套用文字格式至 ${textObjs.length} 段文字。`);
  } catch (err) { alert('套用格式失敗：' + err.message); }
};

async function deleteSelectedEditorObj() {
  const d = activeDoc();
  if (!d || !edState.selectedObjs.length) return;
  try {
    const count = edState.selectedObjs.length;
    const r = await api(`/api/doc/${d.id}/editor/delete`, {
      method: 'POST',
      body: JSON.stringify({ page: state.pageIndex, selections: edState.selectedObjs }),
    });
    Object.assign(d, r.doc);
    edState.selectedObjs = [];
    await loadEditorPage();
    setStatus(`已批次刪除 ${count} 個物件。`);
  } catch (err) { alert('刪除失敗：' + err.message); }
}
$('ed-delete-btn').onclick = deleteSelectedEditorObj;

$('ed-undo-btn').onclick = async () => { const d = activeDoc(); if (!d) return; const r = await api(`/api/doc/${d.id}/editor/undo`, { method: 'POST', body: '{}' }); Object.assign(d, r.doc); loadEditorPage(); };
$('ed-redo-btn').onclick = async () => { const d = activeDoc(); if (!d) return; const r = await api(`/api/doc/${d.id}/editor/redo`, { method: 'POST', body: '{}' }); Object.assign(d, r.doc); loadEditorPage(); };

$('ed-find-replace-btn').onclick = async () => {
  const d = activeDoc(); if (!d) return;
  const search = prompt('尋找文字：'); if (!search) return;
  const replacement = prompt('取代為：', search); if (replacement === null) return;
  try {
    const r = await api(`/api/doc/${d.id}/editor/find_replace`, { method: 'POST', body: JSON.stringify({ search, replacement }) });
    Object.assign(d, r.doc); loadEditorPage();
    alert(`已完成取代（共 ${r.count} 處）`);
  } catch (err) { alert(err.message); }
};

$('ed-paste-region-btn').onclick = async () => {
  const d = activeDoc();
  if (!d || d.kind !== 'pdf') return alert('請先開啟或建立一份目標 PDF。');
  if (!state.clipboardRegion) return alert('尚未框選複製任何區域。');
  try {
    setStatus('正在貼上選取範圍…');
    const r = await api(`/api/doc/${d.id}/editor/insert_image`, {
      method: 'POST',
      body: JSON.stringify({
        page: state.pageIndex, x: 60, y: 60,
        width: Math.max(40, state.clipboardRegion.width_pt || 180),
        data_b64: state.clipboardRegion.data_b64,
      }),
    });
    Object.assign(d, r.doc);
    await loadEditorPage();
    setStatus('已貼上選取範圍！可直接拖曳調整位置。');
  } catch (err) { alert('貼上失敗：' + err.message); }
};

// ---------------- Global Keyboard Shortcuts Audit ----------------
window.addEventListener('keydown', (e) => {
  const tag = document.activeElement ? document.activeElement.tagName : '';
  const inInput = ['INPUT', 'TEXTAREA', 'SELECT'].includes(tag);
  const key = e.key.toLowerCase();

  if (e.ctrlKey && key === 's') { e.preventDefault(); if (!$('btn-save-pdf').disabled) $('btn-save-pdf').click(); return; }
  if (inInput) return;

  if (e.key === 'Escape') {
    if (state.stampArmed) setStampArmed(false);
    state.selectedStampIdx = null;
    edState.selectedObjs = [];
    syncEditorSelectionUI();
    renderStamps();
    return;
  }

  // Page navigation & Zoom
  if (e.key === 'PageUp') { e.preventDefault(); $('btn-prev-page').click(); return; }
  if (e.key === 'PageDown') { e.preventDefault(); $('btn-next-page').click(); return; }
  if (e.ctrlKey && (e.key === '=' || e.key === '+')) { e.preventDefault(); $('btn-zoom-in').click(); return; }
  if (e.ctrlKey && e.key === '-') { e.preventDefault(); $('btn-zoom-out').click(); return; }
  if (e.ctrlKey && e.key === '0') { e.preventDefault(); $('btn-zoom-fit').click(); return; }

  // Signing view shortcuts
  if ($('view-sign').classList.contains('active')) {
    if ((e.key === 'Delete' || e.key === 'Backspace') && state.selectedStampIdx !== null) {
      e.preventDefault();
      const stamps = currentStamps();
      if (state.selectedStampIdx >= 0 && state.selectedStampIdx < stamps.length) {
        stamps.splice(state.selectedStampIdx, 1);
        state.selectedStampIdx = null;
        renderStamps(); syncStamps();
        setStatus('已刪除選取簽章。');
      }
    }
    return;
  }

  // Editor view shortcuts
  if ($('view-editor').classList.contains('active')) {
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); deleteSelectedEditorObj(); }
    else if (e.ctrlKey && key === 'z' && !e.shiftKey) { e.preventDefault(); $('ed-undo-btn').click(); }
    else if (e.ctrlKey && (key === 'y' || (key === 'z' && e.shiftKey))) { e.preventDefault(); $('ed-redo-btn').click(); }
    else if (e.ctrlKey && key === 'a') { e.preventDefault(); edState.selectedObjs = [...state.editorObjects]; syncEditorSelectionUI(); }
    else if (e.ctrlKey && key === 'v' && state.clipboardRegion) { e.preventDefault(); $('ed-paste-region-btn').click(); }
  }
});

// ---------------- 5. Signature Audit & Parallel Merge ----------------
$('btn-audit-scan').onclick = async () => {
  const folder = $('audit-folder-input').value.trim();
  if (!folder) return alert('請輸入資料夾路徑。');
  try {
    setStatus('正在掃描資料夾…');
    const res = await api('/api/audit/scan', { method: 'POST', body: JSON.stringify({ folder, recursive: $('audit-recursive-chk').checked }) });
    state.auditRows = res.rows || [];
    $('audit-summary').textContent = `掃描完成：共 ${res.count} 份文件（${res.folder}）`;
    const tbody = $('audit-tbody'); tbody.innerHTML = '';
    state.auditRows.forEach((r) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `<td>${r.name}</td><td>${r.kind}</td><td>${r.status}</td><td>${r.signers}</td><td>${r.signed_at}</td><td>${r.count}</td><td>${r.verification}</td><td><button class="tool-btn">開啟</button></td>`;
      tr.querySelector('button').onclick = async () => {
        const opened = await api('/api/doc/open_path', { method: 'POST', body: JSON.stringify({ path: r.path }) });
        state.docs.push(opened.doc); state.activeDocId = opened.doc.id; state.pageIndex = 0;
        switchView('sign'); renderDocTabs(); renderPage(); if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden'); syncToolbarForActiveDoc();
      };
      tbody.appendChild(tr);
    });
    setStatus(`簽章盤點完成：${res.count} 份`);
  } catch (err) { alert('掃描失敗：' + err.message); }
};

$('btn-audit-csv').onclick = async () => {
  if (!state.auditRows.length) return alert('請先完成掃描。');
  const res = await fetch('/api/audit/csv', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows: state.auditRows }) });
  const blob = await res.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = 'PDF簽署盤點清單.csv'; a.click();
};

$('btn-parallel-merge').onclick = async () => {
  const raw = prompt('輸入要合併的平行會簽 PDF 完整路徑（多筆以分號 ; 分隔）：');
  if (!raw) return;
  const paths = raw.split(';').map((s) => s.trim()).filter(Boolean);
  try {
    const res = await api('/api/parallel/merge', { method: 'POST', body: JSON.stringify({ paths }) });
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    switchView('sign'); renderDocTabs(); renderPage(); auditCache.delete(res.doc.id); if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden'); syncToolbarForActiveDoc();
    alert('平行會簽合併完成：\n' + res.path);
  } catch (err) { alert('合併失敗：' + err.message); }
};

// ---------------- 6. Mermaid Studio & AI Chat ----------------
let mermaidLoadToken = 0;
let mermaidReloadTimer = null;
const mermaidAutoReloadedUrls = new Set();

function loadMermaidIframe() {
  const url = ($('mermaid-url-input').value || state.settings.mermaid_url || 'http://127.0.0.1:5380').trim();
  if (!url) return;
  const frame = $('mermaid-iframe');
  const token = ++mermaidLoadToken;
  if (mermaidReloadTimer) clearTimeout(mermaidReloadTimer);

  // Mermaid Studio is an external SPA.  Give the newly-visible iframe one
  // painted layout before navigation so its icon/layout bootstrap sees the
  // correct dimensions on the first visit.
  requestAnimationFrame(() => requestAnimationFrame(() => {
    if (token !== mermaidLoadToken) return;
    frame.dataset.mermaidUrl = url;
    frame.src = url;
  }));
}

$('mermaid-iframe').addEventListener('load', () => {
  const frame = $('mermaid-iframe');
  const url = frame.dataset.mermaidUrl;
  if (!url || mermaidAutoReloadedUrls.has(url)) return;
  mermaidAutoReloadedUrls.add(url);

  // The Studio occasionally completes its first document load before its
  // icon assets are ready.  Repeat that initial navigation once, which is the
  // same recovery as a manual refresh but avoids an endless reload loop.
  mermaidReloadTimer = setTimeout(() => {
    if (frame.dataset.mermaidUrl === url) frame.src = url;
    mermaidReloadTimer = null;
  }, 700);
});

$('btn-mermaid-load').onclick = loadMermaidIframe;
$('ai-float-fab').onclick = () => { $('ai-chat-panel').classList.remove('hidden'); $('ai-float-fab').classList.add('hidden'); };
$('btn-ai-minimize').onclick = () => { $('ai-chat-panel').classList.add('hidden'); $('ai-float-fab').classList.remove('hidden'); };

$('btn-mermaid-clip-pdf').onclick = async () => {
  try {
    const code = await navigator.clipboard.readText();
    if (!code || !code.trim()) return alert('剪貼簿為空。');
    const res = await api('/api/mermaid/render_to_pdf', { method: 'POST', body: JSON.stringify({ code, studio_url: $('mermaid-url-input').value.trim() }) });
    state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
    switchView('sign'); renderDocTabs(); renderPage();
  } catch (err) { alert(err.message); }
};

$('mermaid-img-input').addEventListener('change', async (e) => {
  const f = e.target.files[0]; if (!f) return;
  const res = await api('/api/doc/from_image', { method: 'POST', body: JSON.stringify({ filename: f.name.replace(/\.[^.]+$/, '.pdf'), data_b64: await fileToBase64(f) }) });
  state.docs.push(res.doc); state.activeDocId = res.doc.id; state.pageIndex = 0;
  switchView('sign'); renderDocTabs(); renderPage();
  e.target.value = '';
});

$('btn-ai-send').onclick = async () => {
  const q = $('ai-chat-input').value.trim(); if (!q) return;
  $('ai-chat-input').value = '';
  const log = $('ai-chat-log');
  log.textContent += `【你】\n${q}\n\n`;
  try {
    const res = await api('/api/ai/chat', { method: 'POST', body: JSON.stringify({ doc_id: state.activeDocId, question: q }) });
    log.textContent += `【AI 助理】\n${res.answer}\n\n`;
    log.scrollTop = log.scrollHeight;
  } catch (err) { log.textContent += `【錯誤】${err.message}\n\n`; }
};

// ---------------- 7. Settings, Outlook Add-in & Plugin Manager ----------------
document.querySelectorAll('.set-nav-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.set-nav-btn').forEach((b) => b.classList.toggle('active', b === btn));
    document.querySelectorAll('.set-panel').forEach((p) => p.classList.toggle('active', p.id === 'set-tab-' + btn.dataset.setTab));
    if (btn.dataset.setTab === 'signature') syncSettingsProfileForm();
    if (btn.dataset.setTab === 'outlook') refreshOutlookAddinStatus();
    if (btn.dataset.setTab === 'plugins') refreshPlugins();
  });
});

function syncSettingsProfileForm() {
  const sel = $('set-profile-select');
  const profiles = state.settings.profiles || { '橫簽': {}, '直簽': {} };
  const prev = sel.value || state.settings.active_profile || '橫簽';
  sel.innerHTML = '';
  Object.keys(profiles).forEach((name) => {
    const o = document.createElement('option'); o.value = name; o.textContent = name; sel.appendChild(o);
  });
  sel.value = profiles[prev] ? prev : Object.keys(profiles)[0];
  const p = profiles[sel.value] || {};
  $('set-prof-rot').value = String(p.rotation || 0);
  syncStampSettingsForm();
}
$('set-profile-select').onchange = syncSettingsProfileForm;

function syncStampSettingsForm() {
  const kind = $('set-stamp-kind').value || 'round_date';
  const preset = (state.settings.stamp_presets || {})[kind] || {};
  const sz = (state.settings.stamp_sizes || {})[kind] || { w: 0.14, h: 0.10 };
  $('set-st-text').value = preset.text ?? '';
  $('set-st-color').value = preset.color || '#B3262D';
  $('set-st-w').value = String(Number((sz.w * 100).toFixed(1)));
  $('set-st-h').value = String(Number((sz.h * 100).toFixed(1)));
  $('set-st-date-enabled').checked = preset.date_enabled !== false;
  $('set-st-dx').value = String(preset.date_dx ?? 0);
  $('set-st-dy').value = String(preset.date_dy ?? 4);
  $('set-st-date-size').value = String(preset.date_size_pct ?? 100);
  renderStampLivePreview();
}

function renderStampLivePreview() {
  const box = $('stamp-live-preview');
  if (!box) return;
  box.innerHTML = '';
  const kind = $('set-stamp-kind').value;
  const text = $('set-st-text').value.trim();
  const color = $('set-st-color').value || '#B3262D';
  const wPct = Math.max(3, Math.min(80, parseFloat($('set-st-w').value) || 14));
  const hPct = Math.max(2, Math.min(60, parseFloat($('set-st-h').value) || 10));
  const dateOn = $('set-st-date-enabled').checked;
  const dtText = $('set-date-auto').checked
    ? new Date().toISOString().slice(0, 10).replace(/-/g, '/')
    : ($('set-date-value').value.trim() || new Date().toISOString().slice(0, 10).replace(/-/g, '/'));
  const dx = parseInt($('set-st-dx').value, 10) || 0;
  const dy = parseInt($('set-st-dy').value, 10) || 4;
  const dateScale = Math.max(0.3, Math.min(3, (parseFloat($('set-st-date-size').value) || 100) / 100));

  // Map page percentage to preview stage (base ~ 320px virtual page width)
  const wPx = Math.max(28, Math.min(210, Math.round(wPct * 3.8)));
  const hPx = Math.max(22, Math.min(150, Math.round(hPct * 4.8)));
  box.style.width = `${wPx}px`;
  box.style.height = `${hPx}px`;
  box.style.borderRadius = (kind === 'round' || kind === 'round_date') ? '50%' : (kind === 'rect' ? '6px' : '0');
  box.style.border = (kind === 'round' || kind === 'round_date' || kind === 'rect') ? `2px solid ${color}` : '1px dashed #9eb3cc';
  box.style.color = color;
  box.style.fontWeight = '700';

  if (kind === 'image') {
    const prof = (state.settings.profiles || {})[$('set-profile-select').value] || {};
    const b64 = prof.signature_png_b64 || state.settings.signature_png_b64;
    if (b64) {
      const im = document.createElement('img');
      im.src = b64.startsWith('data:') ? b64 : `data:image/png;base64,${b64}`;
      im.style.cssText = 'width:100%;height:100%;object-fit:contain;';
      box.appendChild(im);
    } else {
      box.textContent = 'PNG 簽名預覽';
      box.style.fontSize = '12px';
    }
  } else if (kind === 'round_date') {
    box.innerHTML = `<div style="font-size:11px;line-height:1.1;">${text || '簽署確認'}</div>
      <div style="width:76%;border-top:1px solid ${color};border-bottom:1px solid ${color};font-size:${Math.max(5, Math.round(10 * dateScale))}px;text-align:center;margin-top:3px;padding:1px 0;">${dtText}</div>`;
  } else if (kind === 'check') {
    box.innerHTML = `<span style="font-size:${Math.max(18, Math.round(hPx * 0.75))}px;line-height:1;">✓</span>`;
  } else if (kind === 'cross') {
    box.innerHTML = `<span style="font-size:${Math.max(18, Math.round(hPx * 0.75))}px;line-height:1;">✕</span>`;
  } else {
    box.innerHTML = `<span style="font-size:${Math.max(11, Math.round(hPx * 0.34))}px;">${text || (kind === 'rect' ? '核准章' : '簽署')}</span>`;
  }

  if (dateOn && kind !== 'round_date') {
    const dt = document.createElement('div');
    dt.className = 'stamp-date-tag';
    dt.style.color = color;
    dt.style.fontSize = `${Math.max(5, Math.round(hPx * 0.26 * dateScale))}px`;
    dt.style.left = `${dx}px`;
    dt.style.top = `calc(100% + ${dy}px)`;
    dt.textContent = dtText;
    box.appendChild(dt);
  }

  // Interactive bottom-right drag-to-resize handle directly in Settings Preview!
  const rz = document.createElement('div');
  rz.className = 'stamp-resize';
  rz.title = '拖曳放大或縮小此圖章，並自動套用於日後插入';
  rz.onmousedown = (e) => {
    e.stopPropagation();
    const sx = e.clientX, sy = e.clientY;
    const startW = wPct, startH = hPct;
    const aspectPct = Math.max(0.2, startW / Math.max(0.5, startH));
    const onM = (me) => {
      const deltaPct = (me.clientX - sx) / 3.8;
      const nw = Math.max(3, Math.min(80, Number((startW + deltaPct).toFixed(1))));
      const nh = Math.max(2, Math.min(60, Number((nw / aspectPct).toFixed(1))));
      $('set-st-w').value = String(nw);
      $('set-st-h').value = String(nh);
      renderStampLivePreview();
    };
    const onU = () => {
      window.removeEventListener('mousemove', onM);
      window.removeEventListener('mouseup', onU);
      const sizes = { ...(state.settings.stamp_sizes || {}) };
      sizes[kind] = {
        w: Number((parseFloat($('set-st-w').value) / 100).toFixed(4)),
        h: Number((parseFloat($('set-st-h').value) / 100).toFixed(4)),
      };
      state.settings.stamp_sizes = sizes;
      api('/api/settings', { method: 'POST', body: JSON.stringify({ stamp_sizes: sizes }) }).catch(() => {});
      setStatus(`已於設定預覽更新「${kind}」插入尺寸 (${$('set-st-w').value}% × ${$('set-st-h').value}%)`);
    };
    window.addEventListener('mousemove', onM);
    window.addEventListener('mouseup', onU);
  };
  box.appendChild(rz);
}

$('set-stamp-kind').onchange = syncStampSettingsForm;
['set-st-text', 'set-st-color', 'set-st-w', 'set-st-h', 'set-st-date-enabled', 'set-date-auto', 'set-date-value', 'set-st-dx', 'set-st-dy', 'set-st-date-size']
  .forEach((id) => {
    const el = $(id);
    if (el) { el.addEventListener('input', renderStampLivePreview); el.addEventListener('change', renderStampLivePreview); }
  });

async function saveAllSettings() {
  const profiles = { ...(state.settings.profiles || {}) };
  const pName = $('set-profile-select').value || state.settings.active_profile || '橫簽';
  profiles[pName] = {
    ...(profiles[pName] || {}),
    rotation: parseInt($('set-prof-rot').value, 10) || 0,
  };
  const kind = $('set-stamp-kind').value || 'round_date';
  const stamp_sizes = { ...(state.settings.stamp_sizes || {}) };
  stamp_sizes[kind] = {
    w: Number((Math.max(3, Math.min(80, parseFloat($('set-st-w').value) || 14)) / 100).toFixed(4)),
    h: Number((Math.max(2, Math.min(60, parseFloat($('set-st-h').value) || 10)) / 100).toFixed(4)),
  };
  const stamp_presets = { ...(state.settings.stamp_presets || {}) };
  stamp_presets[kind] = {
    text: $('set-st-text').value.trim(),
    color: $('set-st-color').value || '#B3262D',
    date_enabled: $('set-st-date-enabled').checked,
    date_dx: parseInt($('set-st-dx').value, 10) || 0,
    date_dy: parseInt($('set-st-dy').value, 10) || 4,
    date_size_pct: Math.max(30, Math.min(300, parseFloat($('set-st-date-size').value) || 100)),
  };

  const res = await api('/api/settings', {
    method: 'POST',
    body: JSON.stringify({
      output_dir: $('set-output-dir').value.trim(),
      export_dpi: parseInt($('set-dpi').value, 10),
      theme: $('set-theme').value,
      default_zoom: parseFloat($('set-default-zoom').value) || 1.25,
      ui_scale: parseInt($('set-ui-scale').value, 10) || 100,
      autosave_enabled: $('set-autosave').checked,
      date_auto: $('set-date-auto').checked,
      date_value: $('set-date-value').value.trim(),
      profiles,
      stamp_sizes,
      stamp_presets,
      ai_url: $('set-ai-url').value.trim(),
      ai_model: $('set-ai-model').value.trim() || 'local-auto',
      ocr_engine: $('set-ocr-engine').value,
      mermaid_url: $('set-mermaid-url').value.trim(),
      mermaid_scale: parseInt($('set-mermaid-scale').value, 10) || 3,
    }),
  });
  state.settings = res.settings;
  state.zoom = state.settings.default_zoom || 1.25;
  document.body.dataset.theme = state.settings.theme || 'light';
  document.documentElement.style.setProperty('--ui-scale', String((state.settings.ui_scale || 100) / 100));
  renderProfileSelect();
  syncToolbarFromStampKind();
  setStatus('所有設定已儲存。');
  alert('設定已儲存！');
}
document.querySelectorAll('.btn-save-all-settings').forEach((b) => { b.onclick = saveAllSettings; });

$('btn-reset-stamp-sizes').onclick = async () => {
  const defaults = {
    image: { w: 0.22, h: 0.08 }, round: { w: 0.14, h: 0.10 }, round_date: { w: 0.15, h: 0.11 },
    rect: { w: 0.20, h: 0.08 }, text: { w: 0.18, h: 0.06 }, check: { w: 0.06, h: 0.05 }, cross: { w: 0.06, h: 0.05 },
  };
  const res = await api('/api/settings', { method: 'POST', body: JSON.stringify({ stamp_sizes: defaults }) });
  state.settings = res.settings;
  syncStampSettingsForm();
  alert('已重設各類印章的記憶尺寸！');
};

async function refreshOutlookAddinStatus() {
  try {
    const res = await api('/api/outlook/addin/status');
    $('outlook-addin-status').textContent = res.message;
  } catch (err) { $('outlook-addin-status').textContent = err.message; }
}
$('btn-ol-status').onclick = refreshOutlookAddinStatus;
$('btn-ol-enable').onclick = async () => { try { const r = await api('/api/outlook/addin/enable', { method: 'POST', body: '{}' }); alert(r.message); refreshOutlookAddinStatus(); } catch (e) { alert(e.message); } };
$('btn-ol-disable').onclick = async () => { try { const r = await api('/api/outlook/addin/disable', { method: 'POST', body: '{}' }); alert(r.message); refreshOutlookAddinStatus(); } catch (e) { alert(e.message); } };
$('btn-ol-diag').onclick = async () => { try { const r = await api('/api/outlook/addin/diagnostic', { method: 'POST', body: '{}' }); alert(r.message); } catch (e) { alert(e.message); } };

async function refreshPlugins() {
  try {
    const res = await api('/api/plugins');
    const list = $('plugin-list'); list.innerHTML = '';
    if (!res.plugins.length) { list.innerHTML = '<div class="muted">目前沒有已安裝外掛（可點上方「安裝外掛 ZIP」）。</div>'; return; }
    res.plugins.forEach((p) => {
      const row = document.createElement('div');
      row.className = 'plugin-item';
      row.innerHTML = `<div><strong>${p.name}</strong> <span class="muted">v${p.version} (${p.enabled ? '已啟用' : '已停用'})</span></div>
        <div class="form-row"><button class="tool-btn" data-toggle>${p.enabled ? '停用' : '啟用'}</button><button class="tool-btn" data-rm>移除</button></div>`;
      row.querySelector('[data-toggle]').onclick = async () => { await api('/api/plugins/toggle', { method: 'POST', body: JSON.stringify({ id: p.id, enabled: !p.enabled }) }); refreshPlugins(); };
      row.querySelector('[data-rm]').onclick = async () => { if (confirm(`確定移除 ${p.name}？（會自動備份）`)) { await api('/api/plugins/remove', { method: 'POST', body: JSON.stringify({ id: p.id }) }); refreshPlugins(); } };
      list.appendChild(row);
    });
  } catch (err) { $('plugin-list').textContent = err.message; }
}
$('btn-plugin-refresh').onclick = refreshPlugins;
$('btn-plugin-folder').onclick = () => api('/api/plugins/open_folder', { method: 'POST', body: '{}' });
$('plugin-zip-input').addEventListener('change', async (e) => {
  const f = e.target.files[0]; if (!f) return;
  try {
    await api('/api/plugins/install_zip', { method: 'POST', body: JSON.stringify({ filename: f.name, data_b64: await fileToBase64(f) }) });
    alert('外掛安裝完成！'); refreshPlugins();
  } catch (err) { alert('外掛安裝失敗：' + err.message); }
  e.target.value = '';
});

// ---------------- Bootstrap ----------------
async function init() {
  const h = await api('/api/health');
  state.isWindows = !!h.is_windows;
  if ($('platform-pill')) $('platform-pill').textContent = '';
  const s = await api('/api/settings');
  state.settings = s.settings;
  document.body.dataset.theme = state.settings.theme || 'light';
  $('set-output-dir').value = state.settings.output_dir || '';
  $('set-dpi').value = String(state.settings.export_dpi || 300);
  $('set-theme').value = state.settings.theme || 'light';
  $('set-autosave').checked = state.settings.autosave_enabled !== false;
  $('set-ai-url').value = state.settings.ai_url || '';
  $('set-ai-model').value = state.settings.ai_model || 'local-auto';
  $('set-ocr-engine').value = state.settings.ocr_engine || 'local';
  $('set-mermaid-url').value = state.settings.mermaid_url || 'http://127.0.0.1:5380';
  $('mermaid-url-input').value = state.settings.mermaid_url || 'http://127.0.0.1:5380';
  $('audit-folder-input').value = state.settings.output_dir || '';
  state.zoom = state.settings.default_zoom || 1.25;
  $('set-default-zoom').value = String(state.zoom);
  const uiScale = state.settings.ui_scale || 100;
  $('set-ui-scale').value = String(uiScale);
  document.documentElement.style.setProperty('--ui-scale', String(uiScale / 100));
  $('set-date-auto').checked = state.settings.date_auto !== false;
  $('set-date-value').value = state.settings.date_value || '';
  $('set-mermaid-scale').value = String(state.settings.mermaid_scale || 3);
  renderProfileSelect();
  syncSettingsProfileForm();
  syncToolbarFromStampKind();
  const opened = await api('/api/docs');
  if (opened.docs && opened.docs.length) {
    state.docs = opened.docs;
    state.activeDocId = state.docs[0].id;
    state.pageIndex = 0;
    renderDocTabs();
    renderPage();
    if ($('sign-history-panel')) $('sign-history-panel').classList.add('hidden');
  syncToolbarForActiveDoc();
  }
  setStatus('就緒');
}
init().catch((err) => setStatus('初始化錯誤：' + err.message));

$('set-theme').addEventListener('change', () => { document.body.dataset.theme = $('set-theme').value; });
$('set-ui-scale').addEventListener('change', () => {
  document.documentElement.style.setProperty('--ui-scale', String((parseInt($('set-ui-scale').value, 10) || 100) / 100));
});


// ---------------- Custom Mouse Right-Click Context Menu ----------------
function hideContextMenu() {
  const menu = $('ctx-menu');
  if (menu) menu.classList.add('hidden');
}

function showContextMenu(x, y, items) {
  const menu = $('ctx-menu');
  if (!menu || !items.length) return;
  menu.innerHTML = '';
  items.forEach((it) => {
    if (it.sep) {
      const sep = document.createElement('div');
      sep.className = 'ctx-sep';
      menu.appendChild(sep);
      return;
    }
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'ctx-item' + (it.danger ? ' danger' : '');
    btn.disabled = !!it.disabled;
    btn.innerHTML = `<span>${escapeHtml(it.label)}</span>${it.kbd ? `<span class="ctx-kbd">${escapeHtml(it.kbd)}</span>` : ''}`;
    btn.addEventListener('click', (ev) => {
      ev.stopPropagation();
      hideContextMenu();
      if (!it.disabled && typeof it.action === 'function') it.action();
    });
    menu.appendChild(btn);
  });

  menu.classList.remove('hidden');
  const rect = menu.getBoundingClientRect();
  const maxX = Math.max(8, window.innerWidth - rect.width - 8);
  const maxY = Math.max(8, window.innerHeight - rect.height - 8);
  menu.style.left = `${Math.min(x, maxX)}px`;
  menu.style.top = `${Math.min(y, maxY)}px`;
}

function placeQuickKindAt(kind, nx, ny) {
  const prevKind = $('stamp-kind-select').value;
  $('stamp-kind-select').value = kind;
  syncToolbarFromStampKind();
  placeStampAt(nx, ny);
  $('stamp-kind-select').value = prevKind;
  syncToolbarFromStampKind();
}

window.addEventListener('contextmenu', (e) => {
  // Allow native menu only inside external Mermaid iframe
  if (e.target && e.target.tagName === 'IFRAME') return;
  e.preventDefault();

  const target = e.target;
  const tag = target ? target.tagName : '';

  // 1. Input / Textarea right-click menu (Cut / Copy / Paste / Select All)
  if (tag === 'INPUT' || tag === 'TEXTAREA') {
    const inp = target;
    inp.focus();
    const hasSel = typeof inp.selectionStart === 'number' && inp.selectionStart !== inp.selectionEnd;
    const isReadOnly = inp.readOnly || inp.disabled;
    showContextMenu(e.clientX, e.clientY, [
      {
        label: '✂ 剪下', kbd: 'Ctrl+X', disabled: !hasSel || isReadOnly,
        action: async () => {
          const selected = inp.value.slice(inp.selectionStart, inp.selectionEnd);
          try { await navigator.clipboard.writeText(selected); } catch (_) { document.execCommand('copy'); }
          const s = inp.selectionStart;
          inp.setRangeText('', inp.selectionStart, inp.selectionEnd, 'end');
          inp.selectionStart = inp.selectionEnd = s;
          inp.dispatchEvent(new Event('input', { bubbles: true }));
        },
      },
      {
        label: '📋 複製', kbd: 'Ctrl+C', disabled: !hasSel,
        action: async () => {
          const selected = inp.value.slice(inp.selectionStart, inp.selectionEnd);
          try { await navigator.clipboard.writeText(selected); } catch (_) { document.execCommand('copy'); }
        },
      },
      {
        label: '📄 貼上', kbd: 'Ctrl+V', disabled: isReadOnly,
        action: async () => {
          try {
            const txt = await navigator.clipboard.readText();
            if (typeof inp.selectionStart === 'number') {
              inp.setRangeText(txt, inp.selectionStart, inp.selectionEnd, 'end');
            } else {
              inp.value += txt;
            }
            inp.dispatchEvent(new Event('input', { bubbles: true }));
          } catch (_) {
            document.execCommand('paste');
          }
        },
      },
      { sep: true },
      { label: '▣ 全選', kbd: 'Ctrl+A', action: () => inp.select() },
    ]);
    return;
  }

  // 2. Document Tab right-click menu
  const tabEl = target.closest && target.closest('.doc-tab');
  if (tabEl && tabEl.dataset.docId) {
    const tabDocId = tabEl.dataset.docId;
    showContextMenu(e.clientX, e.clientY, [
      {
        label: '📜 查看簽署內容與過程',
        action: () => {
          state.activeDocId = tabDocId;
          state.pageIndex = 0;
          switchView('sign');
          renderDocTabs();
          renderPage();
          toggleSignoffHistoryPanel(true);
        },
      },
      { sep: true },
      { label: '✕ 關閉此文件分頁', danger: true, action: () => closeDoc(tabDocId) },
      {
        label: '✕ 關閉其他文件分頁',
        disabled: state.docs.length <= 1,
        action: async () => {
          const others = state.docs.filter((d) => d.id !== tabDocId).map((d) => d.id);
          for (const oid of others) await closeDoc(oid);
        },
      },
    ]);
    return;
  }

  const doc = activeDoc();

  // 3. Signing Workspace right-click on an existing stamp (.stamp-box)
  const stampBox = target.closest && target.closest('.stamp-box');
  if (stampBox && $('view-sign').classList.contains('active') && doc && doc.kind === 'pdf') {
    const idx = parseInt(stampBox.dataset.stampIdx, 10);
    const stamps = currentStamps();
    const st = stamps[idx];
    if (st) {
      state.selectedStampIdx = idx;
      renderStamps();
      const items = [
        {
          label: '⎘ 複製此簽章／印章',
          action: () => {
            const copy = JSON.parse(JSON.stringify(st));
            copy.x = Math.min(1 - copy.w, copy.x + 0.03);
            copy.y = Math.min(1 - copy.h, copy.y + 0.03);
            stamps.push(copy);
            state.selectedStampIdx = stamps.length - 1;
            renderStamps();
            syncStamps();
          },
        },
        {
          label: st.date_enabled ? '📅 隱藏此印章日期' : '📅 顯示此印章日期',
          disabled: st.kind === 'round_date',
          action: () => {
            st.date_enabled = !st.date_enabled;
            renderStamps();
            syncStamps();
          },
        },
      ];
      if (!['image', 'check', 'cross'].includes(st.kind)) {
        items.push({
          label: '✎ 修改印章文字…',
          action: () => {
            const next = prompt('輸入印章文字：', st.text || '');
            if (next !== null) {
              st.text = next.trim();
              renderStamps();
              syncStamps();
            }
          },
        });
      }
      items.push({ sep: true });
      items.push({
        label: '🗑 刪除此簽章', kbd: 'Delete', danger: true,
        action: () => {
          stamps.splice(idx, 1);
          state.selectedStampIdx = null;
          renderStamps();
          syncStamps();
        },
      });
      showContextMenu(e.clientX, e.clientY, items);
      return;
    }
  }

  // 4. Signing Workspace right-click on PDF page (#page-wrapper / #stamp-layer)
  const pageWrap = target.closest && target.closest('#page-wrapper');
  if (pageWrap && $('view-sign').classList.contains('active') && doc && doc.kind === 'pdf') {
    const rect = $('stamp-layer').getBoundingClientRect();
    const nx = (e.clientX - rect.left) / Math.max(1, rect.width);
    const ny = (e.clientY - rect.top) / Math.max(1, rect.height);
    const kindLabel = $('stamp-kind-select').selectedOptions[0] ? $('stamp-kind-select').selectedOptions[0].textContent : '簽章';
    if (doc.is_signed && !state.unlockedSignedDocs[doc.id]) {
      showContextMenu(e.clientX, e.clientY, [
        { label: '🛡 檢視簽核歷程', action: () => toggleSignoffHistoryPanel(true) },
        { sep: true },
        { label: '＋ 放大頁面', kbd: 'Ctrl++', action: () => $('btn-zoom-in').click() },
        { label: '－ 縮小頁面', kbd: 'Ctrl+-', action: () => $('btn-zoom-out').click() },
        { label: '⇔ 符合寬度', kbd: 'Ctrl+0', action: () => $('btn-zoom-fit').click() },
        { sep: true },
        {
          label: '✒ 展開後續簽署工具列（多人續簽）',
          action: () => {
            state.unlockedSignedDocs[doc.id] = true;
            syncToolbarForActiveDoc();
            setStatus('已展開簽署工具列，可進行後續階段簽署。');
          },
        },
      ]);
      return;
    }
    const ctxItems = [
      { label: `✒ 在此處放置「${kindLabel}」`, action: () => placeStampAt(nx, ny) },
      { label: '✓ 在此處打勾', action: () => placeQuickKindAt('check', nx, ny) },
      { label: '✕ 在此處打叉', action: () => placeQuickKindAt('cross', nx, ny) },
      { label: '💮 在此處蓋圓形日期章', action: () => placeQuickKindAt('round_date', nx, ny) },
      { sep: true },
      { label: '↺ 頁面左轉 90°', action: () => rotateCurrent(-90) },
      { label: '↻ 頁面右轉 90°', action: () => rotateCurrent(90) },
      { label: '＋ 放大頁面', kbd: 'Ctrl++', action: () => $('btn-zoom-in').click() },
      { label: '－ 縮小頁面', kbd: 'Ctrl+-', action: () => $('btn-zoom-out').click() },
      { sep: true },
      { label: '🛡 檢視簽核歷程', action: () => toggleSignoffHistoryPanel() },
      { label: '💾 儲存 PDF', kbd: 'Ctrl+S', action: () => $('btn-save-pdf').click() },
    ];
    if (doc.is_signed && state.unlockedSignedDocs[doc.id]) {
      ctxItems.push({
        label: '◂ 收合回精簡檢視工具列',
        action: () => {
          delete state.unlockedSignedDocs[doc.id];
          syncToolbarForActiveDoc();
        },
      });
    }
    showContextMenu(e.clientX, e.clientY, ctxItems);
    return;
  }

  // 5. PDF Editor right-click menu (#editor-wrapper)
  const edWrap = target.closest && target.closest('#editor-wrapper');
  if (edWrap && $('view-editor').classList.contains('active') && doc && doc.kind === 'pdf') {
    const objBox = target.closest && target.closest('.ed-obj-box');
    const overlayRect = $('editor-overlay').getBoundingClientRect();
    const px = e.clientX - overlayRect.left;
    const py = e.clientY - overlayRect.top;
    const items = [];
    if (objBox && objBox.dataset.objIdx !== undefined) {
      const obj = state.editorObjects[parseInt(objBox.dataset.objIdx, 10)];
      if (obj) {
        if (!edState.selectedObjs.includes(obj)) {
          edState.selectedObjs = [obj];
          syncEditorSelectionUI();
        }
        if (obj.kind === 'text') {
          items.push({ label: '✎ 原地編輯此段文字', action: () => openInlineEditForSpan(doc, obj) });
          items.push({ label: '🎨 套用工具列字級／顏色格式', action: () => $('ed-apply-fmt-btn').click() });
        }
        items.push({ label: `🗑 刪除選取物件 (${edState.selectedObjs.length})`, kbd: 'Delete', danger: true, action: () => deleteSelectedEditorObj() });
        items.push({ sep: true });
      }
    }
    items.push({ label: 'T 在此處新增文字', action: () => openInlineNewText(doc, px, py) });
    items.push({ label: '✂ 切換為「框選複製」模式', action: () => setEditorMode('crop_copy') });
    items.push({
      label: '📋 在此處貼上已複製區域', kbd: 'Ctrl+V', disabled: !state.clipboardRegion,
      action: async () => {
        if (!state.clipboardRegion) return;
        const { sx, sy } = editorScales(doc);
        const r = await api(`/api/doc/${doc.id}/editor/insert_image`, {
          method: 'POST',
          body: JSON.stringify({
            page: state.pageIndex, x: px / sx, y: py / sy,
            width: Math.max(40, state.clipboardRegion.width_pt || 180),
            data_b64: state.clipboardRegion.data_b64,
          }),
        });
        Object.assign(doc, r.doc);
        await loadEditorPage();
      },
    });
    items.push({ sep: true });
    items.push({ label: '↶ 復原', kbd: 'Ctrl+Z', action: () => $('ed-undo-btn').click() });
    items.push({ label: '↷ 重做', kbd: 'Ctrl+Y', action: () => $('ed-redo-btn').click() });
    items.push({ label: '⇄ 尋找與取代…', action: () => $('ed-find-replace-btn').click() });
    showContextMenu(e.clientX, e.clientY, items);
    return;
  }

  // 6. General workspace fallback right-click menu
  showContextMenu(e.clientX, e.clientY, [
    { label: '📂 開啟 PDF／Office 文件…', action: () => $('file-upload-input').click() },
    { label: '📄 新增空白 PDF', action: () => $('btn-new-blank').click() },
    { sep: true },
    { label: '🛡 檢視簽核歷程', disabled: !doc, action: () => toggleSignoffHistoryPanel(true) },
  ]);
});

window.addEventListener('click', hideContextMenu);
window.addEventListener('blur', hideContextMenu);
window.addEventListener('resize', hideContextMenu);
document.addEventListener('scroll', hideContextMenu, true);
window.addEventListener('keydown', (e) => { if (e.key === 'Escape') hideContextMenu(); });
