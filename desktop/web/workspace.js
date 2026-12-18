(() => {
  'use strict';
  const TOKEN = document.querySelector('meta[name=session]').content;
  const area = new URLSearchParams(location.search).get('area');
  const prefix = '/' + area;
  const vietYen = area === 'viet-yen';
  let active = false;
  let sortKey = '';
  let sortSign = 1;
  const collator = new Intl.Collator('vi', { numeric: true, sensitivity: 'base' });
  const STEP_NAMES = ['Tiếp nhận', 'Chuyển CV', 'Nhập đơn', 'Chuyển LĐ', 'Pháp lý/LK', 'ISO/Trả KQ'];
  const STEP_SHORT = ['TN', 'CV', 'NĐ', 'LĐ', 'PL/LK', 'ISO'];
  const BUCKET_META = {
    xong:    { label: 'Xong',      pill: 'pill-ok',     dot: 'dot-ok' },
    do:      { label: 'Dở dang',   pill: 'pill-do',     dot: 'dot-warn' },
    dang:    { label: 'Đang chạy', pill: 'pill-run',    dot: 'dot-run' },
    chua:    { label: 'Chưa chạy', pill: 'pill-chua',   dot: '' },
    loi:     { label: 'Lỗi',       pill: 'pill-err',    dot: 'dot-err' },
    kiemtay: { label: 'Kiểm tay',  pill: 'pill-manual', dot: 'dot-manual' },
    hoan:    { label: 'Tạm hoãn',  pill: 'pill-hoan',   dot: '' }
  };
  const S = {
    view: 'overview',
    simple: true,
    inspectorOpen: false,
    inspectorSub: 'info',
    drawerOpen: false,
    logTab: 'err',
    filter: 'all',
    workerFilter: '',
    issuePage: 0,
    issueFilter: 'all',
    search: '',
    selectedTb: '',
    checked: new Set(),
    hoso: [],
    byTb: new Map(),
    filtered: [],
    fileIssues: [],
    settings: {},
    workers: [],
    meta: { area: '', running: false, paused: false, stopping: false, prog: [0, 0], breaker: 0, captcha: [], can_run: false, why: '', why_code: '', excel_path: '', excel_name: '', scan_dir: '', scan_hint: '', data_dir: '', profiles_root: '', logfile: '' },
    logs: [],
    errLogs: [],
    dirty: false
  };

  const overview = new TbOverview(S, vietYen, tb => {
    S.selectedTb = tb;
    setInspector(true);
  });
  const isDataView = () => S.view === 'hoso' || S.view === 'overview';
  const quickDir = document.getElementById('quickDir');
  const quickLeader = document.getElementById('quickLeader');
  const quickApply = document.getElementById('quickApply');
  const quickClear = document.getElementById('quickClear');
  const runControls = document.getElementById('runControls');
  const searchBox = document.querySelector('#view-hoso .search-wrap');
  const resetFilter = document.getElementById('resetFilter');
  const narrow = matchMedia('(max-width:760px)');
  const syncWidth = () => document.body.classList.toggle('narrow', narrow.matches);
  syncWidth();
  narrow.addEventListener('change', syncWidth);
  let preparing = false;
  let starting = false;

  function setSimple(value) {
    S.simple = value;
    document.body.classList.toggle('simple', value);
    if (value) {
      document.getElementById('quickActions').append(runControls);
      document.getElementById('quickSearch').append(searchBox, resetFilter);
      clearFilters();
      S.checked.clear();
      if (S.inspectorSub === 'marks') document.querySelector('[data-sub=info]').click();
      switchView('overview');
    } else {
      document.getElementById('btnExport').before(runControls);
      overview.worker.before(searchBox);
      overview.worker.after(resetFilter);
      switchView(S.meta.excel_path ? 'overview' : 'hoso');
    }
  }

  function syncQuick(s) {
    document.getElementById('quickTitle').textContent = ('Hồ sơ ' + (S.meta.area || '')).trim();
    document.getElementById('quickFilename').textContent = S.meta.excel_name || 'Chọn tệp';
    document.getElementById('quickExcel').title = S.meta.excel_path || 'Chọn tệp Excel';
    document.getElementById('leaderField').hidden = !s.stage_b || !('tk_lanh_dao' in s);
    const leaders = new Set([s.tk_lanh_dao, ...(s.extra?.recent_leaders || [])].filter(Boolean));
    document.getElementById('recentLeaders').replaceChildren(...[...leaders].map(name => new Option(name, name)));
    for (const [field, saved] of [[quickLeader, s.tk_lanh_dao || ''], [quickDir, s.scan_dir || '']]) {
      if (field.dataset.saved !== saved || field.value.trim() === saved) field.value = saved;
      field.dataset.saved = saved;
    }
    quickDir.title = s.scan_dir ? S.meta.scan_hint : 'Dán đường dẫn hoặc bấm Thư mục PDF để chọn';
    quickApply.hidden = quickDir.value.trim() === (s.scan_dir || '');
    quickClear.hidden = !s.scan_dir || !quickApply.hidden || S.meta.running;
  }

  async function applyDirectory() {
    const path = quickDir.value.trim();
    if (path === (S.settings.scan_dir || '')) return;
    const d = await api('/api/data/set-dir', {path});
    quickDir.value = d.state.settings.scan_dir || '';
    applyFullState(d.state);
  }

  async function prepareQuick() {
    await applyDirectory();
    if (document.getElementById('leaderField').hidden) return;
    const name = quickLeader.value.trim();
    if (name === S.settings.tk_lanh_dao) return;
    const d = await api('/api/settings', {tk_lanh_dao:name});
    applyFullState(d.state);
  }

  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  // «18/12/2026 14:32:05» → «18/12 14:32» cho cột hẹp; giờ đủ nằm ở title.
  function shortTime(s) {
    return String(s || '').replace(/^(\d\d\/\d\d)\/\d{4} (\d\d:\d\d):\d\d$/, '$1 $2');
  }

  // Lỗi giữ lâu hơn để kịp đọc; ms = 0 thì giữ tới khi gọi d.remove().
  function toast(msg, kind = 'info', ms = kind === 'err' ? 8000 : 3800) {
    const wrap = document.getElementById('toastWrap');
    const d = document.createElement('div');
    d.className = 'toast-item t-' + kind;
    d.textContent = msg;
    wrap.appendChild(d);
    if (ms) setTimeout(() => d.remove(), ms);
    return d;
  }

  async function api(path, body = null) {
    const opts = { headers: { 'X-Token': TOKEN } };
    if (body !== null) {
      opts.method = 'POST';
      opts.headers['Content-Type'] = 'application/json';
      opts.body = JSON.stringify(body);
    }
    let r;
    try { r = await fetch(prefix + path, opts); }
    catch (err) {
      const msg = 'Không kết nối được với VBDLIS trên máy. Nếu cửa sổ đã đóng, hãy mở lại VBDLIS.';
      toast(msg, 'err');
      throw new Error(msg);
    }
    const data = await r.json().catch(() => ({ ok: false, error: 'Phản hồi không hợp lệ' }));
    if (!r.ok || data.ok === false) {
      const msg = data.error || ('Lỗi HTTP ' + r.status);
      toast(msg, 'err');
      throw new Error(msg);
    }
    return data;
  }

  /* ===== MODAL HELPERS ===== */
  const modalBg = document.getElementById('modalBg');
  const modalBox = document.getElementById('modalBox');
  function openModal({ title, html, okText = 'Xác nhận', okClass = 'btn-primary', large = false, onOk = null, showCancel = true }) {
    modalBox.className = 'modal' + (large ? ' modal-lg' : '');
    document.getElementById('modalTitle').textContent = title;
    document.getElementById('modalBody').innerHTML = html;
    const foot = document.getElementById('modalFoot');
    foot.innerHTML = '';
    if (showCancel) {
      const c = document.createElement('button');
      c.textContent = 'Đóng';
      c.onclick = closeModal;
      foot.appendChild(c);
    }
    if (onOk) {
      const b = document.createElement('button');
      b.className = okClass;
      b.textContent = okText;
      b.onclick = async () => {
        b.disabled = true;
        try { const keep = await onOk(); if (keep !== true) closeModal(); }
        finally { b.disabled = false; }
      };
      foot.appendChild(b);
    }
    modalBg.classList.add('show');
  }
  function closeModal() { modalBg.classList.remove('show'); }
  document.getElementById('modalClose').addEventListener('click', closeModal);

  /* ===== STATE SYNC ===== */
  function applyFullState(d) {
    if (!d?.meta) return;
    if (d.meta.excel_path !== S.meta.excel_path) {
      clearFilters();
      sortKey = '';
      document.querySelectorAll('.vtable-head [aria-sort]').forEach(h => h.removeAttribute('aria-sort'));
      S.issuePage = 0;
      S.issueFilter = 'all';
      setInspector(false);
      overview.map.scrollTop = 0;
      S.checked.clear();
      S.selectedTb = '';
      elVScroll.scrollTop = 0;
    }
    if (S.settings.tai_khoan !== d.settings?.tai_khoan || S.settings.profiles_dir !== d.settings?.profiles_dir) {
      clearWall();
      for (const id of ['alUser', 'walUser']) document.getElementById(id).value = d.settings?.tai_khoan || '';
    }
    S.settings = d.settings || {};
    S.meta = d.meta || S.meta;
    S.fileIssues = d.file_issues || [];
    S.workers = d.workers || [];
    S.logs = d.logs || [];
    S.errLogs = d.err_logs || [];
    S.hoso = (d.hoso || []).map(h => {
      h._hay = `${h.tb} ${h.sbn} ${(h.chu || []).map(c => c.ho_ten).join(' ')} ${h.dia_chi}`.toLowerCase();
      return h;
    });
    S.byTb = new Map(S.hoso.map(h => [h.tb, h]));
    for (const tb of [...S.checked]) { if (!S.byTb.has(tb)) S.checked.delete(tb); }
    if (S.selectedTb && !S.byTb.has(S.selectedTb)) S.selectedTb = S.hoso[0]?.tb || '';
    if (!S.selectedTb && S.hoso.length) S.selectedTb = S.hoso[0].tb;
    syncSettingsForm();
    syncQuick(S.settings);
    renderAll(false);
  }

  function applyPatch(p) {
    if (p.reload) { loadFullState(); return; }
    if (p.meta) Object.assign(S.meta, p.meta);
    if (p.settings) { S.settings = p.settings; syncSettingsForm(); syncQuick(S.settings); }
    if (p.workers) {
      S.workers = p.workers;
      for (const w of S.workers) {
        if (w.sess_state !== 'ok') {
          delete wallPeek[w.n];
          delete wallShots[w.n];
        }
      }
    }
    if (p.tbs) {
      for (const u of p.tbs) {
        const cur = S.byTb.get(u.tb);
        if (cur) {
          Object.assign(cur, u);
          cur._hay = `${cur.tb} ${cur.sbn} ${(cur.chu || []).map(c => c.ho_ten).join(' ')} ${cur.dia_chi}`.toLowerCase();
        }
      }
    }
    if (p.logs && p.logs.length) {
      for (const l of p.logs) {
        S.logs.push(l);
        if (S.logs.length > 800) S.logs.shift();
        if (l.level === 'err' || l.level === 'warn') {
          S.errLogs.push(l);
          if (S.errLogs.length > 400) S.errLogs.shift();
        }
      }
    }
    scheduleRender();
  }

  async function loadFullState() {
    const d = await api('/api/state');
    applyFullState(d);
  }

  /* ===== FILTER & SINGLE-PASS METRICS ===== */
  function computeMetrics() {
    const counts = overview.metrics();
    // Lưới giữ thứ tự tệp khi một luồng nhận TB mới.
    if (S.view === 'hoso') {
      if (sortKey) S.filtered.sort((a, b) => sortSign * collator.compare(a[sortKey] ?? '', b[sortKey] ?? ''));
      else if (S.meta.running && S.filter === 'all')
        S.filtered.sort((a, b) => Number(b.phase === 'dang') - Number(a.phase === 'dang'));
    }
    if (!S.filtered.some(h => h.tb === S.selectedTb)) S.selectedTb = S.filtered[0]?.tb || '';
    return counts;
  }

  /* ===== VIRTUAL SCROLL TABLE ===== */
  const ROW_H = 41;
  const OVERSCAN = 6;
  const elVScroll = document.getElementById('vScroll');
  const elVSpacer = document.getElementById('vSpacer');
  const elVRows = document.getElementById('vRows');

  function segHTML(h) {
    const offFrom = S.settings.scan_dir ? 6 : 4;
    let html = '<span class="seg6">';
    for (let i = 0; i < 6; i++) {
      let cls = '';
      if (h.cur_step === i && h.cur_kind === 'run') cls = 's-run';
      else if (h.cur_step === i && h.cur_kind === 'err') cls = 's-err';
      else if (h.cur_step === i && h.cur_kind === 'warn') cls = 's-warn';
      else if (i < h.done_steps) cls = 's-done';
      else if (i >= offFrom) cls = 's-off';
      html += `<i class="${cls}"></i>`;
    }
    return html + '</span>';
  }

  function renderVirtualRows() {
    const list = S.filtered;
    const total = list.length;
    elVSpacer.style.height = (total * ROW_H) + 'px';
    if (!total) {
      elVRows.style.transform = 'translateY(0px)';
      elVRows.innerHTML = `<div style="padding:40px;text-align:center;color:var(--muted);">${S.hoso.length ? 'Không có hồ sơ nào khớp bộ lọc.' : 'Tệp chưa có TB. Hãy kiểm tra lại tệp Excel.'}</div>`;
      return;
    }
    const scrollTop = Math.min(elVScroll.scrollTop, Math.max(0, total * ROW_H - elVScroll.clientHeight));
    const viewH = elVScroll.clientHeight || 500;
    const start = Math.max(0, Math.floor(scrollTop / ROW_H) - OVERSCAN);
    const end = Math.min(total, Math.ceil((scrollTop + viewH) / ROW_H) + OVERSCAN);
    elVRows.style.transform = `translateY(${start * ROW_H}px)`;
    let html = '';
    for (let i = start; i < end; i++) {
      const h = list[i];
      const b = h.bucket;
      const meta = BUCKET_META[b] || BUCKET_META.chua;
      const rowCls = (h.tb === S.selectedTb ? ' selected' : '') + (b === 'loi' ? ' row-err' : b === 'kiemtay' ? ' row-manual' : b === 'dang' ? ' row-run' : '');
      const chk = S.checked.has(h.tb) ? 'checked' : '';
      const step = h.step || (h.blocked && b === 'loi' ? 'Kiểm tra dữ liệu' : '-');
      html += `<div class="vrow${rowCls}" data-tb="${esc(h.tb)}">
        <div class="col-chk"><input type="checkbox" class="row-chk" data-tb="${esc(h.tb)}" ${chk}></div>
        <div class="mono" style="font-weight:600;">${esc(h.tb)}</div>
        <div class="mono muted">${esc(h.sbn || '-')}</div>
        <div>${segHTML(h)}</div>
        <div><span class="pill ${meta.pill}">${meta.dot ? `<span class="status-dot ${meta.dot}"></span>` : ''}${esc(h.status_label)}</span></div>
        <div class="muted" title="${esc(step)}">${esc(step)}</div>
        <div class="mono muted">${esc(h.worker || '-')}</div>
        <div style="color:${b === 'loi' ? 'var(--danger)' : b === 'kiemtay' ? 'var(--manual)' : 'var(--ink-2)'};" title="${esc(h.problem || '')}">${esc(h.problem || '')}</div>
        <div class="mono muted" title="${esc(h.finished_at || '')}">${esc(shortTime(h.finished_at))}</div>
      </div>`;
    }
    elVRows.innerHTML = html;
  }

  let sRaf = 0;
  elVScroll.addEventListener('scroll', () => {
    if (sRaf) return;
    sRaf = requestAnimationFrame(() => { sRaf = 0; renderVirtualRows(); });
  }, { passive: true });

  /* ===== RENDER ALL SECTIONS ===== */
  function renderInspector() {
    if (!S.inspectorOpen) return;
    const h = S.byTb.get(S.selectedTb) || S.filtered[0];
    if (!h) {
      document.getElementById('insTitle').textContent = 'Chưa chọn TB';
      document.getElementById('insPill').textContent = '-';
      document.getElementById('insSteps').innerHTML = '';
      document.getElementById('selTbStatus').disabled = true;
      document.getElementById('insNextHint').textContent = '';
      document.getElementById('insSubContent').innerHTML = '<div class="muted">Chọn một dòng trong bảng để xem chi tiết.</div>';
      return;
    }
    S.selectedTb = h.tb;
    const meta = BUCKET_META[h.bucket] || BUCKET_META.chua;
    document.getElementById('insTitle').textContent = 'TB ' + h.tb;
    const pill = document.getElementById('insPill');
    pill.className = 'pill ' + meta.pill;
    pill.textContent = h.status_label;

    const offFrom = S.settings.scan_dir ? 6 : 4;
    let stHtml = '';
    for (let i = 0; i < 6; i++) {
      let c = '';
      if (h.cur_step === i && h.cur_kind === 'run') c = 'run';
      else if (h.cur_step === i && h.cur_kind === 'err') c = 'err';
      else if (h.cur_step === i && h.cur_kind === 'warn') c = 'warn';
      else if (i < h.done_steps) c = 'done';
      else if (i >= offFrom) c = 'off';
      stHtml += `<div class="step-node ${c}" title="${STEP_NAMES[i]}">${STEP_SHORT[i]}</div>`;
    }
    document.getElementById('insSteps').innerHTML = stHtml;

    const sel = document.getElementById('selTbStatus');
    sel.disabled = S.meta.running;
    sel.value = h.status_key;
    document.getElementById('insNextHint').textContent = h.next_hint || '';
    document.getElementById('subCntChu').textContent = h.chu.length;
    document.getElementById('subCntThua').textContent = h.thua.length;
    document.getElementById('subCntFile').textContent = h.files.length;

    const box = document.getElementById('insSubContent');
    if (S.inspectorSub === 'info') {
      const probs = [
        ...(h.errors || []).map(e => ({ level: 'BLOCK', text: e })),
        ...(h.issues || []).map(i => ({ level: i.level, text: `${i.code}${i.where ? ' (' + i.where + ')' : ''}: ${i.message}` }))
      ];
      const shotBtn = h.screenshot ? `<button class="btn-sm" data-open-path="${esc(h.screenshot)}">Mở ảnh chụp lỗi</button>` : '';
      box.innerHTML = `
        <div class="ins-card">
          <dl class="kv-list">
            <dt>Bước hiện tại</dt><dd>${esc(h.step || h.status_label)}</dd>
            <dt>Số biên nhận</dt><dd class="mono">${esc(h.sbn || '(trống)')}</dd>
            <dt>Địa chỉ</dt><dd>${esc(h.dia_chi || '-')}</dd>
            <dt>Người nộp</dt><dd>${esc(h.nguoi_nop || '-')}</dd>
            <dt>Luồng / Giờ</dt><dd class="mono">${esc(h.worker || '-')} · ${esc(h.finished_at || '-')}</dd>
            <dt>Ghi chú</dt><dd>${esc(h.ghi_chu || '-')}</dd>
          </dl>
          ${shotBtn ? '<div style="margin-top:4px;">' + shotBtn + '</div>' : ''}
        </div>
        <div class="ins-label" style="margin:8px 0 4px;">Lỗi & cảnh báo (${probs.length})</div>
        <div class="mini-list">${probs.length ? probs.map(p =>
          `<div class="mini-item ${p.level === 'BLOCK' ? 'is-err' : p.level === 'WARN' ? 'is-warn' : 'is-fix'}">${esc(p.text)}</div>`).join('')
          : '<div class="muted" style="font-size:12px;">Không có lỗi hay cảnh báo.</div>'}</div>`;
    } else if (S.inspectorSub === 'chu') {
      box.innerHTML = '<div class="mini-list">' + (h.chu.length ? h.chu.map((c, i) => `
        <div class="mini-item">
          <div class="mini-item-head"><span>Chủ ${i + 1}: ${esc(c.ho_ten)}</span><span class="mono">${esc(c.nam_sinh)} · ${esc(c.gioi_tinh)}</span></div>
          <div class="mono muted">${esc(c.loai_giay_to || 'GT')}: ${esc(c.so_giay_to || '(trống)')}</div>
          <div class="muted">${esc(c.dia_chi)}</div>
        </div>`).join('') : '<div class="muted">Chưa có chủ sử dụng.</div>') + '</div>';
    } else if (S.inspectorSub === 'thua') {
      box.innerHTML = '<div class="mini-list">' + (h.thua.length ? h.thua.map((t, i) => `
        <div class="mini-item">
          <div class="mini-item-head"><span>Thửa ${i + 1}: Tờ ${esc(t.so_to)} · Thửa ${esc(t.so_thua)}</span><span class="mono">${esc(t.dien_tich)} m2</span></div>
          <div>MĐSD: <strong>${esc(t.mdsd)}</strong>${t.mdsd_goc && t.mdsd_goc !== t.mdsd ? ' (gốc: ' + esc(t.mdsd_goc) + ')' : ''} · ${esc(t.thoi_han)}</div>
          <div class="muted">${esc(t.nguon_goc)}</div>
        </div>`).join('') : '<div class="muted">Chưa có thửa đất.</div>') + '</div>';
    } else if (S.inspectorSub === 'files') {
      box.innerHTML = '<div class="mini-list">' + (h.files.length ? h.files.map(f => `
        <div class="mini-item">
          <div class="mini-item-head">
            <span>${esc(f.kind_label)}${f.signed ? ' (ký số)' : ''}</span>
            <span class="pill ${f.exists ? 'pill-ok' : 'pill-err'}">${f.exists ? 'Có file' : 'Thiếu'}</span>
          </div>
          <div class="mono muted" style="font-size:11.5px;word-break:break-all;">${esc(f.name)}</div>
          ${f.exists ? `<div style="margin-top:4px;"><button class="btn-sm" data-open-path="${esc(f.path)}">Mở file PDF</button></div>` : ''}
        </div>`).join('') : '<div class="muted">Chưa có file hồ sơ quét nào.</div>') + '</div>';
    } else if (S.inspectorSub === 'marks') {
      box.innerHTML = '<div class="mini-list">' + ((h.marks && h.marks.length) ? h.marks.map(m => `
        <div class="mini-item ${m.pending ? 'is-warn' : ''}">
          <div class="mini-item-head"><span>${esc(m.name)}</span><span class="pill ${m.pending ? 'pill-manual' : 'pill-ok'}">${m.pending ? 'Đang treo' : 'Đã xong'}</span></div>
          <div class="mono muted">Bấm: ${esc(m.bam || '-')} · Xác nhận: ${esc(m.xacnhan || '-')}</div>
          ${m.note ? `<div class="muted">${esc(m.note)}</div>` : ''}
        </div>`).join('') : '<div class="muted">Chưa ghi nhận mốc nút không hoàn tác nào.</div>') + '</div>';
    }
  }

  function renderWorkers() {
    const okCnt = S.workers.filter(w => w.sess_state === 'ok').length;
    const runCnt = S.workers.filter(w => w.run_state === 'chạy' || w.run_state === 'captcha').length;
    document.getElementById('navCntWall').textContent = S.workers.length;
    document.getElementById('navCntLuong').textContent = S.workers.length;
    document.getElementById('topChromeText').textContent = `${okCnt}/${S.workers.length} luồng sẵn sàng`;
    document.getElementById('topChromeDot').className = 'status-dot ' + (okCnt === S.workers.length && S.workers.length ? 'dot-ok' : okCnt > 0 ? 'dot-warn' : S.workers.some(w => ['err', 'reauth'].includes(w.sess_state)) ? 'dot-err' : '');
    if (S.view !== 'luong') return;

    document.getElementById('lblWorkerSummary').textContent = `${S.workers.length} luồng · Đang chạy: ${runCnt} · Sẵn sàng: ${okCnt}`;
    if (document.activeElement !== document.getElementById('inpWorkers')) {
      document.getElementById('inpWorkers').value = S.settings.workers || 2;
    }
    document.getElementById('inpWorkers').disabled = S.meta.running;
    document.getElementById('btnWMinus').disabled = S.meta.running || (S.settings.workers || 2) <= 1;
    document.getElementById('btnWPlus').disabled = S.meta.running || (S.settings.workers || 2) >= 32;
    if (document.activeElement !== document.getElementById('inpChiLuong')) {
      document.getElementById('inpChiLuong').value = S.settings.chi_luong || '';
    }
    document.getElementById('inpChiLuong').disabled = vietYen || S.meta.running;
    const lm = S.settings.login_mode || 'manual';
    document.querySelectorAll('input[name="loginMode"]').forEach(r => { r.checked = r.value === lm; });
    document.getElementById('autoLoginBox').classList.toggle('show', lm === 'auto');
    if (!document.getElementById('alUser').value && S.settings.tai_khoan) {
      document.getElementById('alUser').value = S.settings.tai_khoan;
    }
    document.getElementById('chkHud').checked = Boolean(S.settings.extra && S.settings.extra.hud !== false);
    for (const id of ['btnPickProfilesDir', 'btnOpenProfilesDir']) {
      document.getElementById(id).title = 'Thư mục chung hiện tại: ' + (S.meta.profiles_root || '(chưa có)');
    }

    document.getElementById('workerTbody').innerHTML = S.workers.map(w => {
      const bad = w.run_state === 'lỗi' || ['err', 'login', 'tabs', 'reauth', 'unconfigured', 'switch_failed'].includes(w.sess_state);
      const cap = w.run_state === 'captcha' || w.sess_state === 'challenge';
      const busy = w.run_state === 'chạy' && Boolean(w.tb);
      const pill = bad ? 'pill-err' : cap ? 'pill-manual' : busy ? 'pill-run' : w.sess_state === 'ok' ? 'pill-ok' : 'pill-chua';
      const winTxt = w.sess_state === 'off' ? 'Chưa mở' : (w.hidden ? 'Đang ẩn' : 'Đang hiện');
      return `<tr>
        <td class="mono" style="font-weight:600;">L${w.n}</td>
        <td class="mono muted">${w.port}</td>
        <td class="mono">w${w.n} <span class="muted">(${w.has_profile ? 'đã lưu' : 'mới'})</span></td>
        <td class="mono">${esc(w.account || '-')}</td>
        <td>${winTxt}</td>
        <td class="mono">${esc(w.tabs)}</td>
        <td class="mono" style="font-weight:600;">${w.tb ? 'TB ' + esc(w.tb) : '-'}</td>
        <td><span class="pill ${pill}">${esc(w.display_state)}</span></td>
        <td class="mono">${w.done}</td>
        <td class="mono" style="color:${w.fail ? 'var(--danger)' : 'var(--muted)'};">${w.fail}</td>
        <td>
          <button class="btn-sm" data-wact="open" data-wn="${w.n}">Mở</button>
          <button class="btn-sm" data-wact="check" data-wn="${w.n}">Kiểm</button>
          <button class="btn-sm" data-wact="hide" data-wn="${w.n}">${w.hidden ? 'Hiện' : 'Ẩn'}</button>
          <button class="btn-sm" data-wact="close" data-wn="${w.n}">Đóng</button>
          <button class="btn-sm" data-wact="reset" data-wn="${w.n}" ${S.meta.running ? 'disabled' : ''}>Xóa phiên</button>
        </td>
      </tr>`;
    }).join('');
  }

  function renderIssues(c) {
    const nb = document.getElementById('navCntErr');
    nb.textContent = c.blockIssues;
    nb.title = c.blockIssues + ' lỗi chặn · ' + c.blocked + ' TB bị chặn';
    nb.style.display = c.blockIssues ? '' : 'none';
    document.getElementById('btnExportIssues').disabled = (c.blockIssues + c.warnIssues + c.fixIssues) === 0;
    if (S.view !== 'kiemtra') return;

    document.getElementById('issueKpis').innerHTML = `
      <div class="kpi"><div class="kpi-k">Tổng số TB</div><div class="kpi-v">${c.all}</div></div>
      <div class="kpi"><div class="kpi-k">TB không lỗi đầu vào</div><div class="kpi-v" style="color:var(--ok);">${c.all - c.blocked}</div></div>
      <div class="kpi"><div class="kpi-k">Số lỗi chặn</div><div class="kpi-v" style="color:var(--danger);">${c.blockIssues}</div></div>
      <div class="kpi"><div class="kpi-k">Cảnh báo / Tự chuẩn hóa</div><div class="kpi-v" style="color:var(--warn);">${c.warnIssues} / ${c.fixIssues}</div></div>`;

    const groups = [['all', 'Tất cả'], ['BLOCK', 'Lỗi cứng'], ['WARN', 'Cảnh báo'], ['FIX', 'Tự sửa'], ['T', 'Biên nhận'], ['C', 'Chủ'], ['D', 'Thửa'], ['P', 'Giấy tờ']];
    document.getElementById('issueChips').innerHTML = groups.map(([k, lb]) =>
      `<button class="chip${S.issueFilter === k ? ' active' : ''}" data-ichip="${k}">${lb}</button>`).join('');

    const all = [...S.fileIssues.map(i => ({ tb: '', ...i }))];
    for (const h of S.hoso) {
      for (const i of h.issues) all.push({ tb: h.tb, ...i });
    }
    const filtered = all.filter(i => {
      if (S.issueFilter === 'all') return true;
      if (['BLOCK', 'WARN', 'FIX'].includes(S.issueFilter)) return i.level === S.issueFilter;
      return (i.code || '').startsWith(S.issueFilter);
    });
    const perPage = 100;
    const pages = Math.ceil(filtered.length / perPage);
    S.issuePage = Math.max(0, Math.min(S.issuePage, pages - 1));
    const from = S.issuePage * perPage;
    document.getElementById('issuePager').hidden = pages <= 1;
    document.getElementById('prevIssues').disabled = !S.issuePage;
    document.getElementById('nextIssues').disabled = S.issuePage + 1 >= pages;
    document.getElementById('issueRange').textContent = (from + 1) + '–' +
      Math.min(from + perPage, filtered.length) + ' / ' + filtered.length + ' mục';
    document.getElementById('issueTbody').innerHTML = filtered.slice(from, from + perPage).map(r => {
      const cls = r.level === 'BLOCK' ? 'pill-err' : r.level === 'WARN' ? 'pill-do' : 'pill-run';
      const lv = r.level === 'BLOCK' ? 'Lỗi cứng' : r.level === 'WARN' ? 'Cảnh báo' : 'Tự sửa';
      return `<tr ${r.tb ? `data-jump-tb="${esc(r.tb)}" style="cursor:pointer;"` : ''}>
        <td class="mono" style="font-weight:600;">${esc(r.code)}</td>
        <td><span class="pill ${cls}">${lv}</span></td>
        <td class="mono">${esc(r.tb || 'File')}</td>
        <td class="muted">${esc(r.where || '-')}</td>
        <td>${esc(r.message)}</td>
      </tr>`;
    }).join('') || '<tr><td colspan="5" style="text-align:center;padding:24px;color:var(--muted);">Không có vấn đề nào khớp bộ lọc.</td></tr>';
  }

  function waitingForCaptcha() {
    return Boolean(S.meta.running && S.meta.captcha?.length);
  }

  function renderBanner(c) {
    const el = document.getElementById('banner');
    const txt = document.getElementById('bannerText');
    const btn = document.getElementById('bannerAction');
    el.className = 'banner';
    btn.hidden = false;
    const waiting = waitingForCaptcha();
    el.querySelector('[data-captcha-folder]').hidden = !waiting;
    if (waiting) {
      el.classList.add('show', 'manual');
      if (S.simple) {
        const workers = S.meta.captcha;
        const tbs = S.workers.filter(w => workers.includes(w.n) && w.tb).map(w => w.tb);
        txt.textContent = (tbs.length ? 'TB ' + tbs.join(', ') : 'Hồ sơ') + ' cần xác thực CAPTCHA trên Chrome.';
        btn.textContent = 'Mở xác thực';
        btn.onclick = () => api('/api/chrome/visibility', {ns:workers, hide:false});
        return;
      }
      txt.textContent = `Vui lòng giải CAPTCHA trên Chrome (${S.meta.captcha.map(n => 'L' + n).join(', ')}) - luồng tự chạy tiếp khi xong hoặc bấm Tiếp tục.`;
      btn.textContent = 'Tiếp tục';
      btn.onclick = () => api('/api/captcha/resume', {});
      return;
    }
    if (!isDataView()) return;
    if (S.meta.running && S.meta.paused) {
      el.classList.add('show', 'warn');
      txt.textContent = 'Đã tạm dừng - các luồng dừng lại sau bước đang làm. Bấm Chạy tiếp để làm tiếp.';
      // Nút Chạy tiếp đã có ngay ở thanh điều khiển, không lặp lại trên băng thông báo.
      btn.hidden = true;
      return;
    }
    const pickDir = () => document.getElementById('btnPickDir').click();
    // Thư mục PDF có nhưng không có thư mục TB nào trùng số TB trong Excel: thường là chọn nhầm cấp thư mục.
    // Xét trước lỗi «sửa Excel», vì khi đó mọi TB đều báo thiếu file dù Excel không sai.
    if (!S.meta.running && S.meta.excel_path && S.settings.scan_dir && S.meta.scan_matched === 0 && c.all
        && S.meta.why_code !== 'scan_dir_missing') {
      el.classList.add('show', S.meta.can_run ? 'warn' : 'danger');
      txt.textContent = 'Thư mục PDF không có thư mục TB nào khớp với tệp Excel. Hãy chọn lại thư mục (thư mục chứa các thư mục «TB <số>»).';
      btn.textContent = 'Chọn thư mục';
      btn.onclick = pickDir;
      return;
    }
    if (!S.meta.running && S.meta.excel_path && !S.meta.can_run && S.meta.why) {
      el.classList.add('show', 'danger');
      txt.textContent = S.meta.why;
      if (S.meta.why_code === 'scan_dir_missing') {
        txt.textContent = 'Không tìm thấy Thư mục PDF đã chọn. Hãy chọn lại thư mục.';
        btn.textContent = 'Chọn thư mục';
        btn.onclick = pickDir;
        return;
      }
      if (S.simple && c.blocked && !S.fileIssues.some(i => i.level === 'BLOCK')) {
        txt.textContent = 'Chưa có TB đủ dữ liệu. Chọn từng TB để xem phần cần sửa, sửa tệp Excel rồi bấm Nạp lại tệp.';
        btn.textContent = 'Nạp lại tệp';
        btn.onclick = () => document.getElementById('btnReload').click();
        return;
      }
      const dataProblem = c.blockIssues || !c.all;
      btn.textContent = dataProblem ? 'Xem lỗi' : 'Cài đặt';
      btn.onclick = () => switchView(dataProblem ? 'kiemtra' : 'caidat');
      return;
    }
    if (c.kiemtay > 0) {
      el.classList.add('show', 'manual');
      txt.textContent = c.kiemtay + ' TB chưa có xác nhận trên VBDLIS. Kiểm tra trước khi chạy lại.';
      btn.textContent = 'Xem TB';
      btn.onclick = () => { clearFilters(); S.filter = 'kiemtay'; renderAll(true); };
      return;
    }
    if (!S.meta.running && c.blocked > 0) {
      el.classList.add('show', 'warn');
      txt.textContent = c.blocked + ' TB có lỗi dữ liệu sẽ bị bỏ qua. Xem lỗi để sửa từng TB.';
      btn.textContent = 'Xem lỗi';
      btn.onclick = () => {
        if (S.simple && c.excel) { clearFilters(); S.filter = 'excel'; renderAll(true); }
        else { S.issueFilter = 'BLOCK'; S.issuePage = 0; switchView('kiemtra'); }
      };
    }
  }

  function renderDrawer(c) {
    if (S.simple) return;
    document.getElementById('tabLogErr').textContent = 'Thông báo lỗi (' + S.errLogs.length + ')';
    document.getElementById('tabLogAll').textContent = 'Nhật ký hoạt động (' + S.logs.length + ')';
    const summary = document.getElementById('statSummary');
    summary.disabled = !c.all;
    // Chạy thử không tính là hoàn tất – ghi riêng để khỏi tưởng lượt vừa rồi không làm gì.
    summary.textContent = c.all ? c.all + ' TB · ' + c.dang + ' đang chạy · ' + c.xong + ' hoàn tất · ' +
      (c.thu ? c.thu + ' đã chạy thử · ' : '') + c.attention + ' cần xem' : 'Chưa nạp TB';
    const [done, total] = S.meta.prog || [0, 0];
    const pct = total ? Math.floor(100 * done / total) : Math.floor(100 * c.xong / Math.max(1, c.all));
    document.getElementById('lblProg').textContent = total ?
      (S.meta.running ? 'Lượt này ' : 'Lượt vừa chạy ') + done + '/' + total + ' · ' + pct + '%' :
      'Hoàn tất ' + c.xong + '/' + c.all;
    document.getElementById('progFill').style.width = pct + '%';

    if (!S.drawerOpen) return;
    const list = S.logTab === 'err' ? S.errLogs : S.logs;
    const panel = document.getElementById('drawerPanel');
    if (panel.lastLog === list.at(-1) && panel.logTab === S.logTab) return;
    panel.lastLog = list.at(-1);
    panel.logTab = S.logTab;
    const following = panel.scrollHeight - panel.clientHeight - panel.scrollTop <= 12;
    const lastScroll = panel.scrollTop;
    panel.innerHTML = list.map(l =>
      `<div class="log-line log-${esc(l.level)}">[${esc(l.t)}] ${esc(l.msg)}</div>`).join('') || '<div class="muted">Chưa có dòng ghi nhận.</div>';
    panel.scrollTop = following ? panel.scrollHeight : lastScroll;
  }

  function renderControls(c) {
    const s = S.settings;
    document.body.classList.toggle('testing', !!S.meta.test_mode);
    const running = S.meta.running;
    const empty = !S.meta.excel_path;
    document.body.classList.toggle('empty', empty);
    document.getElementById('welcome').hidden = !empty;
    document.getElementById('welcomeTitle').textContent = ('Mở hồ sơ ' + (S.meta.area || '')).trim();
    document.getElementById('areaSettings').textContent = ('Nghiệp vụ ' + (S.meta.area || '')).trim();
    document.getElementById('lblTopMode').textContent = s.mode === 'real' ? 'VBDLIS' : 'Mô phỏng';
    document.getElementById('btnRetryK').hidden = !c.kErr;
    document.getElementById('btnPause').hidden = !running;
    document.getElementById('btnStop').hidden = !running;
    document.getElementById('btnPickExcel').disabled = running;
    document.getElementById('btnPickDir').disabled = running;
    document.getElementById('btnClearDir').disabled = running;
    const mismatch = S.workers.filter(w => ['reauth', 'unconfigured', 'switch_failed'].includes(w.sess_state));
    const moving = S.workers.filter(w => w.sess_state === 'switching');
    const pending = S.workers.filter(w => ['otp', 'challenge'].includes(w.sess_state));
    const alert = document.getElementById('sessionAlert');
    const hasChallenge = pending.some(w => w.sess_state === 'challenge');
    alert.querySelector('[data-captcha-folder]').hidden = waitingForCaptcha() || !hasChallenge;
    const review = document.getElementById('reviewLogin');
    const label = alert.querySelector('span');
    const lines = ws => ws.map(w => 'L' + w.n).join(', ');
    alert.hidden = s.mode !== 'real' || !(mismatch.length || moving.length || pending.length) ||
      (S.simple && (moving.length > 0 || !S.meta.excel_path) && !pending.length);
    review.disabled = false;
    if (moving.length) {
      label.textContent = lines(moving) + ' · Đang đổi sang tài khoản ' + s.tai_khoan + ' của ' + S.meta.area + '…';
      review.textContent = 'Xem tiến độ';
      review.dataset.action = 'progress';
    } else if (pending.length) {
      const methods = [hasChallenge && 'CAPTCHA', pending.some(w => w.sess_state === 'otp') && 'OTP'];
      label.textContent = lines(pending) + ' · Cần xác thực ' + methods.filter(Boolean).join(' hoặc ') + ' trên Chrome để tiếp tục.';
      review.textContent = 'Hiện Chrome';
      review.dataset.action = 'verify';
    } else if (!S.meta.switch_ready) {
      label.textContent = lines(mismatch) + ' · Đặt tài khoản và mật khẩu cho ' + S.meta.area + ' để tự đổi phiên.';
      review.textContent = 'Thiết lập đăng nhập';
      review.dataset.action = 'setup';
    } else {
      const failed = mismatch.find(w => w.sess_state === 'switch_failed');
      label.textContent = failed ? 'L' + failed.n + ' · ' + failed.display_state :
        lines(mismatch) + ' · Cần đổi sang tài khoản ' + s.tai_khoan + ' của ' + S.meta.area + '.';
      review.textContent = failed ? 'Thử lại' : 'Đổi tài khoản';
      review.dataset.action = 'switch';
    }
    parent.postMessage({ type: 'status', running, waiting: waitingForCaptcha() }, location.origin);
    document.getElementById('lblExcel').textContent = S.meta.excel_name || 'Chọn tệp Excel';
    document.getElementById('btnPickExcel').title = S.meta.excel_path || 'Chọn file Excel / CSV dữ liệu';
    document.getElementById('lblDir').textContent = s.scan_dir ? S.meta.scan_hint : 'Thư mục PDF';
    document.getElementById('btnPickDir').title = s.scan_dir || 'Chọn Thư mục PDF (chứa các thư mục TB)';
    document.getElementById('btnClearDir').style.display = s.scan_dir && !running ? '' : 'none';

    document.getElementById('navCntHoso').textContent = c.all;
    document.getElementById('railAcc').textContent = s.tai_khoan || '(chưa điền)';
    document.getElementById('railStages').textContent = [s.stage_a && 'A', s.stage_b && 'B', s.stage_c && 'C'].filter(Boolean).join(' + ') || 'Chưa chọn';
    document.getElementById('railBreaker').textContent = `${S.meta.breaker || 0} / 5`;

    const isDry = Boolean(s.dry_run);
    document.getElementById('btnModeDry').className = isDry ? 'active-dry' : '';
    document.getElementById('btnModeReal').className = !isDry ? 'active-real' : '';
    document.getElementById('btnModeDry').disabled = running;
    document.getElementById('btnModeReal').disabled = running;
    document.querySelector('.mode-switch').hidden = s.mode !== 'real';
    document.getElementById('btnRunHere').hidden = vietYen || s.mode !== 'real';
    document.getElementById('btnFindSbn').hidden = vietYen || s.mode !== 'real';

    const btnRun = document.getElementById('btnRun');
    // Bản dùng hằng ngày luôn chạy thật và có hộp xác nhận đỏ; chỉ bản thử nghiệm mới tô đỏ nút khi chạy thật.
    btnRun.className = ((S.simple && !S.meta.test_mode) || isDry || s.mode !== 'real') ? 'btn-primary' : 'btn-danger';
    const selN = S.checked.size;
    document.getElementById('lblRun').textContent = (s.mode === 'demo' ? 'Mô phỏng' : isDry ? 'Chạy thử' : 'Chạy thật') + (selN ? ` (${selN})` : '');
    btnRun.hidden = S.simple && !!running;
    const pendingDir = S.simple && !quickApply.hidden && !empty;
    const busy = preparing || starting;
    btnRun.disabled = busy || running || (!S.meta.can_run && !pendingDir) || moving.length > 0;
    if (S.simple) {
      if (!S.meta.test_mode) document.getElementById('lblRun').textContent = 'Chạy';
      if (s.mode === 'demo') document.getElementById('lblRun').textContent = 'Chạy mô phỏng';
      if (busy || moving.length) document.getElementById('lblRun').textContent = 'Đang chuẩn bị…';
      for (const id of ['quickExcel', 'quickFolder', 'quickDir', 'quickApply', 'quickClear', 'quickLeader']) {
        document.getElementById(id).disabled = running || busy || !S.meta.area;
      }
      searchBox.hidden = c.all < 12 && !S.search;
    } else searchBox.hidden = false;

    document.getElementById('btnPause').disabled = !running || S.meta.stopping;
    const btnPause = document.getElementById('btnPause');
    btnPause.lastElementChild.textContent = S.meta.paused ? 'Chạy tiếp' : 'Tạm dừng';
    btnPause.title = S.meta.paused ? 'Chạy tiếp từ bước đang dừng' : 'Tạm dừng sau bước đang làm';
    btnPause.querySelector('use').setAttribute('href', S.meta.paused ? '#ic-play' : '#ic-pause');
    document.getElementById('btnStop').disabled = !running || S.meta.stopping;
    document.getElementById('btnStop').lastElementChild.textContent = S.meta.stopping ? 'Đang dừng...' : 'Dừng';
    document.getElementById('btnExport').disabled = running || !S.hoso.length;
    document.getElementById('btnReload').disabled = running || !S.meta.excel_path;
    document.getElementById('btnEditData').disabled = running;
    document.getElementById('btnFindSbn').disabled = running || !S.hoso.length;
    document.getElementById('btnRunHere').disabled = running || !S.hoso.length;
    document.getElementById('btnRetryK').textContent = `Lỗi K-* (${c.kErr})`;
    document.getElementById('btnRetryK').disabled = running || !c.kErr;
    document.getElementById('btnSaveSettings').disabled = running || moving.length > 0;
    document.getElementById('btnForgetState').disabled = running || !S.meta.excel_path;

    const all = document.getElementById('chkAll');
    all.checked = S.filtered.length > 0 && S.filtered.every(h => S.checked.has(h.tb));
    all.indeterminate = !all.checked && S.filtered.some(h => S.checked.has(h.tb));
    all.disabled = running || !S.filtered.length;
    document.getElementById('btnNewData').disabled = running;
    document.getElementById('btnMakeSample').disabled = running;
  }

  function renderAll(resetScroll = false) {
    const c = computeMetrics();
    renderControls(c);
    overview.render(c, resetScroll);
    renderBanner(c);
    if (resetScroll) elVScroll.scrollTop = 0;
    if (S.view === 'hoso') renderVirtualRows();
    if (isDataView()) renderInspector();
    if (active && S.view === 'wall') renderWall();
    renderWorkers();
    renderIssues(c);
    renderDrawer(c);
  }

  /* ===== LIVE MONITOR WALL ===== */
  const wallShots = {};
  const wallPeek = {};
  let wallGeneration = 0;
  function clearWall() {
    wallGeneration++;
    for (const cache of [wallShots, wallPeek]) {
      for (const key of Object.keys(cache)) delete cache[key];
    }
    document.getElementById('wallGrid').replaceChildren();
  }
  let wallColsPref = 0;
  let wallShowImg = false;
  let wallAutoTimer = null;
  let wallSnapBusy = false;

  function autoWallCols(n) {
    if (wallColsPref > 0) return wallColsPref;
    if (n <= 4) return 2;
    if (n <= 9) return 3;
    if (n <= 16) return 4;
    if (n <= 20) return 5;
    if (n <= 24) return 6;
    return 8;
  }

  function renderWall() {
    const ws = S.workers || [];
    const grid = document.getElementById('wallGrid');
    const fit = Math.max(1, Math.floor((grid.clientWidth - 16) / 132));
    const cols = Math.min(autoWallCols(ws.length), fit);
    grid.style.setProperty('--wall-cols', cols);

    const selW = document.getElementById('selWallWorkers');
    if (selW) {
      if (![...selW.options].some(o => Number(o.value) === ws.length)) {
        const opt = document.createElement('option');
        opt.value = String(ws.length); opt.textContent = String(ws.length);
        selW.appendChild(opt);
      }
      selW.value = String(ws.length);
      selW.disabled = S.meta.running;
    }

    const ok = ws.filter(w => w.sess_state === 'ok').length;
    const run = ws.filter(w => w.run_state === 'chạy').length;
    const cap = ws.filter(w => w.run_state === 'captcha' || ['otp','challenge'].includes(w.sess_state)).length;
    const err = ws.filter(w => w.run_state === 'lỗi' || ['err', 'tabs', 'reauth', 'unconfigured', 'switch_failed'].includes(w.sess_state)).length;
    const hid = ws.filter(w => w.hidden).length;
    document.getElementById('lblWallSummary').textContent =
      `${ws.length} luồng · Chạy ${run} · Sẵn sàng ${ok} · Chờ ${cap} · Lỗi ${err} · Ẩn ${hid}`;

    grid.innerHTML = ws.map(w => {
      const bad = w.run_state === 'lỗi' || ['err', 'tabs', 'reauth', 'unconfigured', 'switch_failed'].includes(w.sess_state);
      const warn = w.run_state === 'captcha' || ['otp', 'login', 'challenge', 'switching'].includes(w.sess_state);
      const busy = w.run_state === 'chạy' && Boolean(w.tb);
      const off = w.sess_state === 'off' && !busy;
      const cls = bad ? 'wt-err' : warn ? 'wt-warn' : busy ? 'wt-run' : w.sess_state === 'ok' ? 'wt-ok' : 'wt-off';
      const dot = bad ? 'dot-err' : warn ? 'dot-manual' : busy ? 'dot-run' : w.sess_state === 'ok' ? 'dot-ok' : '';
      const h = w.tb ? S.byTb.get(w.tb) : null;
      const pk = wallPeek[w.n] || {};
      const shot = wallShots[w.n] || '';
      const alertTxt = pk.dialog || pk.toast || (pk.cap ? 'Đang hiện CAPTCHA trên trang' : '');
      const state = w.sess_state === 'reauth' ? 'Cần đổi tài khoản'
        : w.sess_state === 'unconfigured' ? 'Thiếu tài khoản'
        : !w.run_state && w.sess_state === 'ok' ? 'Sẵn sàng' : w.display_state;
      const bodyMain = (wallShowImg && shot)
        ? `<div class="wtile-img-wrap"><img src="${shot}" alt="L${w.n}" loading="lazy"></div>
           <div class="wtile-step">${w.tb ? '<strong>TB ' + esc(w.tb) + '</strong> · ' : ''}${esc(state)}</div>`
        : `<div class="wtile-tb">
             <span class="mono">${w.tb ? 'TB ' + esc(w.tb) : esc(w.account && w.account !== '-' ? w.account : 'Rảnh')}</span>
             ${h ? segHTML(h) : `<span class="muted" style="font-weight:500;font-size:11px;">${w.hidden ? 'Ẩn' : (off ? 'Tắt' : 'Hiện')}</span>`}
           </div>
           <div class="wtile-step" title="${esc(w.display_state)}">${esc(state)}</div>
           ${pk.path ? `<div class="wtile-peek mono" title="${esc(pk.url || '')}">${esc(pk.path)}</div>` : ''}
           ${alertTxt ? `<div class="wtile-alert" title="${esc(alertTxt)}">${esc(alertTxt)}</div>` : ''}`;

      return `<div class="wtile ${cls}" data-wn="${w.n}">
        <div class="wtile-head">
          <span class="wtile-id mono"><span class="status-dot ${dot}"></span>L${w.n} <span class="muted" style="font-weight:400;">:${w.port}</span></span>
          <span class="wtile-acts">
            <button data-wall-act="snap" data-wn="${w.n}" title="Chụp ảnh JPEG luồng L${w.n}" aria-label="Chụp ảnh"><svg class="ic"><use href="#ic-camera"/></svg></button>
            <button data-wall-act="show" data-wn="${w.n}" title="Kéo cửa sổ Chrome L${w.n} lên trước" aria-label="Hiện cửa sổ"><svg class="ic"><use href="#ic-window"/></svg></button>
            <button data-wall-act="hide" data-wn="${w.n}" title="Ẩn cửa sổ Chrome L${w.n}" aria-label="Ẩn cửa sổ"><svg class="ic"><use href="#ic-minus"/></svg></button>
          </span>
        </div>
        <div class="wtile-body">${bodyMain}</div>
        <div class="wtile-foot mono">
          <span>Xong ${w.done} · Lỗi ${w.fail}</span>
          <span>${w.hidden ? 'Nền' : (off ? 'Tắt' : 'Mở')}</span>
        </div>
      </div>`;
    }).join('');
  }

  async function doWallSnap(ns = null) {
    if (wallSnapBusy || !active) return;
    wallSnapBusy = true;
    try {
      const target = S.workers.filter(w => (!ns || ns.includes(w.n)) && w.sess_state === 'ok').map(w => w.n);
      const version = wallGeneration;
      if (!target.length) {
        if (!wallAutoTimer) toast('Hãy kiểm phiên trước khi chụp ảnh.', 'warn');
        return;
      }
      const r = await api('/api/wall/snap', { ns: target, quality: 35 });
      if (version !== wallGeneration || !active) return;
      for (const w of S.workers) {
        if (target.includes(w.n)) wallShots[w.n] = w.sess_state === 'ok' ? r.shots?.[w.n] : undefined;
      }
      wallShowImg = true;
      document.getElementById('chkWallShowImg').checked = true;
      if (active && S.view === 'wall') renderWall();
    } catch (e) {}
    finally { wallSnapBusy = false; }
  }

  async function doWallPeek(ns = null) {
    if (!active) return;
    const target = S.workers.filter(w => (!ns || ns.includes(w.n)) && w.sess_state === 'ok').map(w => w.n);
    const version = wallGeneration;
    if (!target.length) { toast('Hãy kiểm phiên trước khi đọc trạng thái.', 'warn'); return; }
    const r = await api('/api/wall/peek', { ns: target });
    if (version !== wallGeneration || !active) return;
    for (const w of S.workers) {
      if (target.includes(w.n)) wallPeek[w.n] = w.sess_state === 'ok' ? r.peeks?.[w.n] : undefined;
    }
    if (active && S.view === 'wall') renderWall();
    toast(`Đã quét trạng thái DOM nhẹ của ${Object.keys(r.peeks || {}).length} luồng`, 'ok');
  }

  function syncWallAutoTimer() {
    if (wallAutoTimer) { clearInterval(wallAutoTimer); wallAutoTimer = null; }
    const on = document.getElementById('chkWallAutoSnap').checked;
    if (on && active && S.view === 'wall') {
      doWallSnap();
      wallAutoTimer = setInterval(() => { if (active && S.view === 'wall') doWallSnap(); }, 3000);
    }
  }

  function scheduleRender() {
    if (S.dirty) return;
    S.dirty = true;
    requestAnimationFrame(() => { S.dirty = false; renderAll(false); });
  }

  function switchView(v) {
    if (S.simple && v !== 'overview') {
      setSimple(false);
      parent.postMessage({type:'advanced'}, location.origin);
    }
    const previous = S.view;
    S.view = v;
    if (v === 'overview' && !['hoso','overview'].includes(previous)) clearFilters();
    document.getElementById('view-hoso').classList.toggle('is-map', v === 'overview');
    document.getElementById('heading').textContent = document.querySelector('[data-view="' + v + '"] .rail-left').textContent.trim();
    document.querySelectorAll('.rail-item').forEach(b => b.classList.toggle('active', b.dataset.view === v));
    document.querySelectorAll('.view').forEach(s => s.classList.toggle('active', s.id === 'view-' + (v === 'overview' ? 'hoso' : v)));
    syncWallAutoTimer();
    renderAll(false);
    if (isDataView() && S.inspectorOpen) revealSelection();

  }

  /* ===== SETTINGS FORM SYNC ===== */
  const CFG_STR = ['tai_khoan', 'phuong_xa', 'quy_trinh', 'dieu_kien_cap_giay', 'tk_chuyen_vien',
    'tk_lanh_dao', 'noi_cap', 'thoi_han_nn', 'nguon_goc_nn', 'thoi_han_dat_o', 'nguon_goc_dat_o', 'loai_hsq_don',
    'loai_hsq_thong_bao', 'base_url', 'chrome_path', 'chromedriver_path', 'nhe_chan', 'nhe_an'];
  if (area === 'bac-lung') CFG_STR.push('ten_giay_to_tn', 'loai_hsq_giay_to');
  else document.querySelectorAll('[data-bl]').forEach(el => el.hidden = true);
  const CFG_BOOL = ['stage_a', 'stage_b', 'tu_ket_iso', 'dang_ky_lan_dau', 'tu_tra_ho_so', 'che_do_nhe', 'dry_run', 'hide_chrome', 'chrome_app_mode'];
  const CFG_NUM = ['tre_thao_tac_ms', 'demo_loi_pct', 'demo_toc_do', 'chrome_scale'];

  function syncSettingsForm() {
    const s = S.settings || {};
    for (const k of [...CFG_STR, ...CFG_BOOL, ...CFG_NUM]) {
      const field = document.getElementById('cfg_' + k);
      if (field?.closest('.field')) field.closest('.field').hidden = !(k in s);
    }
    for (const group of document.querySelectorAll('.field-group')) {
      group.hidden = !group.querySelector('.field:not([hidden])');
    }
    const state = document.getElementById('switchState');
    state.textContent = S.meta.switch_ready ? (S.meta.switch_remember ? 'Đã ghi nhớ' : 'Đã đặt cho lần mở này') : 'Chưa đặt';
    state.classList.toggle('ready', Boolean(S.meta.switch_ready));
    document.getElementById('forgetSwitch').hidden = !S.meta.switch_ready && !S.meta.switch_remember;
    document.getElementById('switchSSO').value = s.extra?.switch_sso || '';
    document.getElementById('rememberSwitch').checked = Boolean(S.meta.switch_remember);
    document.getElementById('switchPassword').placeholder = S.meta.switch_ready ? 'Nhập mật khẩu mới nếu muốn thay đổi' : 'Mật khẩu của địa bàn này';
    const condition = document.getElementById('cfg_dieu_kien_cap_giay');
    if (area !== 'nghia-phuong') {
      for (const option of condition.options) option.value = option.textContent.split(' - ').pop();
    }
    if (s.dieu_kien_cap_giay && ![...condition.options].some(o => o.value === s.dieu_kien_cap_giay)) {
      condition.add(new Option(s.dieu_kien_cap_giay, s.dieu_kien_cap_giay));
    }
    document.getElementById('cfg_stage_c').checked = s.stage_c;
    for (const k of CFG_STR) { const el = document.getElementById('cfg_' + k); if (el) el.value = s[k] ?? ''; }
    for (const k of CFG_BOOL) { const el = document.getElementById('cfg_' + k); if (el) el.checked = Boolean(s[k]); }
    for (const k of CFG_NUM) { const el = document.getElementById('cfg_' + k); if (el) el.value = s[k] ?? ''; }
    document.querySelectorAll('input[name="cfgMode"]').forEach(r => { r.checked = r.value === (s.mode || 'demo'); });
    document.getElementById('cfgDataDir').textContent = S.meta.data_dir || '';
    document.getElementById('cfgProfilesDir').textContent = (S.meta.profiles_root || '') + ' · đổi ở mục Luồng Chrome';
  }

  async function saveSettings(patch = null) {
    const payload = patch || (() => {
      const o = {};
      for (const k of CFG_STR) o[k] = document.getElementById('cfg_' + k).value.trim();
      for (const k of CFG_BOOL) o[k] = document.getElementById('cfg_' + k).checked;
      for (const k of CFG_NUM) o[k] = Number(document.getElementById('cfg_' + k).value);
      const m = document.querySelector('input[name="cfgMode"]:checked');
      if (m) o.mode = m.value;
      o.switch_sso = document.getElementById('switchSSO').value.trim();
      o.switch_password = document.getElementById('switchPassword').value;
      o.switch_remember = document.getElementById('rememberSwitch').checked;
      return o;
    })();
    if (!patch && !payload.switch_password && (payload.switch_remember !== Boolean(S.meta.switch_remember))) {
      toast('Nhập lại mật khẩu để thay đổi cách ghi nhớ.', 'warn');
      document.getElementById('switchPassword').focus();
      return;
    }
    if (!patch && S.meta.switch_ready && !payload.switch_password &&
        (payload.tai_khoan !== S.settings.tai_khoan || payload.base_url !== S.settings.base_url ||
         payload.switch_sso !== (S.settings.extra?.switch_sso || ''))) {
      toast('Nhập mật khẩu cho tài khoản hoặc địa chỉ mới, hoặc chọn Quên mật khẩu.', 'warn');
      document.getElementById('switchPassword').focus();
      return;
    }
    if (!patch || patch.switch_forget) document.getElementById('switchPassword').value = '';
    const d = await api('/api/settings', payload);
    applyFullState(d.state);
    document.getElementById('lblSettingsSaved').textContent = 'Đã lưu';
    toast('Đã lưu cài đặt', 'ok');
  }

  /* ===== DATA EDITOR MODAL ===== */
  async function openDataEditor(filterTb = '') {
    if (!S.meta.excel_path) {
      openModal({
        title: 'Chưa có file dữ liệu',
        html: 'Chưa nạp file Excel/CSV nào. Bạn muốn chọn file có sẵn hay tạo file dữ liệu mới?',
        okText: 'Tạo file mới',
        onOk: async () => { const d = await api('/api/dialog/new-data', {}); if (d.state) applyFullState(d.state); }
      });
      return;
    }
    const ed = await api('/api/editor/read');
    let rows = ed.rows.map(r => [...r]);
    let src = [...ed.src];
    const header = ed.header;
    let q = filterTb || '';

    function renderEdTable() {
      const tb = document.getElementById('edTbody');
      if (!tb) return;
      const ql = q.trim().toLowerCase();
      let html = '';
      for (let i = 0; i < rows.length; i++) {
        if (ql && !rows[i].join(' ').toLowerCase().includes(ql)) continue;
        html += `<tr data-ri="${i}">
          <td class="mono muted" style="width:48px;">${src[i] || 'mới'}</td>
          ${header.map((_, ci) => `<td><input class="ed-input" data-ri="${i}" data-ci="${ci}" value="${esc(rows[i][ci] || '')}"></td>`).join('')}
          <td style="width:52px;"><button class="btn-sm btn-ghost" data-del-ri="${i}">Xóa</button></td>
        </tr>`;
      }
      tb.innerHTML = html || `<tr><td colspan="${header.length + 2}" style="text-align:center;padding:20px;color:var(--muted);">Không có dòng nào.</td></tr>`;
      const info = document.getElementById('edCount');
      if (info) info.textContent = `${rows.length} dòng · ${ed.long ? 'Dạng dọc' : 'Mỗi TB 1 dòng'}`;
    }

    openModal({
      title: 'Sửa dữ liệu - ' + (S.meta.excel_name || ''),
      large: true,
      okText: 'Lưu & kiểm tra lại',
      html: `
        <div class="form-row" style="margin-bottom:8px;">
          <input type="text" id="edFilter" placeholder="Lọc TB / chữ..." value="${esc(q)}" style="width:200px;">
          <button class="btn-sm" id="edAddRow">Thêm dòng trống</button>
          <button class="btn-sm" id="edImport">Nạp thêm CSV / Excel...</button>
          <span class="muted" id="edCount" style="margin-left:auto;font-size:12px;"></span>
        </div>
        <div style="overflow:auto;max-height:calc(88vh - 180px);">
          <table class="std-table">
            <thead><tr><th>Hàng</th>${header.map(h => `<th>${esc(h)}</th>`).join('')}<th></th></tr></thead>
            <tbody id="edTbody"></tbody>
          </table>
        </div>`,
      onOk: async () => {
        const d = await api('/api/editor/save', { rows, src });
        applyFullState(d.state);
        toast('Đã lưu dữ liệu (bản cũ đã sao lưu) và kiểm tra lại', 'ok');
      }
    });
    renderEdTable();
    document.getElementById('edFilter').addEventListener('input', e => { q = e.target.value; renderEdTable(); });
    document.getElementById('edAddRow').addEventListener('click', () => {
      rows.push(header.map(() => '')); src.push(0); renderEdTable();
    });
    document.getElementById('edImport').addEventListener('click', async () => {
      const imp = await api('/api/dialog/import-data', {});
      if (!imp.rows || !imp.rows.length) return;
      for (const r of imp.rows) { rows.push(r); src.push(0); }
      toast(`Đã thêm ${imp.rows.length} dòng (${imp.tbs.length} TB). Bấm Lưu để ghi vào file.`, 'ok');
      renderEdTable();
    });
    document.getElementById('edTbody').addEventListener('input', e => {
      const inp = e.target.closest('.ed-input');
      if (!inp) return;
      rows[Number(inp.dataset.ri)][Number(inp.dataset.ci)] = inp.value;
    });
    document.getElementById('edTbody').addEventListener('click', e => {
      const b = e.target.closest('[data-del-ri]');
      if (!b) return;
      const idx = Number(b.dataset.delRi);
      rows.splice(idx, 1); src.splice(idx, 1); renderEdTable();
    });
  }

  /* ===== FIND SBN MODAL ===== */
  async function openFindSbn() {
    let n = 1;
    if ((S.settings.workers || 1) > 1) {
      const v = prompt(`Đọc danh sách Xử lý công việc bằng Chrome của luồng nào? (1-${S.settings.workers})`, '1');
      if (!v) return;
      n = Math.max(1, Math.min(S.settings.workers, Number(v) || 1));
    }
    toast(`Đang đọc danh sách Xử lý công việc trên L${n}...`);
    const res = await api('/api/sbn/scan', { n });
    const matches = res.matches || [];
    const pick = {};
    for (const m of matches) { if (m.result === 'chắc' && m.sbn) pick[m.tb] = m.sbn; }

    openModal({
      title: `Dò số biên nhận (${res.total} hồ sơ · ${res.who || '?'})`,
      large: true,
      okText: 'Ghi số đã chọn',
      html: `
        <div style="margin-bottom:8px;display:flex;align-items:center;justify-content:space-between;gap:10px;">
          <span class="muted">Đã tự chọn các dòng khớp chắc chắn. Bạn có thể chọn ứng viên hoặc nhập tay 15 số rồi bấm Ghi.</span>
          <label style="font-size:12px;"><input type="checkbox" id="sbnWriteFile" ${res.can_file ? 'checked' : 'disabled'}> Ghi cả vào file Excel (ô trống)</label>
        </div>
        <table class="std-table">
          <thead><tr><th>TB</th><th>Họ tên</th><th>Kết quả</th><th>Số biên nhận chọn</th><th>Ghi chú</th></tr></thead>
          <tbody id="sbnTbody">${matches.map(m => `<tr>
            <td class="mono" style="font-weight:600;">${esc(m.tb)}</td>
            <td>${esc(m.names.join('; '))}</td>
            <td><span class="pill ${m.result === 'chắc' ? 'pill-ok' : 'pill-do'}">${esc(m.result)}</span></td>
            <td>
              <input type="text" class="mono sbn-inp" data-tb="${esc(m.tb)}" value="${esc(pick[m.tb] || '')}" placeholder="15 chữ số" style="width:155px;">
              ${m.cands.length ? `<select class="sbn-sel" data-tb="${esc(m.tb)}" style="max-width:220px;"><option value="">-- ứng viên (${m.cands.length}) --</option>${m.cands.map(x => `<option value="${esc(x.sbn)}">${esc(x.label)}</option>`).join('')}</select>` : ''}
            </td>
            <td class="muted">${esc(m.note)}</td>
          </tr>`).join('')}</tbody>
        </table>`,
      onOk: async () => {
        const finalPick = {};
        document.querySelectorAll('.sbn-inp').forEach(el => { const v = el.value.trim(); if (v) finalPick[el.dataset.tb] = v; });
        const toFile = document.getElementById('sbnWriteFile').checked;
        const d = await api('/api/sbn/apply', { pick: finalPick, to_file: toFile });
        applyFullState(d.state);
        toast(`Đã ghi ${Object.keys(finalPick).length} số biên nhận`, 'ok');
      }
    });
    document.getElementById('sbnTbody').addEventListener('change', e => {
      const sel = e.target.closest('.sbn-sel');
      if (!sel || !sel.value) return;
      const inp = document.querySelector(`.sbn-inp[data-tb="${CSS.escape(sel.dataset.tb)}"]`);
      if (inp) inp.value = sel.value;
    });
  }

  /* ===== RUN HERE MODAL ===== */
  async function openRunHere() {
    let n = 1;
    if ((S.settings.workers || 1) > 1) {
      const v = prompt(`Màn hình đang mở ở Chrome của luồng nào? (1-${S.settings.workers})`, '1');
      if (!v) return;
      n = Math.max(1, Math.min(S.settings.workers, Number(v) || 1));
    }
    toast(`Đang đọc màn hình Chrome L${n}...`);
    const d = await api('/api/run-here/detect', { n, selected_tb: S.selectedTb || '' });
    openModal({
      title: `Chạy ở màn hình đang mở (L${n} · TB ${d.tb})`,
      okText: S.settings.dry_run ? 'Chạy thử bước này' : 'CHẠY THẬT bước này',
      okClass: S.settings.dry_run ? 'btn-primary' : 'btn-danger',
      html: `<div style="white-space:pre-line;">${esc(d.summary)}</div>`,
      onOk: async () => {
        await api('/api/run-here/start', { payload: d.payload });
        toast(`Bắt đầu chạy TB ${d.tb} trên L${n}`, 'ok');
      }
    });
  }

  /* ===== IMPORT CHROME PROFILE MODAL ===== */
  async function openImportProfile(defaultN = 1) {
    const res = await api('/api/chrome/profiles-list');
    const list = res.profiles || [];
    if (!list.length) { toast('Không tìm thấy hồ sơ Chrome nào trên máy.', 'warn'); return; }
    openModal({
      title: 'Dùng hồ sơ Chrome có sẵn cho 1 luồng',
      okText: 'Chép sang luồng',
      html: `
        <p class="muted" style="margin-top:0;">Chép hồ sơ Chrome thường sang hồ sơ riêng của 1 luồng (chỉ đọc bản gốc, không chép mật khẩu đã lưu). Đóng hết cửa sổ Chrome trước khi chép.</p>
        <div class="field" style="margin-bottom:8px;"><label>Hồ sơ Chrome nguồn</label>
          <select id="impSrc">${list.map(p => `<option value="${esc(p.dir)}">${esc(p.name)} (${esc(p.dir)}${p.user ? ' - ' + esc(p.user) : ''})</option>`).join('')}</select>
        </div>
        <div class="field"><label>Chép vào luồng</label>
          <input type="number" id="impN" min="1" max="${S.settings.workers || 2}" value="${defaultN}" style="width:70px;" class="mono">
        </div>`,
      onOk: async () => {
        const src_dir = document.getElementById('impSrc').value;
        const n = Number(document.getElementById('impN').value) || 1;
        await api('/api/chrome/import-profile', { src_dir, n });
        toast(`Đang chép hồ sơ sang L${n}...`, 'info');
      }
    });
  }

  /* ===== RUN CLICK ===== */
  async function triggerRun(onlyList = null) {
    const simple = S.simple;
    async function submit(preview = '') {
      if (starting) return;
      starting = true;
      scheduleRender();
      try {
        return await api('/api/run', {only:onlyList, simple, confirm_real:!!preview, preview});
      } catch {
        // api() đã báo lỗi tại cửa sổ hiện tại.
        return null;
      } finally {
        starting = false;
        scheduleRender();
      }
    }
    const res = await submit();
    if (res?.need_confirm) {
      openModal({
        title: 'Xác nhận lưu trên VBDLIS',
        okText: 'Chạy thật',
        okClass: 'btn-danger',
        html: `<div style="white-space:pre-line;">${esc(res.summary)}</div>`,
        onOk: async () => { closeModal(); await submit(res.summary); return true; }
      });
    }
  }

  /* ===== EVENTS & BINDINGS ===== */
  document.getElementById('quickExcel').onclick = () => document.getElementById('btnPickExcel').click();
  document.getElementById('quickFolder').onclick = () => document.getElementById('btnPickDir').click();
  quickDir.oninput = () => {
    quickApply.hidden = quickDir.value.trim() === (S.settings.scan_dir || '');
    quickClear.hidden = !S.settings.scan_dir || !quickApply.hidden;
    scheduleRender();
  };
  quickClear.onclick = () => document.getElementById('btnClearDir').click();
  quickDir.onkeydown = event => { if (event.key === 'Enter') quickApply.click(); };
  quickApply.onclick = async () => {
    if (preparing) return;
    preparing = true;
    scheduleRender();
    try { await applyDirectory(); }
    catch { quickDir.focus(); }
    finally { preparing = false; scheduleRender(); }
  };
  document.querySelectorAll('.rail-item').forEach(b => b.addEventListener('click', () => switchView(b.dataset.view)));
  document.getElementById('btnTopChrome').addEventListener('click', () => switchView('luong'));
  document.getElementById('btnPickExcel').addEventListener('click', async () => {
    const d = await api('/api/dialog/open-excel', {});
    if (d.state) applyFullState(d.state);
  });
  document.getElementById('btnPickDir').addEventListener('click', async () => {
    const d = await api('/api/dialog/pick-dir', {});
    if (d.state) applyFullState(d.state);
  });
  document.getElementById('btnClearDir').addEventListener('click', async () => {
    const d = await api('/api/data/set-dir', { path: '' });
    if (d.state) applyFullState(d.state);
  });
  document.getElementById('btnReload').addEventListener('click', async () => {
    const d = await api('/api/data/reload', {});
    if (d.state) applyFullState(d.state);
    toast('Đã nạp lại và kiểm tra dữ liệu', 'ok');
  });
  document.getElementById('btnExport').addEventListener('click', async () => {
    const d = await api('/api/data/export', {});
    toast('Đã xuất: ' + d.path, 'ok');
  });
  document.getElementById('btnExportIssues').addEventListener('click', async () => {
    const d = await api('/api/data/export-issues', {});
    toast('Đã xuất lỗi: ' + d.path, 'ok');
  });
  document.getElementById('btnMakeSample').addEventListener('click', async () => {
    const d = await api('/api/dialog/make-sample', {});
    if (d.state) applyFullState(d.state);
    if (d.created?.length) toast('Đã tạo file mẫu và nạp mau_dung.xlsx', 'ok');
  });
  document.getElementById('btnNewData').addEventListener('click', async () => {
    const d = await api('/api/dialog/new-data', {});
    if (d.state) applyFullState(d.state);
  });
  document.getElementById('btnOpenDataDir').addEventListener('click', () => api('/api/open-path', { kind: 'data_dir' }));
  document.getElementById('btnOpenShots').addEventListener('click', () => api('/api/open-path', { kind: 'shots' }));
  for (const button of document.querySelectorAll('[data-captcha-folder]')) {
    button.onclick = async () => {
      button.disabled = true;
      try { await api('/api/open-path', { kind: 'captcha' }); }
      catch { /* api() hiển thị thông báo lỗi. */ }
      finally { button.disabled = false; }
    };
  }

  document.getElementById('btnModeDry').addEventListener('click', () => saveSettings({ dry_run: true }));
  document.getElementById('btnModeReal').addEventListener('click', () => saveSettings({ dry_run: false }));

  document.getElementById('btnRun').addEventListener('click', async () => {
    if (preparing || S.meta.running) return;
    if (S.simple) {
      preparing = true;
      scheduleRender();
      try {
        await prepareQuick();
        if (!S.meta.can_run) return;
        await runSelection();
      } catch {
        if (!quickApply.hidden) quickDir.focus();
        else if (!quickLeader.value) quickLeader.focus();
      } finally {
        preparing = false;
        scheduleRender();
      }
    } else await runSelection();
  });
  function runSelection() {
    const picked = [...S.checked];
    const hidden = picked.length - S.filtered.filter(h => S.checked.has(h.tb)).length;
    const filtered = S.filtered.length !== S.hoso.length;
    if (!hidden && (picked.length || !filtered)) return triggerRun(picked.length ? picked : null);
    const count = picked.length || S.hoso.length;
    const visible = S.filtered.map(h => h.tb);
    openModal({
      title: 'Phạm vi chạy',
      html: hidden ? 'Đã chọn ' + count + ' TB, trong đó có ' + hidden + ' TB đang bị ẩn bởi bộ lọc.'
        : 'Bộ lọc đang hiện ' + visible.length + ' trên ' + count + ' TB. Chỉ TB đủ điều kiện mới được xử lý.',
      okText: picked.length ? 'Chạy ' + count + ' TB đã chọn' : 'Chạy cả tệp',
      onOk: () => { closeModal(); triggerRun(picked.length ? picked : null); return true; }
    });
    if (!picked.length && visible.length) {
      const button = document.createElement('button');
      button.textContent = 'Chạy ' + visible.length + ' TB đang hiện';
      button.onclick = () => { closeModal(); triggerRun(visible); };
      document.getElementById('modalFoot').insertBefore(button, document.getElementById('modalFoot').lastChild);
    }
  }
  document.getElementById('btnPause').addEventListener('click', () => api('/api/pause', {}));
  document.getElementById('btnStop').addEventListener('click', () => api('/api/stop', {}));
  document.getElementById('btnRetryK').addEventListener('click', () => {
    const ks = S.hoso.filter(h => h.k_err).map(h => h.tb);
    if (ks.length) triggerRun(ks);
  });
  document.getElementById('btnEditData').addEventListener('click', () => openDataEditor(''));
  document.getElementById('btnFindSbn').addEventListener('click', openFindSbn);
  document.getElementById('btnRunHere').addEventListener('click', openRunHere);

  function clearFilters() {
    clearTimeout(searchTimer);
    S.search = '';
    S.filter = 'all';
    S.workerFilter = '';
    txtSearch.value = '';
    btnClearSearch.classList.remove('show');
  }
  document.getElementById('resetFilter').onclick = () => { clearFilters(); renderAll(true); };
  document.getElementById('clearChecks').onclick = () => { S.checked.clear(); renderAll(false); };
  document.getElementById('viewToggle').onclick = () => switchView(S.view === 'overview' ? 'hoso' : 'overview');
  document.getElementById('statSummary').onclick = () => {
    clearFilters();
    setInspector(false);
    overview.map.scrollTop = 0;
    switchView('overview');
  };
  document.getElementById('filterWorker').onchange = e => { S.workerFilter = e.target.value; renderAll(true); };

  // Search debounce 150ms
  let searchTimer = 0;
  const txtSearch = document.getElementById('txtSearch');
  const btnClearSearch = document.getElementById('btnClearSearch');
  txtSearch.addEventListener('input', () => {
    btnClearSearch.classList.toggle('show', txtSearch.value.length > 0);
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => { S.search = txtSearch.value; renderAll(true); }, 150);
  });
  btnClearSearch.addEventListener('click', () => { txtSearch.value = ''; S.search = ''; btnClearSearch.classList.remove('show'); renderAll(true); });

  document.getElementById('chipBar').addEventListener('click', e => {
    const b = e.target.closest('[data-chip]');
    if (!b) return;
    S.filter = b.dataset.chip;
    renderAll(true);
  });
  document.getElementById('issueChips').addEventListener('click', e => {
    const b = e.target.closest('[data-ichip]');
    if (!b) return;
    S.issuePage = 0;
    S.issueFilter = b.dataset.ichip;
    document.getElementById('issueScroll').scrollTop = 0;
    renderAll(false);
  });
  function pageIssues(delta) {
    S.issuePage += delta;
    document.getElementById('issueScroll').scrollTop = 0;
    renderAll();
  }
  document.getElementById('prevIssues').onclick = () => pageIssues(-1);
  document.getElementById('nextIssues').onclick = () => pageIssues(1);
  document.getElementById('issueTbody').addEventListener('dblclick', e => {
    const tr = e.target.closest('[data-jump-tb]');
    if (!tr) return;
    clearFilters();
    S.selectedTb = tr.dataset.jumpTb;
    S.inspectorSub = 'info';
    document.querySelectorAll('#insSubtabs button').forEach(x => x.classList.toggle('active', x.dataset.sub === 'info'));
    S.inspectorOpen = true;
    document.getElementById('workspace').classList.remove('no-inspector');
    switchView('hoso');
  });

  // Virtual table click & right-click
  elVRows.addEventListener('click', e => {
    const chk = e.target.closest('.row-chk');
    if (chk) {
      e.stopPropagation();
      if (S.meta.running) { e.preventDefault(); return; }
      if (chk.checked) S.checked.add(chk.dataset.tb); else S.checked.delete(chk.dataset.tb);
      scheduleRender();
      return;
    }
    const row = e.target.closest('.vrow');
    if (!row) return;
    S.selectedTb = row.dataset.tb;
    setInspector(true);
    renderVirtualRows();
    renderInspector();
  });

  const ctxMenu = document.getElementById('ctxMenu');
  elVRows.addEventListener('contextmenu', e => {
    const row = e.target.closest('.vrow');
    if (!row) return;
    e.preventDefault();
    const tb = row.dataset.tb;
    const h = S.byTb.get(tb);
    if (!h) return;
    S.selectedTb = tb;
    renderVirtualRows();
    renderInspector();
    const running = S.meta.running;
    const tgt = S.checked.has(tb) ? [...S.checked] : [tb];
    const who = tgt.length === 1 ? 'TB ' + tb : `${tgt.length} TB đã chọn`;
    ctxMenu.innerHTML = `
      <button data-act="run1" ${running || h.blocked ? 'disabled' : ''}>Chạy riêng TB ${esc(tb)}</button>
      <button data-act="edit" ${running ? 'disabled' : ''}>Sửa dữ liệu TB ${esc(tb)}</button>
      ${h.screenshot ? `<button data-act="shot">Mở ảnh chụp lỗi</button>` : ''}
      <div class="ctx-sep"></div>
      <button data-act="st:tn" ${running ? 'disabled' : ''}>Đặt ${esc(who)}: Đã tiếp nhận</button>
      <button data-act="st:ld" ${running ? 'disabled' : ''}>Đặt ${esc(who)}: Đã chuyển LĐ</button>
      <button data-act="st:xong" ${running ? 'disabled' : ''}>Đặt ${esc(who)}: Xong</button>
      <button data-act="st:hoan" ${running ? 'disabled' : ''}>Đặt ${esc(who)}: Tạm hoãn</button>
      ${h.bucket === 'kiemtay' ? `<div class="ctx-sep"></div>
        ${h.kt_target ? `<button data-act="kt:done" ${running ? 'disabled' : ''}>Đã kiểm tay - đánh dấu ${esc(h.kt_target)}</button>` : ''}
        <button data-act="kt:rerun" ${running ? 'disabled' : ''}>Mở khóa - cho chạy lại từ đầu giai đoạn</button>` : ''}
      <div class="ctx-sep"></div>
      <button data-act="del" ${running ? 'disabled' : ''} style="color:var(--danger);">Xóa TB ${esc(tb)} khỏi file</button>`;
    if (vietYen) {
      ctxMenu.querySelectorAll('[data-act="del"],[data-act="st:hoan"],[data-act="edit"]').forEach(el => el.remove());
    }
    ctxMenu.style.left = Math.min(e.clientX, window.innerWidth - 235) + 'px';
    ctxMenu.style.top = Math.min(e.clientY, window.innerHeight - 250) + 'px';
    ctxMenu.classList.add('show');
    ctxMenu.dataset.tb = tb;
  });

  ctxMenu.addEventListener('click', async e => {
    const b = e.target.closest('[data-act]');
    if (!b) return;
    const tb = ctxMenu.dataset.tb;
    const h = S.byTb.get(tb);
    ctxMenu.classList.remove('show');
    if (!h) return;
    const act = b.dataset.act;
    const tgt = S.checked.has(tb) ? [...S.checked] : [tb];
    if (act === 'run1') triggerRun([tb]);
    else if (act === 'edit') openDataEditor(tb);
    else if (act === 'shot') api('/api/open-path', { path: h.screenshot });
    else if (act.startsWith('st:')) {
      const d = await api('/api/tb/status', { tbs: tgt, key: act.slice(3) });
      if (d.state) applyFullState(d.state);
    } else if (act.startsWith('kt:')) {
      const d = await api('/api/tb/kiemtay', { tb, action: act.slice(3) });
      if (d.state) applyFullState(d.state);
    } else if (act === 'del') {
      openModal({
        title: 'Xóa TB ' + tb,
        html: `Xóa toàn bộ dòng của TB <strong>${esc(tb)}</strong> khỏi file dữ liệu? Bản cũ được sao lưu tự động.`,
        okText: 'Xóa TB',
        okClass: 'btn-danger',
        onOk: async () => {
          const d = await api('/api/editor/delete-tb', { tb });
          if (d.state) applyFullState(d.state);
          toast('Đã xóa TB ' + tb, 'ok');
        }
      });
    }
  });
  document.addEventListener('click', () => ctxMenu.classList.remove('show'));

  document.getElementById('chkAll').addEventListener('change', e => {
    if (e.target.checked) S.filtered.forEach(h => S.checked.add(h.tb));
    else S.filtered.forEach(h => S.checked.delete(h.tb));
    scheduleRender();
  });

  // Inspector actions
  function setInspector(open) {
    S.inspectorOpen = open;
    document.getElementById('workspace').classList.toggle('no-inspector', !open);
    if (open) renderInspector();
    if (S.view === 'overview') overview.draw(open);
    else if (open) revealSelection();
  }
  document.getElementById('btnToggleInspector').addEventListener('click', () => setInspector(!S.inspectorOpen));
  document.getElementById('btnCloseIns').addEventListener('click', () => setInspector(false));

  function revealSelection() {
    if (S.view === 'overview') return overview.draw(true);
    const i = S.filtered.findIndex(h => h.tb === S.selectedTb);
    if (i < 0) return;
    const top = i * ROW_H;
    if (top < elVScroll.scrollTop || top + ROW_H > elVScroll.scrollTop + elVScroll.clientHeight)
      elVScroll.scrollTop = Math.max(0, top - ROW_H * 3);
    renderVirtualRows();
  }

  function moveSel(delta) {
    if (!S.filtered.length) return;
    const idx = S.filtered.findIndex(h => h.tb === S.selectedTb);
    const next = Math.max(0, Math.min(S.filtered.length - 1, Math.max(0, idx) + delta));
    S.selectedTb = S.filtered[next].tb;
    revealSelection();
    renderInspector();
  }
  document.getElementById('btnPrevTb').addEventListener('click', () => moveSel(-1));
  document.getElementById('btnNextTb').addEventListener('click', () => moveSel(1));
  document.getElementById('btnNextTodo').addEventListener('click', () => {
    const idx = S.filtered.findIndex(h => h.tb === S.selectedTb);
    for (let k = 1; k <= S.filtered.length; k++) {
      const i = (idx + k) % S.filtered.length;
      const h = S.filtered[i];
      if (!h.blocked && (h.bucket === 'chua' || h.bucket === 'do')) {
        S.selectedTb = h.tb;
        revealSelection();
        renderInspector();
        return;
      }
    }
  });
  document.getElementById('insSubtabs').addEventListener('click', e => {
    const b = e.target.closest('[data-sub]');
    if (!b) return;
    S.inspectorSub = b.dataset.sub;
    document.querySelectorAll('#insSubtabs button').forEach(x => x.classList.toggle('active', x === b));
    renderInspector();
  });
  document.getElementById('insSubContent').addEventListener('click', e => {
    const b = e.target.closest('[data-open-path]');
    if (b) api('/api/open-path', { path: b.dataset.openPath });
  });
  document.getElementById('selTbStatus').addEventListener('change', async e => {
    const tb = S.selectedTb;
    const key = e.target.value;
    if (!tb) return;
    if (key === 'redo') {
      openModal({
        title: 'Làm lại từ Tiếp nhận',
        html: `Xóa tiến độ đã lưu của TB <strong>${esc(tb)}</strong> để chạy lại từ Tiếp nhận? Chỉ làm khi hồ sơ chưa có trên VBDLIS.`,
        okText: 'Xóa lịch sử TB này',
        okClass: 'btn-danger',
        onOk: async () => { const d = await api('/api/tb/status', { tbs: [tb], key }); if (d.state) applyFullState(d.state); }
      });
      renderInspector();
      return;
    }
    const d = await api('/api/tb/status', { tbs: [tb], key });
    if (d.state) applyFullState(d.state);
  });

  // Workers actions
  function allNs() { return S.workers.map(w => w.n); }
  document.getElementById('btnWMinus').addEventListener('click', () => saveSettings({ workers: Math.max(1, (S.settings.workers || 2) - 1) }));
  document.getElementById('btnWPlus').addEventListener('click', () => saveSettings({ workers: Math.min(32, (S.settings.workers || 2) + 1) }));
  document.getElementById('inpWorkers').addEventListener('change', e => saveSettings({ workers: Math.max(1, Math.min(32, Number(e.target.value) || 1)) }));
  document.getElementById('inpChiLuong').addEventListener('change', e => saveSettings({ chi_luong: e.target.value.trim() }));
  document.querySelectorAll('input[name="loginMode"]').forEach(r => r.addEventListener('change', e => saveSettings({ login_mode: e.target.value })));
  document.getElementById('chkHud').addEventListener('change', e => api('/api/chrome/hud', { enabled: e.target.checked }));
  document.getElementById('btnOpenAllChrome').addEventListener('click', () => api('/api/chrome/open', { ns: allNs() }));
  document.getElementById('btnCheckAllChrome').addEventListener('click', () => api('/api/chrome/check', { ns: allNs() }));
  document.getElementById('btnArrangeGrid').addEventListener('click', () => api('/api/chrome/arrange', { how: 'grid', ns: allNs() }));
  document.getElementById('btnArrangeRight').addEventListener('click', () => api('/api/chrome/arrange', { how: 'right', ns: allNs() }));
  document.getElementById('btnHideAllChrome').addEventListener('click', () => api('/api/chrome/visibility', { ns: allNs(), hide: true }));
  document.getElementById('btnShowAllChrome').addEventListener('click', () => api('/api/chrome/visibility', { ns: allNs(), hide: false }));
  document.getElementById('btnCloseAllChrome').addEventListener('click', () => api('/api/chrome/close', { ns: allNs() }));
  document.getElementById('btnImportProfile').addEventListener('click', () => openImportProfile(1));
  document.getElementById('btnPickProfilesDir').addEventListener('click', async () => {
    const d = await api('/api/dialog/pick-profiles', {});
    if (d.state) applyFullState(d.state);
  });
  document.getElementById('btnOpenProfilesDir').addEventListener('click', () => api('/api/open-path', { kind: 'profiles' }));

  document.getElementById('btnAlStep1').addEventListener('click', async () => {
    const password = document.getElementById('alPass').value;
    if (!password) { toast('Gõ mật khẩu VBDLIS trước.', 'warn'); return; }
    await api('/api/chrome/autologin', {
      ns: allNs(),
      user: document.getElementById('alUser').value.trim(),
      password,
      remember: document.getElementById('alRem').checked,
      skip_ok: document.getElementById('alSkipOk').checked,
      code: document.getElementById('alOtp').value.replace(/\D/g, '')
    });
    toast('Đã bắt đầu tự động đăng nhập các luồng.', 'info');
  });
  document.getElementById('btnAlStep2').addEventListener('click', async () => {
    const code = document.getElementById('alOtp').value.replace(/\D/g, '');
    if (code.length < 6 || code.length > 8) { toast('Gõ mã OTP 6 chữ số.', 'warn'); return; }
    const r = await api('/api/chrome/autologin-otp', { code, remember: document.getElementById('alRem').checked });
    document.getElementById('alOtp').value = '';
    toast(r.count ? `Đã gửi mã OTP cho ${r.count} luồng` : 'Đã giữ mã OTP 45 giây cho luồng tới sau', 'info');
  });

  document.getElementById('workerTbody').addEventListener('click', async e => {
    const b = e.target.closest('[data-wact]');
    if (!b) return;
    const n = Number(b.dataset.wn);
    const w = S.workers.find(x => x.n === n);
    const act = b.dataset.wact;
    if (act === 'open') await api('/api/chrome/open', { ns: [n] });
    else if (act === 'check') await api('/api/chrome/check', { ns: [n] });
    else if (act === 'hide') await api('/api/chrome/visibility', { ns: [n], hide: !(w && w.hidden) });
    else if (act === 'close') await api('/api/chrome/close', { ns: [n] });
    else if (act === 'reset') {
      openModal({
        title: `Xóa dữ liệu phiên Chrome L${n}`,
        html: `Xóa toàn bộ cookie / phiên đăng nhập của luồng <strong>L${n}</strong>? Cửa sổ Chrome luồng đó phải đã đóng.`,
        okText: 'Xóa phiên',
        okClass: 'btn-danger',
        onOk: async () => { await api('/api/chrome/reset-profile', { ns: [n] }); }
      });
    }
  });

  // Settings buttons
  document.getElementById('forgetSwitch').onclick = () => openModal({
    title: 'Quên mật khẩu của ' + S.meta.area + '?',
    html: 'Các cửa sổ Chrome vẫn giữ phiên hiện tại. Bạn cần nhập lại mật khẩu nếu muốn tự đổi tài khoản.',
    okText: 'Quên mật khẩu', okClass: 'btn-danger',
    onOk: () => saveSettings({switch_forget: true})
  });
  document.getElementById('btnSaveSettings').addEventListener('click', () => saveSettings());
  document.getElementById('btnCfgPickChrome').addEventListener('click', async () => {
    const d = await api('/api/dialog/pick-exe', { key: 'chrome_path' });
    if (d.path) document.getElementById('cfg_chrome_path').value = d.path;
  });
  document.getElementById('btnCfgPickDriver').addEventListener('click', async () => {
    const d = await api('/api/dialog/pick-exe', { key: 'chromedriver_path' });
    if (d.path) document.getElementById('cfg_chromedriver_path').value = d.path;
  });
  document.getElementById('btnForgetState').addEventListener('click', () => {
    openModal({
      title: 'Quên tiến độ file hiện tại',
      html: 'Xóa toàn bộ tiến độ đã lưu của file Excel đang nạp? Các TB đã nhập trên VBDLIS sẽ bị coi là chưa chạy.',
      okText: 'Quên tiến độ',
      okClass: 'btn-danger',
      onOk: async () => { const d = await api('/api/data/forget-state', {}); if (d.state) applyFullState(d.state); toast('Đã xóa tiến độ lưu trữ.', 'ok'); }
    });
  });

  // Wall events
  document.getElementById('selWallWorkers').addEventListener('change', e => saveSettings({ workers: Number(e.target.value) || 4 }));
  document.getElementById('selWallCols').addEventListener('change', e => { wallColsPref = Number(e.target.value) || 0; renderWall(); });
  document.getElementById('btnWallPeek').addEventListener('click', () => doWallPeek());
  document.getElementById('btnWallSnap').addEventListener('click', () => doWallSnap());
  document.getElementById('chkWallAutoSnap').addEventListener('change', syncWallAutoTimer);
  document.getElementById('chkWallShowImg').addEventListener('change', e => { wallShowImg = e.target.checked; renderWall(); });
  document.getElementById('btnWallHideAll').addEventListener('click', () => api('/api/chrome/visibility', { ns: allNs(), hide: true }));
  document.getElementById('btnWallOpenAll').addEventListener('click', () => api('/api/chrome/open', { ns: allNs() }));
  document.getElementById('btnWallCheckAll').addEventListener('click', () => api('/api/chrome/check', { ns: allNs() }));
  document.getElementById('btnWallArrange').addEventListener('click', () => api('/api/chrome/arrange', { how: 'grid', ns: allNs() }));
  document.getElementById('btnWallShowIssue').addEventListener('click', () => {
    const ns = S.workers.filter(w => w.run_state === 'lỗi' || w.run_state === 'captcha' || ['err', 'otp', 'login', 'tabs', 'reauth', 'unconfigured', 'switch_failed', 'challenge'].includes(w.sess_state)).map(w => w.n);
    if (!ns.length) { toast('Không có luồng nào đang lỗi hay chờ CAPTCHA/OTP.', 'info'); return; }
    api('/api/chrome/visibility', { ns, hide: false });
  });
  document.getElementById('btnWallToggleLogin').addEventListener('click', () => {
    const box = document.getElementById('wallLoginBox');
    box.classList.toggle('show');
    if (box.classList.contains('show') && !document.getElementById('walUser').value && S.settings.tai_khoan) {
      document.getElementById('walUser').value = S.settings.tai_khoan;
    }
  });
  document.getElementById('btnWalStep1').addEventListener('click', async () => {
    const password = document.getElementById('walPass').value;
    if (!password) { toast('Gõ mật khẩu VBDLIS trước.', 'warn'); return; }
    await api('/api/chrome/autologin', {
      ns: allNs(), user: document.getElementById('walUser').value.trim(), password,
      remember: document.getElementById('walRem').checked, skip_ok: document.getElementById('walSkip').checked,
      code: document.getElementById('walOtp').value.replace(/\D/g, '')
    });
    toast('Đang tự động đăng nhập các luồng...', 'info');
  });
  document.getElementById('btnWalStep2').addEventListener('click', async () => {
    const code = document.getElementById('walOtp').value.replace(/\D/g, '');
    if (code.length < 6 || code.length > 8) { toast('Gõ mã OTP 6 chữ số.', 'warn'); return; }
    const r = await api('/api/chrome/autologin-otp', { code, remember: document.getElementById('walRem').checked });
    document.getElementById('walOtp').value = '';
    toast(r.count ? `Đã gửi mã OTP cho ${r.count} luồng` : 'Đã giữ mã OTP 45 giây cho luồng tới sau', 'info');
  });
  document.getElementById('wallGrid').addEventListener('click', e => {
    const b = e.target.closest('[data-wall-act]');
    if (!b) return;
    e.stopPropagation();
    const n = Number(b.dataset.wn);
    const act = b.dataset.wallAct;
    if (act === 'show') api('/api/chrome/visibility', { ns: [n], hide: false });
    else if (act === 'hide') api('/api/chrome/visibility', { ns: [n], hide: true });
    else if (act === 'snap') doWallSnap([n]);
  });
  document.getElementById('wallGrid').addEventListener('dblclick', e => {
    const tile = e.target.closest('.wtile');
    if (!tile || e.target.closest('button')) return;
    const n = Number(tile.dataset.wn);
    api('/api/chrome/visibility', { ns: [n], hide: false });
    toast(`Đã đưa cửa sổ Chrome L${n} lên trước`, 'info');
  });

  // Bottom drawer
  function setDrawer(open) {
    S.drawerOpen = open;
    document.getElementById('drawer').classList.toggle('open', open);
    document.getElementById('icDrawerArrow').innerHTML = `<use href="#ic-chev-${open ? 'd' : 'u'}"/>`;
    renderAll(false);
  }
  document.getElementById('btnDrawerToggle').addEventListener('click', () => setDrawer(!S.drawerOpen));
  document.querySelectorAll('[data-logtab]').forEach(b => b.addEventListener('click', () => {
    S.logTab = b.dataset.logtab;
    document.querySelectorAll('[data-logtab]').forEach(x => x.classList.toggle('active', x === b));
    if (!S.drawerOpen) setDrawer(true); else renderAll(false);
  }));

  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') {
      if (modalBg.classList.contains('show')) closeModal();
      else if (ctxMenu.classList.contains('show')) ctxMenu.classList.remove('show');
      else if (isDataView()) setInspector(false);
      return;
    }
    if (modalBg.classList.contains('show')) return;
    if (S.view === 'overview' && e.target.closest('.tb-tile')) {
      const delta = {ArrowLeft:-1, ArrowRight:1, ArrowUp:-overview.cols, ArrowDown:overview.cols}[e.key];
      if (delta) {
        e.preventDefault();
        S.selectedTb = e.target.closest('.tb-tile').dataset.tb;
        moveSel(delta);
        overview.rows.querySelector('[data-tb="' + CSS.escape(S.selectedTb) + '"]')?.focus();
      }
      return;
    }
    if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT' || e.target.tagName === 'TEXTAREA') return;
    if (e.key === 'ArrowDown' && S.view === 'hoso') { e.preventDefault(); moveSel(1); }
    if (e.key === 'ArrowUp' && S.view === 'hoso') { e.preventDefault(); moveSel(-1); }
  });

  /* ===== SSE CONNECTION ===== */
  let sseFails = 0;
  let sseLost = null;
  function connectSSE() {
    const es = new EventSource(prefix + '/api/events?token=' + encodeURIComponent(TOKEN));
    es.onopen = () => {
      sseFails = 0;
      sseLost?.remove();
      sseLost = null;
      loadFullState();
    };
    es.onmessage = ev => {
      try { applyPatch(JSON.parse(ev.data)); } catch (err) {}
    };
    es.onerror = () => {
      es.close();
      sseFails += 1;
      // Mất kết nối liên tục: báo một lần, giữ thông báo, thử lại thưa dần.
      if (sseFails === 4 && !sseLost) {
        sseLost = toast('Mất kết nối với VBDLIS trên máy - số liệu trên màn hình có thể đã cũ. Nếu không tự nối lại, hãy đóng và mở lại VBDLIS.', 'err', 0);
      }
      setTimeout(connectSSE, Math.min(10000, 1500 * sseFails));
    };
  }

  document.getElementById('welcomePick').onclick = () => document.getElementById('btnPickExcel').click();
  document.getElementById('welcomeSample').onclick = () => document.getElementById('btnMakeSample').click();
  document.getElementById('reviewLogin').onclick = async event => {
    const action = event.currentTarget.dataset.action;
    if (action === 'setup') {
      switchView('caidat');
      document.getElementById(S.settings.tai_khoan ? 'switchPassword' : 'cfg_tai_khoan').focus();
    } else if (action === 'switch') {
      await api('/api/chrome/switch', {});
    } else {
      switchView('luong');
      if (action === 'verify') {
        const ns = S.workers.filter(w => ['otp', 'challenge'].includes(w.sess_state)).map(w => w.n);
        if (ns.length) await api('/api/chrome/visibility', { ns, hide: false });
      }
    }
  };
  const columns = ['', 'tb', 'sbn', 'done_steps', 'status_label', 'step', 'worker', 'problem', 'finished_at'];
  const headings = document.querySelectorAll('.vtable-head > div');
  headings.forEach((cell, index) => {
    const key = columns[index];
    if (!key) return;
    cell.tabIndex = 0;
    cell.setAttribute('role', 'columnheader');
    cell.onclick = () => {
      sortSign = sortKey === key ? -sortSign : 1;
      sortKey = key;
      headings.forEach(h => h.removeAttribute('aria-sort'));
      cell.setAttribute('aria-sort', sortSign === 1 ? 'ascending' : 'descending');
      renderAll(true);
    };
    cell.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') cell.click(); };
  });
  if (vietYen) {
    for (const id of ['btnEditData', 'btnNewData', 'btnFindSbn', 'btnRunHere', 'btnImportProfile']) {
      document.getElementById(id).hidden = true;
    }
    document.getElementById('inpChiLuong').disabled = true;
    for (const option of document.querySelectorAll('#selTbStatus option[value=hoan]')) option.remove();
  }
  window.addEventListener('message', event => {
    if (event.origin !== location.origin || event.source !== parent || event.data?.type !== 'area') return;
    const changed = active !== event.data.active;
    active = event.data.active;
    if (S.simple === event.data.advanced) setSimple(!event.data.advanced);
    if (changed) syncWallAutoTimer();
    document.documentElement.dataset.theme = event.data.theme;
    if (active) {
      scheduleRender();
    } else {
      clearWall();
      for (const input of document.querySelectorAll('input[type=password],#walOtp,#alOtp')) input.value = '';
    }
  });
  window.addEventListener('resize', scheduleRender);
  setSimple(true);
  connectSSE();
})();
