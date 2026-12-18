'use strict';

// Mỗi TB thuộc đúng một nhóm. Cảnh báo và lỗi đầu vào vẫn được đếm riêng trong Kiểm tra dữ liệu.
const TB_PHASES = {
  chua: ['Chưa chạy', 'Chưa chạy'], cho: ['Đang chờ', 'Chờ'], dang: ['Đang chạy', 'Chạy'],
  captcha: ['Chờ xác thực', 'Xác thực'],
  do: ['Đã tiếp nhận', 'Nhận'], ld: ['Đã chuyển lãnh đạo', 'LĐ'],
  thu: ['Đã chạy thử', 'Thử'], xong: ['Hoàn tất', 'Xong'],
  excel: ['Lỗi dữ liệu', 'Dữ liệu'], chay: ['Lỗi chạy', 'Lỗi'], kiemtay: ['Cần kiểm tra', 'Kiểm'],
  hoan: ['Tạm hoãn', 'Hoãn']
};

class TbOverview {
  constructor(state, vietYen, choose) {
    this.state = state;
    this.map = document.getElementById('tbMap');
    this.rows = document.getElementById('mapRows');
    this.space = document.getElementById('mapSpace');
    this.worker = document.getElementById('filterWorker');
    this.summary = document.getElementById('tbSummary');
    this.filters = document.getElementById('chipBar');
    this.segments = new Map();
    this.chips = new Map();
    for (const [key, [name]] of Object.entries({all:['Tất cả'], ...TB_PHASES})) {
      if (vietYen && key === 'hoan') continue;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'chip';
      btn.dataset.chip = key;
      btn.dataset.phase = key;
      btn.append(name, document.createElement('b'));
      this.filters.append(btn);
      this.chips.set(key, btn);
      if (key === 'all') continue;
      const part = document.createElement('span');
      part.dataset.phase = key;
      document.getElementById('distribution').append(part);
      this.segments.set(key, part);
    }
    this.rows.addEventListener('click', e => {
      const item = e.target.closest('.tb-tile');
      if (item) choose(item.dataset.tb);
    });
    this.map.addEventListener('scroll', () => this.schedule(), {passive:true});
    new ResizeObserver(() => this.schedule()).observe(this.map);
  }

  metrics() {
    const s = this.state;
    const c = {all:s.hoso.length, blocked:0, kErr:0, blockIssues:0, warnIssues:0, fixIssues:0};
    for (const key in TB_PHASES) c[key] = 0;
    const q = s.search.trim().toLocaleLowerCase('vi');
    const issues = list => {
      for (const issue of list) {
        if (issue.level === 'BLOCK') c.blockIssues++;
        else if (issue.level === 'WARN') c.warnIssues++;
        else if (issue.level === 'FIX') c.fixIssues++;
      }
    };
    issues(s.fileIssues);
    const workers = new Set(s.workers.map(w => 'L' + w.n));
    const filtered = [];
    for (const h of s.hoso) {
      c[h.phase]++;
      if (h.blocked) c.blocked++;
      if (h.k_err) c.kErr++;
      if (h.worker) workers.add(h.worker);
      issues(h.issues);
      if (s.filter !== 'all' && h.phase !== s.filter) continue;
      if (s.workerFilter && s.workerFilter !== (h.worker || 'unassigned')) continue;
      if (q && !h._hay.includes(q)) continue;
      filtered.push(h);
    }
    if (s.workerFilter && s.workerFilter !== 'unassigned') workers.add(s.workerFilter);
    const choices = [...workers].sort((a,b) => Number(a.slice(1)) - Number(b.slice(1)));
    if (this.worker.dataset.options !== choices.join()) {
      this.worker.dataset.options = choices.join();
      this.worker.replaceChildren(new Option('Mọi luồng', ''), new Option('Chưa có luồng', 'unassigned'),
        ...choices.map(w => new Option(w, w)));
    }
    this.worker.value = s.workerFilter;
    s.filtered = filtered;
    c.attention = c.excel + c.chay + c.kiemtay + c.captcha;
    return c;
  }

  render(c, reset) {
    const s = this.state;
    const grid = s.view === 'overview';
    this.map.hidden = !grid || !s.meta.excel_path;
    document.getElementById('tbTable').hidden = grid;
    document.getElementById('viewToggle').lastElementChild.textContent = grid ? 'Bảng hồ sơ' : 'Tổng quan TB';
    document.querySelector('#viewToggle use').setAttribute('href', grid ? '#ic-table' : '#ic-overview');
    this.summary.hidden = !c.all;
    const nav = document.getElementById('navAttention');
    nav.hidden = !c.attention;
    nav.textContent = c.attention;
    nav.title = c.attention + ' TB lỗi, cần kiểm tra hoặc chờ xác thực';
    if (!c.all) {
      this.rows.replaceChildren();
      this.space.style.height = '0px';
      document.getElementById('mapEmpty').hidden = false;
      document.getElementById('mapEmpty').textContent = 'Tệp chưa có TB. Hãy kiểm tra lại tệp Excel.';
      return;
    }
    document.getElementById('mapEmpty').textContent = 'Không có TB khớp bộ lọc.';
    document.getElementById('summaryCount').textContent = c.all.toLocaleString('vi') + ' TB';
    const pct = Math.floor(100 * c.xong / c.all);
    // Chạy thử không tính là hoàn tất; ghi kèm để khỏi tưởng lượt vừa rồi không làm gì.
    document.getElementById('summaryDone').textContent = c.xong + ' / ' + c.all + ' hoàn tất · ' + pct + '%' +
      (c.thu ? ' · ' + c.thu + ' đã chạy thử' : '');
    const single = Object.keys(TB_PHASES).find(key => c[key] === c.all);
    this.filters.hidden = s.simple && !!single && s.filter === 'all';
    if (s.simple) {
      const [done, total] = Array.isArray(s.meta.prog) ? s.meta.prog : [0, 0];
      let status = single ? TB_PHASES[single][0] : c.xong + ' TB hoàn tất';
      if (s.meta.running && total) {
        status = (s.meta.paused ? 'Tạm dừng' : 'Đã xử lý') + ' ' + done + '/' + total + ' · ' + Math.floor(100 * done / total) + '%';
      } else if (single === 'chua' && s.settings.scan_dir) {
        status = 'Tìm thấy ' + s.meta.scan_matched + '/' + c.all + ' thư mục TB';
      } else if (single === 'thu') {
        status = 'Đã chạy thử · Chưa lưu lên VBDLIS';
      } else if (total) {
        status = (s.settings.mode === 'demo' ? 'Mô phỏng' : 'Đã xử lý') + ' ' + done + '/' + total + ' TB';
      }
      document.getElementById('summaryDone').textContent = status;
    }
    for (const [key, chip] of this.chips) {
      chip.hidden = !c[key] && s.filter !== key && (s.simple || ['cho','thu','hoan','ld','do','captcha'].includes(key));
      chip.classList.toggle('active', s.filter === key);
      chip.setAttribute('aria-pressed', String(s.filter === key));
      chip.lastElementChild.textContent = c[key];
      const part = this.segments.get(key);
      if (part) {
        part.hidden = !c[key];
        part.style.flex = String(c[key]);
        part.title = TB_PHASES[key][0] + ' · ' + c[key] + ' TB';
      }
    }
    const resetBtn = document.getElementById('resetFilter');
    resetBtn.hidden = !(s.workerFilter || s.filter !== 'all' || s.search);
    resetBtn.textContent = s.filtered.length + '/' + c.all + ' TB · Bỏ lọc';
    const clear = document.getElementById('clearChecks');
    const hidden = s.checked.size ? s.checked.size - s.filtered.filter(h => s.checked.has(h.tb)).length : 0;
    clear.hidden = !s.checked.size;
    clear.textContent = 'Bỏ chọn ' + s.checked.size + (hidden ? ' (' + hidden + ' ẩn)' : '');
    clear.classList.toggle('has-hidden', !!hidden);
    clear.disabled = !!s.meta.running;
    if (reset) this.map.scrollTop = 0;
    if (grid) this.draw();
  }

  schedule() {
    if (this.frame) return;
    this.frame = requestAnimationFrame(() => { this.frame = 0; this.draw(); });
  }

  // Chỉ dựng các hàng trong khung nhìn. Số ô mỗi hàng phụ thuộc kích thước thật sau khi mở Chi tiết.
  draw(reveal = false) {
    const s = this.state, list = s.filtered;
    if (this.map.hidden || !this.map.clientWidth) return;
    const width = this.space.clientWidth;
    const height = this.map.clientHeight - 24;
    const minPitch = 50;
    const fitRows = Math.max(1, Math.floor((height + 6) / minPitch));
    const preferred = Math.ceil(list.length / fitRows);
    const cols = Math.max(1, Math.min(Math.floor((width + 6) / 72),
      Math.max(Math.floor((width + 6) / 116), preferred)));
    const rows = Math.ceil(list.length / cols);
    const pitch = Math.max(minPitch, Math.min(66, Math.floor((height + 6) / Math.max(1, rows))));
    this.cols = cols;
    this.space.style.height = Math.max(0, rows * pitch - 6) + 'px';
    this.rows.style.gridTemplateColumns = 'repeat(' + cols + ',minmax(0,1fr))';
    this.rows.style.gridAutoRows = (pitch - 6) + 'px';
    if (reveal) {
      const index = list.findIndex(h => h.tb === s.selectedTb);
      const top = Math.floor(index / cols) * pitch;
      if (index >= 0 && (top < this.map.scrollTop || top + pitch > this.map.scrollTop + height))
        this.map.scrollTop = Math.max(0, top - pitch);
    }
    const first = Math.max(0, Math.floor(this.map.scrollTop / pitch) - 2);
    const end = Math.min(list.length, (first + Math.ceil(this.map.clientHeight / pitch) + 4) * cols);
    this.rows.style.transform = 'translateY(' + first * pitch + 'px)';
    document.getElementById('mapEmpty').hidden = !!list.length;
    let j = 0;
    for (let i = first * cols; i < end; i++, j++) {
      const h = list[i];
      let btn = this.rows.children[j];
      if (!btn) {
        btn = document.createElement('button');
        btn.className = 'tb-tile';
        btn.append(document.createElement('b'), document.createElement('span'));
        this.rows.append(btn);
      }
      const short = s.simple ? ({ld:'Chuyển LĐ', do:'Đã nhận', thu:'Đã thử', dang:'Đang chạy',
        captcha:width / cols >= 94 ? 'Chờ xác thực' : 'Xác thực',
        excel:'Lỗi tệp', kiemtay:'Kiểm tra'}[h.phase] || TB_PHASES[h.phase][1]) :
        (h.worker ? h.worker + ' · ' : '') + TB_PHASES[h.phase][1];
      // Chấm cam ở góc = có cảnh báo (không chặn chạy); rê chuột để đọc.
      const warn = h.phase !== 'excel' && h.issues?.find(i => i.level === 'WARN');
      // h.problem thường đã chứa chính câu cảnh báo đó (vd «P09 - …») – không ghi lặp.
      const warnText = warn && !String(h.problem || '').includes(warn.message) && 'Cảnh báo: ' + warn.message;
      const detail = ['TB ' + h.tb, h.status_label, h.worker, h.step, h.problem, warnText]
        .filter(Boolean).join(' · ');
      if (btn.dataset.tb !== h.tb) {
        btn.dataset.tb = h.tb;
        btn.firstElementChild.textContent = h.tb;
      }
      if (btn.dataset.phase !== h.phase) btn.dataset.phase = h.phase;
      if (btn.lastElementChild.textContent !== short) btn.lastElementChild.textContent = short;
      if (btn.title !== detail) {
        btn.title = detail;
        btn.setAttribute('aria-label', detail);
      }
      btn.classList.toggle('selected', s.inspectorOpen && s.selectedTb === h.tb);
      btn.classList.toggle('checked', s.checked.has(h.tb));
      btn.classList.toggle('has-warn', !!warn);
    }
    while (this.rows.childElementCount > j) this.rows.lastElementChild.remove();
  }
}
