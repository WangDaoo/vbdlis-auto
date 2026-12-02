# Mã nguồn tham chiếu – trích nguyên văn từ HOANGGLEEE/ThucTap (commit aca5f78)

Trích để tra cứu khi cần chỉnh tiện ích hoặc làm lại logic. Không có dữ liệu cá nhân.

## 1. filler.js – cấu hình cửa sổ Chủ sử dụng (chu), Thửa đất (thua), Nhập đơn đăng ký (donDK) – dòng 54–140
```js
    chu: {
      scope: 'modal',
      expect: /^((thong tin|them|moi|cap nhat|sua|chi tiet) )*(ca nhan|chu su dung|nguoi su dung|chu so huu)\b/,
      keyLabels: ['Họ tên chủ', 'Họ và tên'],
      fields: [
        { key: 'loaiDoiTuong', name: 'Loại đối tượng', labels: ['Loại đối tượng'], kind: 'select', optional: true, exact: true },
        { key: 'danToc', name: 'Dân tộc', labels: ['Dân tộc'], kind: 'select', optional: true, exact: true },
        { key: 'quocTich', name: 'Quốc tịch 1', labels: ['Quốc tịch 1', 'Quốc tịch'], kind: 'select', optional: true, exact: true },
        { key: 'loaiGiayTo', name: 'Loại giấy tờ', labels: ['Loại giấy tờ'], kind: 'select', exact: true },
        { key: 'hoTen', name: 'Họ tên chủ', labels: ['Họ tên chủ', 'Họ tên', 'Họ và tên'], kind: 'text' },
        { key: 'ngaySinh', name: 'Ngày sinh', labels: ['Ngày sinh'], kind: 'text', force: true, widget: true },
        { key: 'namSinh', name: 'Năm sinh', labels: ['Năm sinh'], kind: 'text', force: true },
        { key: 'gioiTinhNam', name: 'Giới tính (ô Nam)', labels: ['Giới tính'], kind: 'checkbox', checkText: 'nam' },
        { key: 'soGiayTo', name: 'Số giấy tờ', labels: ['Số giấy tờ'], kind: 'text' },
        { key: 'noiCap', name: 'Nơi cấp', labels: ['Nơi cấp'], kind: 'any', exact: true },
        { key: 'diaChi', name: 'Địa chỉ chi tiết', labels: ['Địa chỉ chi tiết', 'Địa chỉ'], kind: 'text' },
      ],
      // đang mở "Nhập đơn đăng ký" → tự bấm "Thêm" → "Cá nhân" (chỉ mở cửa sổ nhập, không bấm Lưu)
      menu: {
        inside: /^nhap don dang ky\b/,
        ids: ['btnThemChuSuDung'],
        title: 'Thêm chủ sử dụng',
        item: 'Cá nhân',
        label: 'Thêm → Cá nhân',
        dup: (root, v) => {
          const t = treeText(root, 'treeChuSuDung');
          if (t === null) return '';
          const digits = String(v.soGiayTo || '').replace(/\D/g, '');
          let has;
          if (digits.length >= 9) has = new RegExp(`(^|\\D)${digits}(\\D|$)`).test(t);
          else {
            // cây ghi “Năm sinh:1957” → bỏ dấu hai chấm trước khi so
            const nt = norm(t).replace(/\s*:\s*/g, ' ');
            has = !!v.hoTen && nt.includes(norm(v.hoTen)) && (!v.namSinh || nt.includes('nam sinh ' + v.namSinh));
          }
          return has
            ? `chủ “${v.hoTen}” đã có trong đơn (mục Chủ sử dụng) – không thêm nữa. Cần sửa thì chọn chủ đó, bấm “Sửa” trên VBDLIS rồi bấm Điền`
            : '';
        },
      },
    },
    // dùng cho cả cửa sổ "Thêm thửa đất" (gọn) và "Thông tin thửa đất" (đầy đủ); KHÔNG dùng cho "Tìm thửa đất"
    thua: {
      scope: 'modal',
      opener: ['Thêm thửa đất'], // chưa mở cửa sổ nào → tự bấm nút này trên trang rồi điền
      expect: /^((them|moi|thong tin|chi tiet|cap nhat|sua) )*thua dat\b/,
      keyLabels: ['Số thửa', 'Số thứ tự thửa'],
      fields: [
        { key: 'mdsd', name: 'MĐSD cấp giấy', labels: ['MĐSD cấp giấy', 'Mục đích sử dụng'], kind: 'select', optional: true },
        { key: 'soThua', name: 'Số thửa', labels: ['Số thửa', 'Số thứ tự thửa', 'Thửa đất số'], kind: 'text' },
        { key: 'soTo', name: 'Số tờ', labels: ['Số tờ', 'Số hiệu tờ bản đồ', 'Tờ bản đồ số', 'Tờ bản đồ'], kind: 'text' },
        { key: 'dienTich', name: 'Diện tích', labels: ['Diện tích'], kind: 'text', all: true, widget: true, numeric: true },
        { key: 'dienTichPL', name: 'Diện tích PL', labels: ['Diện tích PL', 'Diện tích pháp lý'], kind: 'text', optional: true, widget: true, numeric: true },
        { key: 'nguonGoc', name: 'Nguồn gốc đất', labels: ['Nguồn gốc đất', 'Nguồn gốc sử dụng đất'], kind: 'select', optional: true, exact: true },
        { key: 'thoiHan', name: 'Thời hạn SD', labels: ['Thời hạn SD', 'Thời hạn sử dụng'], kind: 'any', optional: true, force: true, exact: true },
        { key: 'diaChi', name: 'Địa chỉ', labels: ['Địa chỉ chi tiết', 'Địa chỉ'], kind: 'text' },
      ],
      menu: {
        inside: /^nhap don dang ky\b/,
        ids: ['btnThemTaiSan'],
        title: 'Thêm tài sản',
        item: 'Thửa đất',
        label: 'Thêm → Thửa đất',
        dup: (root, v) => {
          const t = treeText(root, 'treeTaiSan');
          if (t === null || !v.soThua || !v.soTo) return '';
          const n = (x) => {
            const y = String(x).trim();
            return /^\d+$/.test(y) ? String(parseInt(y, 10)) : y.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          };
          const re = new RegExp(`(^|[^\\d])0*${n(v.soThua)}\\s*\\(\\s*0*${n(v.soTo)}\\s*\\)`);
          return re.test(t)
            ? `thửa ${v.soThua} tờ ${v.soTo} đã có trong đơn (mục Thửa đất và tài sản) – không thêm nữa. Cần sửa thì chọn thửa đó, bấm “Sửa” trên VBDLIS rồi bấm Điền`
            : '';
        },
      },
    },
    // cửa sổ "Nhập đơn đăng ký" (bước xử lý hồ sơ): Điều kiện cấp giấy, Đăng ký lần đầu
    donDK: {
      scope: 'modal',
      expect: /^nhap don dang ky\b/,
      keyLabels: ['Điều kiện cấp giấy'],
      fields: [
        { key: 'dieuKienCapGiay', name: 'Điều kiện cấp giấy', labels: ['Điều kiện cấp giấy'], kind: 'select', exact: true },
        { key: 'dangKyLanDau', name: 'Đăng ký lần đầu', labels: ['Đăng ký lần đầu'], kind: 'checkbox' },
      ],
    },
```

## 2. filler.js – mở cửa sổ qua nút Thêm (menuButton, menuItem, openViaMenu) – dòng 573–616
```js
  // Nút thả xuống "Thêm" trong cửa sổ Nhập đơn đăng ký (theo id; không có id thì theo chữ gợi ý title)
  function menuButton(menu, root) {
    let c = menu.ids.map((id) => root.querySelector('#' + CSS.escape(id))).filter((b) => b && isVisible(b));
    if (!c.length)
      c = [...root.querySelectorAll('a[title], button[title]')].filter((b) => normBtn(b.title) === normBtn(menu.title) && isVisible(b));
    return c.length === 1 ? c[0] : null;
  }
  // mục trong danh sách thả xuống của nút đó (vd. "Cá nhân", "Thửa đất") – phải duy nhất
  function menuItem(btn, text) {
    const box = btn.closest('.dropdown, .btn-group') || btn.parentElement;
    const list = box && box.querySelector('.dropdown-menu, [role="menu"]');
    if (!list) return null;
    const items = [...list.querySelectorAll('a, button, li')].filter((a) => normBtn(a.textContent) === normBtn(text));
    const deep = items.filter((a) => !items.some((o) => o !== a && a.contains(o)));
    return deep.length === 1 ? deep[0] : null;
  }
  const noNav = (el) => {
    // chặn chuyển trang nếu là đường link có href (thư viện của trang vẫn chạy như bình thường)
    if (el.tagName === 'A' && el.hasAttribute('href')) el.addEventListener('click', (e) => e.preventDefault(), { capture: true, once: true });
  };
  async function openViaMenu(sec, scope, values) {
    const m = sec.menu;
    const btn = menuButton(m, scope.root);
    if (!btn) return { err: `không thấy nút “Thêm” (${m.title}) trong ${scope.name} – bấm tay “${m.label}” rồi bấm Điền` };
    const item = menuItem(btn, m.item);
    if (!item) return { err: `không thấy mục “${m.item}” trong nút “Thêm” – bấm tay “${m.label}” rồi bấm Điền` };
    if (realLink(btn) || realLink(item)) return { err: `nút “${m.label}” là đường link sang trang khác – bấm tay giúp` };
    const dup = m.dup ? m.dup(scope.root, values || {}) : '';
    if (dup) return { dup };
    noNav(btn);
    btn.click(); // mở danh sách thả xuống (như bạn bấm)
    await sleep(150);
    noNav(item);
    item.click(); // chọn "Cá nhân" / "Thửa đất" → trang mở cửa sổ nhập (không phải nút Lưu)
    let ns = null;
    for (let t = 0; t < 100 && !ns; t++) {
      // máy chủ chậm: chờ tối đa ~15 giây
      await sleep(150);
      const s2 = getScope('modal');
      if (s2 && s2.root !== scope.root && scopeMatches(sec, s2)) ns = s2;
    }
    if (ns) await sleep(600); // chờ cửa sổ dựng xong các ô
    return { opened: m.label, scope: ns };
  }
```

## 3. filler.js – cửa sổ trên cùng bằng hit-test (exposed, topModal) – dòng 258–289
```js
  function exposed(m) {
    const box = m.querySelector('.modal-dialog, .modal-content, .ui-dialog-content, .k-window-content') || m;
    const r = box.getBoundingClientRect();
    if (r.width < 4 || r.height < 4) return null;
    const pts = [[0.5, 0.5], [0.25, 0.25], [0.75, 0.25], [0.5, 0.08], [0.25, 0.75], [0.75, 0.75], [0.1, 0.5]];
    for (const [fx, fy] of pts) {
      const x = r.left + r.width * fx;
      const y = r.top + r.height * fy;
      if (x < 1 || y < 1 || x > innerWidth - 2 || y > innerHeight - 2) continue;
      const hit = document.elementFromPoint(x, y);
      if (!hit || hit.closest('#' + PANEL_HOST + ', #vbdlis-rec-host')) continue; // bảng điền / huy hiệu ghi che → thử điểm khác
      return m.contains(hit);
    }
    return null;
  }

  function topModal() {
    const ms = openModals();
    if (!ms.length) return null;
    if (ms.length > 1) {
      // nhiều cửa sổ cùng hiện (vd. "Quy trình xử lý" nằm dưới "Nhập đơn đăng ký"): lấy cái thật sự nằm trên cùng
      const vis = ms.filter((m) => exposed(m) === true);
      if (vis.length === 1) return vis[0];
    }
    ms.sort(
      (a, b) =>
        z0(a) - z0(b) ||
        zIndexOf(a) - zIndexOf(b) ||
        (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1)
    );
    return ms[ms.length - 1];
  }
```

## 4. filler.js – lệnh đọc đơn: donHas, donRead, dialogState, focusSave – dòng 670–738
```js
      case 'donHas': {
        const m = topModal();
        if (!m || !/^nhap don dang ky\b/.test(titleKey(modalTitle(m)))) return { ...base, ok: false };
        const sec = SECTIONS[msg.kind];
        if (!sec || !sec.menu || !sec.menu.dup) return { ...base, ok: false };
        const tree = treeText(m, msg.kind === 'chu' ? 'treeChuSuDung' : 'treeTaiSan');
        return { ...base, ok: true, tree: tree !== null, has: !!sec.menu.dup(m, msg.values || {}) };
      }
      case 'donRead': {
        // đọc cây Chủ sử dụng / Thửa đất và tài sản của cửa sổ “Nhập đơn đăng ký” (để biết hồ sơ của TB nào, đối chiếu số liệu)
        const m = topModal();
        if (!m || !/^nhap don dang ky\b/.test(titleKey(modalTitle(m)))) return { ...base, ok: false };
        // jstree đang nạp dữ liệu: nút “Loading …” (li.jstree-loading)
        const loading = !!m.querySelector('#treeChuSuDung .jstree-loading, #treeTaiSan .jstree-loading');
        return { ...base, ok: true, loading, chu: treeNodes(m, 'treeChuSuDung'), thua: treeNodes(m, 'treeTaiSan') };
      }
      case 'dialogState': {
        // hộp hỏi / thông báo của trang chỉ có nút, không có ô nhập (vd. “Cập nhật địa chỉ tài sản: Đồng ý / Không”)
        const ds = [...document.querySelectorAll(MODAL_SEL)].filter(
          (m) =>
            isVisible(m) &&
            !m.closest('#' + PANEL_HOST) &&
            !m.querySelector(CTRL) &&
            [...m.querySelectorAll('button, .btn')].some(isVisible) &&
            (m.textContent || '').length < 1500
        );
        const top = ds.filter((m) => !ds.some((o) => o !== m && o.contains(m)));
        return { ...base, open: top.length > 0, titles: top.map((m) => modalTitle(m) || 'hộp thông báo của trang') };
      }
      case 'readField': {
        const c = pageControl(msg.label, 'text');
        return { ...base, ok: !!c, value: c ? c.value : '' };
      }
      case 'hasCellText': {
        const t = norm(msg.text);
        const mods = openModals();
        const ok = [...document.querySelectorAll('td')].some(
          (td) => !mods.some((m) => m.contains(td)) && isVisible(td) && norm(td.textContent).includes(t)
        );
        return { ...base, ok };
      }
      case 'selectHasOption': {
        const sel = pageControl(msg.label, 'select');
        const t = norm(msg.text);
        return { ...base, ok: !!sel && [...sel.options].some((o) => norm(o.text).includes(t)) };
      }
      case 'markSelect': {
        const sel = pageControl(msg.label, 'select');
        if (!sel) return { ...base, ok: false };
        const id = `${TOKEN}-${++seq}`;
        sel.setAttribute('data-vbdlis-id', id);
        return { ...base, ok: true, id };
      }
      case 'probe':
        return { ...base, ...probe() };
      case 'focusSave': {
        // đặt sẵn con trỏ vào nút “Lưu” của cửa sổ đang mở (KHÔNG bấm) – bạn kiểm tra xong tự nhấn Enter
        const tm = topModal();
        if (!tm) return { ...base, ok: false };
        const b = buttonsByText(msg.texts || ['Lưu'], tm, [])[0];
        if (!b) return { ...base, ok: false };
        try {
          b.focus({ preventScroll: true });
        } catch (e) {}
        const prev = b.style.boxShadow;
        b.style.boxShadow = '0 0 0 4px #f59e0b';
        setTimeout(() => (b.style.boxShadow = prev), 15000);
        return { ...base, ok: document.activeElement === b };
      }
```

## 5. panel.js – hằng số mặc định – dòng 12–17
```js
  const DEFAULT_THOI_HAN = '50 năm';
  const DEFAULT_PHUONG = 'Phường Việt Yên (Phường Bích Động - Thị xã Việt Yên cũ)';
  const DEFAULT_QUY_TRINH = 'XA_KH2959';
  const DEFAULT_NGUON_GOC = 'Công nhận QSDĐ như giao đất không thu tiền sử dụng đất';
  // cửa sổ "Nhập đơn đăng ký" (bước xử lý hồ sơ)
  const DEFAULT_DIEU_KIEN = 'Chưa đủ điều kiện cấp giấy';
```

## 6. panel.js – chuẩn hóa diện tích (normArea, pageNum) và dựng giá trị điền (buildValues) – dòng 624–698
```js
  function normArea(s) {
    const raw = String(s ?? '').trim();
    const t = raw.replace(/\s+/g, '').replace(/(m²|m2)$/i, '');
    if (!t) return { err: 'chưa có diện tích' };
    if (/^\d{1,3}\.\d{3}$/.test(t) || /^\d{1,3}(\.\d{3})+$/.test(t)) return { err: `diện tích “${raw}” – không rõ dấu chấm là hàng nghìn hay thập phân, sửa lại (vd 1225 hoặc 1.2)` };
    if (/^\d+(\.\d+)?$/.test(t)) return { v: t };
    if (/^\d+,\d{1,2}$/.test(t)) return { v: t.replace(',', '.') }; // 56,5 → 56.5
    if (/^\d{1,3}(\.\d{3})+,\d{1,2}$/.test(t)) return { v: t.replace(/\./g, '').replace(',', '.') }; // 1.712,6 → 1712.6
    if (/^\d+,\d{3}$/.test(t)) return { err: `diện tích “${raw}” – không rõ dấu phẩy là hàng nghìn hay thập phân, sửa lại` };
    return { err: `diện tích “${raw}” không phải số` };
  }
  // số trên trang kiểu "1,225 m²" / "56.5 m²"
  const pageNum = (s) => {
    const t = String(s ?? '').trim().replace(/\s*(m²|m2)$/i, '');
    if (!/^(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(t)) return NaN;
    return parseFloat(t.replace(/,/g, ''));
  };

  function buildValues(section, tb, i) {
    if (section === 'bienNhan') {
      const n = tb.nguoiNop || {};
      return {
        soBienNhan: tb.soBienNhan,
        diaChiTaiSan: tb.diaChiTaiSan || n.diaChi,
        nguoiNop: n.hoTen,
        soGiayTo: n.soGiayTo,
        diaChi: n.diaChi,
      };
    }
    if (section === 'chu') {
      const p = tb.chu[i];
      return {
        loaiDoiTuong: p.loaiDoiTuong || 'Cá nhân trong nước',
        hoTen: p.hoTen,
        // Ngày sinh: không điền (VBDLIS chỉ cần Năm sinh)
        namSinh: p.namSinh || (/(\d{4})$/.exec(p.ngaySinh || '') || [])[1],
        danToc: p.danToc || 'Kinh',
        gioiTinhNam: p.gioiTinh ? norm(p.gioiTinh) === 'nam' : undefined,
        quocTich: p.quocTich || 'Việt Nam',
        loaiGiayTo: p.loaiGiayTo || 'Căn cước công dân',
        soGiayTo: p.soGiayTo,
        // Ngày cấp, Ngày hết hạn: không điền (không cần)
        noiCap: p.noiCap,
        diaChi: p.diaChi,
      };
    }
    if (section === 'thua') {
      const t = tb.thua[i];
      const a = normArea(t.dienTich);
      const pl = t.dienTichPL ? normArea(t.dienTichPL) : a;
      return {
        mdsd: t.mdsd,
        soThua: t.soThua,
        soTo: t.soTo,
        dienTich: a.v || '✗' + String(t.dienTich ?? ''), // sai dạng → bộ điền chắc chắn từ chối, báo ✗
        dienTichPL: pl.v || '✗' + String(t.dienTichPL ?? t.dienTich ?? ''),
        nguonGoc: t.nguonGoc || DEFAULT_NGUON_GOC,
        thoiHan: t.thoiHan || DEFAULT_THOI_HAN,
        diaChi: t.diaChi || (tb.nguoiNop && tb.nguoiNop.diaChi),
      };
    }
    if (section === 'donDK') {
      const dk = tb.dieuKienCapGiay || DEFAULT_DIEU_KIEN;
      const lan = tb.dangKyLanDau || 'Tích';
      return {
        dieuKienCapGiay: dk === KHONG_DOI ? undefined : dk,
        dangKyLanDau: lan === KHONG_DOI ? undefined : true,
      };
    }
    if (section === 'giayTo') {
      const g = tb.giayTo[i];
      return { loai: g, moTa: g, ten: g };
    }
    return {};
  }
```

## 7. panel.js – kiểm dữ liệu thửa (thuaErrors, thuaGaps) – dòng 708–720, 1114–1121
```js
  function thuaErrors(t, tb, who) {
    const errs = [];
    if (!String(t.soThua || '').trim()) errs.push(`${who}: thiếu số thửa`);
    if (!String(t.soTo || '').trim()) errs.push(`${who}: thiếu số tờ`);
    const a = normArea(t.dienTich);
    if (a.err) errs.push(`${who}: ${a.err}`);
    if (t.dienTichPL) {
      const b = normArea(t.dienTichPL);
      if (b.err) errs.push(`${who} (diện tích PL): ${b.err}`);
    }
    if (!String(t.diaChi || (tb.nguoiNop && tb.nguoiNop.diaChi) || '').trim()) errs.push(`${who}: thiếu địa chỉ`);
    return errs;
  }

  // dữ liệu thửa còn thiếu (để nhắc bạn điền tay khi tới thửa đó)
  function thuaGaps(t, tb) {
    const g = [];
    if (normArea(t.dienTich).err) g.push('diện tích');
    if (!String(t.mdsd || '').trim()) g.push('mục đích sử dụng');
    if (!String(t.diaChi || (tb.nguoiNop && tb.nguoiNop.diaChi) || '').trim()) g.push('địa chỉ');
    return g;
  }
```

## 8. panel.js – đọc cây đơn, so khớp chủ/thửa, nhận đúng TB (parseDon, chuMatch, scoreTb, matchTb) – dòng 886–986
```js
  // ---------- đọc cây Chủ sử dụng / Thửa đất của cửa sổ “Nhập đơn đăng ký” ----------
  // VBDLIS ghi: “Bà: NGUYỄN THỊ MẪU - Năm sinh:1957 - Địa chỉ: … - Số CCCD:027…”
  //             “22 (231) - Diện tích: 78.1 m² - Địa chỉ: …” (con: “LUC: - Số thứ tự:1 - Diện tích:78.1 m² - Thời hạn: …”)
  const digitsOf = (s) => String(s ?? '').replace(/\D/g, '');
  // so họ tên: không phân biệt hoa/thường, GIỮ dấu (Cừ ≠ Cử) nhưng không câu nệ chỗ đặt dấu thanh
  // (Thủy = Thuỷ, Hòa = Hoà, Thúy = Thuý): mỗi tiếng → chữ không dấu thanh + dấu thanh của tiếng đó
  const nameFold = (s) => String(s ?? '').normalize('NFC').replace(/\s+/g, ' ').trim().toLocaleLowerCase('vi');
  const TONE_MARKS = /[̣̀́̃̉]/g; // huyền, sắc, ngã, hỏi, nặng
  const toneFold = (s) =>
    nameFold(s)
      .normalize('NFD')
      .split(' ')
      .map((w) => w.replace(TONE_MARKS, '').normalize('NFC') + (w.match(TONE_MARKS) || []).sort().join(''))
      .join(' ');
  function parseDon(f) {
    const chu = [];
    for (const n of (f && f.chu) || []) {
      const t = String(n.text || '').normalize('NFC');
      // “Bà: …” ở đầu (có thể có dấu / ký tự lạ đứng trước, vd. “: Bà: …”); “Ông/Bà: …” = chưa chọn giới tính
      const hu = /^[^\p{L}]*(?:ông|bà)\s*\/\s*(?:ông|bà)\s*:\s*/iu.exec(t);
      const hm = hu ? null : /^[^\p{L}]*(ông|bà|anh|chị|cô|bác)\s*:\s*/iu.exec(t);
      const nsm = /năm sinh\s*:?\s*(\d{4})/i.exec(t);
      const nsLabel = /năm sinh\s*:/i.test(t); // có nhãn mà không có năm = ô Năm sinh bị bỏ trống
      if (!hu && !hm && !nsLabel) continue; // nút nhóm (“Cá nhân -…”), chữ của nút bấm…
      const hd = hu || hm;
      const rest = hd ? t.slice(hd.index + hd[0].length) : t.replace(/^[^\p{L}]+/u, '');
      const ID_LABEL = /số\s*(?:cccd|cmnd|cc|căn cước(?:\s+công dân)?|giấy tờ(?:\s+tùy thân)?|định danh(?:\s+cá nhân)?|hộ chiếu)\s*:/i;
      const idm =
        /số\s*(?:cccd|cmnd|cc|căn cước(?:\s+công dân)?|giấy tờ(?:\s+tùy thân)?|định danh(?:\s+cá nhân)?|hộ chiếu)\s*:?\s*(\d{9,12})(?!\d)/i.exec(t) ||
        /(?:^|\D)(\d{12}|\d{9})(?!\d)/.exec(t);
      const dcm = /địa chỉ\s*:\s*(.*?)(?:\s+-\s+số\s|$)/i.exec(t);
      const h = hm ? norm(hm[1]) : '';
      chu.push({
        text: t,
        name: rest.split(/\s+-\s+/)[0].trim(),
        namSinh: nsm ? nsm[1] : '',
        nsLabel,
        gender: hu ? 'unset' : h === 'ong' || h === 'anh' || h === 'bac' ? 'Nam' : h === 'ba' || h === 'chi' || h === 'co' ? 'Nữ' : '',
        id: idm ? idm[1] : '',
        idLabel: ID_LABEL.test(t),
        diaChi: dcm ? dcm[1].trim() : '',
      });
    }
    const thua = [];
    let last = null;
    for (const n of (f && f.thua) || []) {
      const t = String(n.text || '').normalize('NFC').replace(/^[^\p{L}\d]+/u, ''); // bỏ dấu / ký tự lạ ở đầu
      // dòng mục đích sử dụng của thửa ngay trên (con trong cây, hoặc dòng sau nếu cây phẳng)
      const pm = /^([A-ZĐ]{2,5}(?:\s*[+,]\s*[A-ZĐ]{2,5})*)\s*:\s*-?\s*(.*)$/.exec(t);
      if (pm && last && (n.level > last.level || /số thứ tự|diện tích|thời hạn/i.test(pm[2]))) {
        const am = /diện tích\s*:?\s*([\d.,]+)/i.exec(pm[2]);
        const thm = /thời hạn[^:]*:\s*(.+?)(?:\s+-\s+|$)/i.exec(pm[2]);
        last.purposes.push({ code: pm[1].replace(/\s+/g, ''), area: am ? am[1] : '', thoiHan: thm ? thm[1].trim() : '' });
        continue;
      }
      const m = /^(?:thửa(?:\s+đất)?(?:\s+số)?\s*)?([0-9A-Za-z/.-]+)\s*\(\s*([0-9A-Za-z/.-]+)\s*\)\s*(?:-|$)/i.exec(t);
      if (!m) continue;
      const am = /diện tích\s*:?\s*([\d.,]+)/i.exec(t);
      const dcm = /địa chỉ\s*:\s*(.*)$/i.exec(t);
      last = { text: t, level: n.level || 0, soThua: m[1], soTo: m[2], key: idNorm(m[2]) + '|' + idNorm(m[1]), area: am ? am[1] : '', diaChi: dcm ? dcm[1].trim() : '', purposes: [] };
      thua.push(last);
    }
    return { chu, thua };
  }
  const chuMatch = (node, p) => {
    const d = digitsOf(p.soGiayTo);
    if (node.id && d.length >= 9) return node.id === d;
    return !!node.name && norm(node.name) === norm(p.hoTen) && (!node.namSinh || !p.namSinh || String(p.namSinh) === node.namSinh);
  };
  const thuaKey = (t) => idNorm(t.soTo) + '|' + idNorm(t.soThua);
  // điểm khớp của một TB với đơn đang mở (thửa nặng gấp đôi chủ; mục lạ trừ điểm)
  function scoreTb(tb, page) {
    const keys = new Set((tb.thua || []).map(thuaKey));
    const chu = tb.chu || [];
    const forT = page.thua.filter((t) => !keys.has(t.key));
    const forC = page.chu.filter((c) => !chu.some((p) => chuMatch(c, p)));
    const hitT = page.thua.length - forT.length;
    const hitC = page.chu.length - forC.length;
    return { tb, hitT, hitC, forT, forC, hits: 2 * hitT + hitC, score: 2 * hitT + hitC - 2 * forT.length - forC.length };
  }
  const pageDesc = (page) =>
    [page.thua.length && `thửa ${page.thua.map((t) => `${t.soThua}/${t.soTo}`).join(', ')}`, page.chu.length && `chủ ${page.chu.map((c) => c.name).join(', ')}`]
      .filter(Boolean)
      .join('; ');
  // TB nào khớp đơn đang mở.
  // - Đơn có thửa → chỉ TB có ít nhất 1 thửa trùng mới tính (một người có thể đứng tên nhiều TB, trùng chủ thôi chưa đủ).
  // - Một TB khớp nhất → dùng TB đó (khác TB đang chọn thì tự chọn).
  // - Nhiều TB khớp như nhau → có TB đang chọn trong đó thì trả tie (hỏi bạn xác nhận), không thì báo lỗi.
  function matchTb(page, tbSel) {
    let all = S.data.map((x) => scoreTb(x, page)).filter((s) => s.hits > 0);
    if (page.thua.length) all = all.filter((s) => s.hitT > 0);
    if (!all.length)
      return { err: `đơn đang mở (${pageDesc(page)}) không khớp TB nào trong dữ liệu – kiểm tra đã mở đúng hồ sơ chưa (hoặc nạp dữ liệu TB đó)` };
    all.sort((a, b) => b.score - a.score || b.hits - a.hits);
    const best = all[0];
    const top = all.filter((s) => s.score === best.score && s.hits === best.hits);
    if (top.length === 1) return best.tb === tbSel ? { tb: tbSel, s: best } : { tb: best.tb, s: best, switched: true };
    const sel = top.find((s) => s.tb === tbSel);
    if (sel) return { tb: tbSel, s: sel, tie: top.filter((s) => s !== sel).map((s) => s.tb.tb) };
    return { err: `đơn đang mở (${pageDesc(page)}) khớp nhiều TB: ${top.map((s) => s.tb.tb).join(', ')} – chọn đúng TB trong danh sách rồi bấm “Chạy cả TB” lại` };
  }
```

## 9. panel.js – phiếu đối chiếu số liệu (buildSheet) – dòng 988–1055
```js
  // ---------- phiếu đối chiếu số liệu trong đơn ----------
  // res: ok khớp · bad lệch · gap dữ liệu thiếu (bạn tự điền) · na trang không hiện / không đọc được
  function buildSheet(tb, page, chuList, thuaList) {
    const rows = [];
    const add = (item, field, pv, dv, res) => rows.push({ item, field, pv: pv ?? '', dv: dv ?? '', res });
    chuList.forEach(({ p, i }) => {
      const item = `Chủ ${i + 1}`;
      const node = page.chu.find((c) => chuMatch(c, p));
      if (!node) return add(item, 'Họ tên', '(không đọc được trên cây)', p.hoTen, 'na');
      add(item, 'Họ tên', node.name, p.hoTen, !node.name ? 'na' : toneFold(node.name) === toneFold(p.hoTen) ? 'ok' : 'bad');
      // trang có nhãn mà bỏ trống (“Năm sinh: -”) = ô chưa điền → lệch, không phải “không đọc được”
      const ns = String(p.namSinh || '');
      if (!ns) add(item, 'Năm sinh', node.namSinh, '(trống)', 'gap');
      else if (!node.namSinh) add(item, 'Năm sinh', node.nsLabel ? '(trống)' : '', ns, node.nsLabel ? 'bad' : 'na');
      else add(item, 'Năm sinh', node.namSinh, ns, node.namSinh === ns ? 'ok' : 'bad');
      const gt = norm(p.gioiTinh) === 'nam' ? 'Nam' : norm(p.gioiTinh) === 'nu' ? 'Nữ' : '';
      if (gt) {
        if (node.gender === 'unset') add(item, 'Giới tính', '(chưa chọn – trang ghi “Ông/Bà”)', gt, 'bad');
        else add(item, 'Giới tính', node.gender ? `${node.gender} (${node.gender === 'Nam' ? 'Ông' : 'Bà'})` : '', gt, !node.gender ? 'na' : node.gender === gt ? 'ok' : 'bad');
      }
      const d = digitsOf(p.soGiayTo);
      if (!d) add(item, 'Số giấy tờ', node.id, '(trống)', 'gap');
      else if (!node.id) add(item, 'Số giấy tờ', node.idLabel ? '(trống)' : '', d, node.idLabel ? 'bad' : 'na');
      else add(item, 'Số giấy tờ', node.id, d, node.id === d ? 'ok' : 'bad');
    });
    thuaList.forEach(({ t, i }) => {
      const item = `Thửa ${t.soThua}/${t.soTo}`;
      const node = page.thua.find((x) => x.key === thuaKey(t));
      if (!node) return add(item, 'Số thửa/tờ', '(không đọc được trên cây)', `${t.soThua}/${t.soTo}`, 'na');
      const a = normArea(t.dienTich);
      const pa = node.area ? pageNum(node.area) : NaN;
      if (a.err) add(item, 'Diện tích', node.area, String(t.dienTich ?? ''), 'gap');
      else add(item, 'Diện tích', node.area, a.v, isNaN(pa) ? 'na' : Math.abs(pa - parseFloat(a.v)) < 1e-6 ? 'ok' : 'bad');
      const codes = node.purposes.map((x) => x.code.toUpperCase());
      const have = codes.flatMap((c) => c.split(/[+,]/));
      const want = String(t.mdsd || '').trim().toUpperCase();
      const wants = want.split(/[\s+,;/]+/).filter(Boolean); // “ONT+CLN” → cả 2 mã phải có
      if (!want) add(item, 'Mục đích', codes.join(', '), '(dữ liệu thiếu – chọn tay)', 'gap');
      else add(item, 'Mục đích', codes.join(', '), want, !codes.length ? 'na' : wants.every((w) => have.includes(w)) ? 'ok' : 'bad');
      // thời hạn: chỉ so khi trang ghi kiểu “50 năm” / “Lâu dài” (cách ghi khác thì không đoán)
      const th = String(t.thoiHan || DEFAULT_THOI_HAN);
      const pth = (node.purposes.find((x) => x.thoiHan) || {}).thoiHan || '';
      const comparable = /^(\d+\s*năm|lâu dài)$/i.test(pth.trim()) && /^(\d+\s*năm|lâu dài)$/i.test(th.trim());
      add(item, 'Thời hạn', pth, th, !comparable ? 'na' : norm(pth).replace(/\s+/g, '') === norm(th).replace(/\s+/g, '') ? 'ok' : 'bad');
    });
    // mục bị thêm 2 lần vào đơn (vd. bấm Lưu 2 lần) – có mặt đủ vẫn là sai
    const twice = (arr, keyOf) => {
      const m = new Map();
      arr.forEach((x) => {
        const k = keyOf(x);
        if (k) m.set(k, (m.get(k) || []).concat(x));
      });
      return [...m.values()].filter((g) => g.length > 1);
    };
    twice(page.chu, (c) => (c.id ? 'id:' + c.id : c.name ? 'n:' + norm(c.name) + '|' + c.namSinh : '')).forEach((g) =>
      add(`Chủ ${g[0].name}`, 'Trùng trong đơn', `${g.length} lần`, '1 lần', 'bad')
    );
    twice(page.thua, (x) => x.key).forEach((g) => add(`Thửa ${g[0].soThua}/${g[0].soTo}`, 'Trùng trong đơn', `${g.length} lần`, '1 lần', 'bad'));
    // có trong đơn mà dữ liệu TB không có (vd. thửa bạn tự thêm) – nhắc để bạn chắc là cố ý
    const keys = new Set((tb.thua || []).map(thuaKey));
    page.thua.filter((x) => !keys.has(x.key)).forEach((x) => add(`Thửa ${x.soThua}/${x.soTo}`, 'Không có trong dữ liệu TB', 'có trong đơn', '—', 'gap'));
    page.chu
      .filter((c) => !(tb.chu || []).some((p) => chuMatch(c, p)))
      .forEach((c) => add(`Chủ ${c.name}`, 'Không có trong dữ liệu TB', 'có trong đơn', '—', 'gap'));
    const n = { ok: 0, bad: 0, gap: 0, na: 0 };
    rows.forEach((r) => n[r.res]++);
    return { rows, n };
  }
```

## 10. panel.js – identifyDon, gateTb, runDon (bước Nhập đơn đăng ký) – dòng 1226–1510
```js
    // ---------- Hồ sơ đang mở là của TB nào (cửa sổ “Nhập đơn đăng ký”) ----------
    // Đơn đã có sẵn chủ + thửa mang từ bước tiếp nhận → so với dữ liệu: đúng TB đang chọn thì làm tiếp;
    // khớp rõ TB khác thì tự chọn TB đó; không khớp / khớp nhiều TB thì DỪNG (không điền nhầm hồ sơ)
    const identifyDon = async () => {
      cur = step('Nhận hồ sơ đang mở');
      // cây của đơn có thể đang tải (“Loading …”) → đọc lại tối đa ~5 giây
      let f = null;
      let page = { chu: [], thua: [] };
      for (let k = 0; k < 10; k++) {
        stopIf();
        f = (await act('donRead')).find((x) => x.ok) || null;
        page = f ? parseDon(f) : { chu: [], thua: [] };
        if (f && !f.loading && (page.chu.length || page.thua.length)) break;
        await sleep(500);
      }
      const confirmBtn = actBtn('confirmDon', tb.tb, `Đúng là hồ sơ của TB ${tb.tb} – làm tiếp`);
      if (!page.chu.length && !page.thua.length) {
        const hasNodes = !!f && ((f.chu || []).length > 0 || (f.thua || []).length > 0);
        // không đoán: bạn xác nhận hồ sơ này của TB đang chọn
        if (!consume('confirmDon', tb.tb))
          throw ask(
            `chưa đọc được chủ / thửa trong đơn ${hasNodes ? '(cây đang tải hoặc đang thu gọn – chờ trang tải xong / mở rộng cây)' : '(đơn chưa có chủ / thửa nào)'} nên không biết hồ sơ này của TB nào. Kiểm tra đúng hồ sơ TB ${tb.tb} rồi bấm nút dưới, hoặc chọn TB khác`,
            confirmBtn
          );
        cur.skip(`bạn xác nhận đây là hồ sơ TB ${tb.tb}`);
        return;
      }
      const r = matchTb(page, tb);
      if (r.err) throw new Error(r.err);
      const extra = [...r.s.forT.map((t) => `thửa ${t.soThua}/${t.soTo}`), ...r.s.forC.map((c) => `chủ ${c.name}`)];
      const extraTxt = extra.length ? ` · đơn có thêm mục không có trong dữ liệu TB: ${extra.join(', ')}` : '';
      const why = pageDesc(page);
      if (r.tie) {
        // nhiều TB khớp như nhau (vd. cùng chủ, đơn chưa có thửa) → bạn xác nhận; không tự đánh dấu tiến độ
        if (!consume('confirmDon', tb.tb))
          throw ask(`đơn đang mở (${why}) khớp cả TB ${r.tie.join(', ')} chứ không riêng TB ${tb.tb} đang chọn – kiểm tra đúng hồ sơ rồi bấm nút dưới, hoặc chọn TB khác`, confirmBtn);
        cur.ok(`bạn xác nhận TB ${tb.tb} (đơn khớp cả TB ${r.tie.join(', ')})${extraTxt}`);
        return;
      }
      if (r.switched) {
        const from = tb.tb;
        setTb(r.tb);
        cur.ok(`đơn đang mở là của TB ${tb.tb} (${why}), không phải TB ${from} – đã tự chọn TB ${tb.tb}${extraTxt}`);
      } else cur.ok(`đúng TB ${tb.tb} (${why})${extraTxt}`);
      // đã có hồ sơ trên VBDLIS → chắc chắn đã tiếp nhận
      if (stageOf(tb) === 'chua') markStage(tb.tb, 'tn', 'don');
    };

    // ---------- Chốt trước khi ghi lên trang ----------
    // TB tạm hoãn → dừng (nút “Bỏ tạm hoãn”). Ghi chú / dữ liệu thiếu / trùng thửa → chỉ hiện một dòng nhắc rồi chạy tiếp
    // (không dừng hỏi “Đã xem” – theo ý bạn, cho chạy liên tục).
    const gateTb = () => {
      const s0 = S.stage[String(tb.tb)] || {};
      if (s0.hoan)
        throw ask(
          `TB ${tb.tb} đang TẠM HOÃN${s0.hoan.lyDo ? ' (' + s0.hoan.lyDo + ')' : ''} – giải quyết xong thì bấm nút dưới để bỏ tạm hoãn và chạy`,
          actBtn('unHoan', tb.tb, `Bỏ tạm hoãn, chạy TB ${tb.tb}`)
        );
      const notes = [];
      if (String(tb.ghiChu || '').trim()) notes.push(String(tb.ghiChu).trim());
      (tb.thua || []).forEach((t) => {
        const g = thuaGaps(t, tb);
        if (g.length) notes.push(`thửa ${t.soThua || '?'}/${t.soTo || '?'} thiếu ${g.join(', ')} – bạn điền tay`);
      });
      const dd = dupMap().get(String(tb.tb));
      if (dd) notes.push(`trùng thửa với ${dupText(dd)} – kiểm tra kẻo nhập 2 lần`);
      if (!notes.length || log.some((l) => l.note)) return; // mỗi lần chạy chỉ nhắc 1 lần
      log.push({ icon: '⚠', cls: 'warn', html: esc('Ghi chú: ' + notes.join(' · ')), note: true });
      show();
    };

    // ---------- Bước “Nhập đơn đăng ký” (Xử lý hồ sơ → Xử lý tác vụ) ----------
    // Giống bạn làm tay: chọn Điều kiện cấp giấy + tích Đăng ký lần đầu; rồi với từng chủ, từng thửa:
    // tự bấm “Thêm → Cá nhân / Thửa đất”, điền, CHỜ bạn kiểm tra và tự bấm Lưu, thấy đã vào đơn mới làm mục sau.
    const topNow = async () => (await act('modalState')).find((x) => x.open) || null;
    const donHas = async (it) => {
      const f = (await act('donHas', { kind: it.kind, values: it.values })).find((x) => x.ok);
      return f ? !!f.has : null; // null = cửa sổ “Nhập đơn đăng ký” không nằm trên cùng
    };
    const runDon = async () => {
      title = `${title} · Nhập đơn đăng ký`;
      cur = step('Kiểm tra dữ liệu (bước Nhập đơn đăng ký)');
      const chuList = (tb.chu || []).map((p, i) => ({ p, i })); // điền TẤT CẢ chủ (kể cả người dùng chung)
      const optional = [];
      const errs = [];
      if (!chuList.length) errs.push('chưa có chủ sử dụng');
      chuList.forEach(({ p, i }) => {
        if (!String(p.hoTen || '').trim()) errs.push(`chủ ${i + 1}: thiếu họ tên`);
      });
      if (!thua.length) errs.push('chưa có thửa nào');
      if (errs.length) throw new Error('dữ liệu TB chưa đủ/chưa đúng: ' + errs.join('; '));
      // thửa thiếu số thửa / số tờ: không thêm được → bỏ qua; thiếu diện tích / mục đích: vẫn mở, bạn điền tay
      const noId = thua.filter((t) => !String(t.soThua || '').trim() || !String(t.soTo || '').trim());
      const gapNote = thua
        .map((t, i) => ({ t, i, g: thuaGaps(t, tb) }))
        .filter((x) => x.g.length && !noId.includes(x.t))
        .map((x) => `${x.t.soThua}/${x.t.soTo}: ${x.g.join(', ')}`);
      const dlg = (await act('dialogState')).find((x) => x.open);
      if (dlg) throw new Error(`trang đang hiện hộp “${dlg.titles[0]}” – trả lời hộp đó trước rồi bấm “Chạy cả TB” lại`);
      cur.ok(
        `${chuList.length} chủ, ${thua.length} thửa` +
          (optional.length ? ` (bỏ qua chủ tùy chọn ${optional.map((p) => p.hoTen).join(', ')} – cần thì bấm Điền ở tab Chủ SD)` : '') +
          (noId.length ? ` · bỏ qua ${noId.length} thửa thiếu số thửa/số tờ trong dữ liệu` : '') +
          (gapNote.length ? ` · dữ liệu còn thiếu (điền tay khi tới thửa đó): ${gapNote.join('; ')}` : '')
      );
      stopIf();

      // 1. Điều kiện cấp giấy, Đăng ký lần đầu
      const dv = buildValues('donDK', tb);
      if (dv.dieuKienCapGiay || dv.dangKyLanDau) {
        cur = step('Điều kiện cấp giấy, Đăng ký lần đầu');
        const f = mustFill(await fillSec('donDK', dv));
        cur.ok(f.results.map((x) => `${x.name}: ${x.value}`).join(', '));
        if (f.results.some((x) => x.changed)) await sleep(800); // trang tự điền Mã đơn sau khi tích Đăng ký lần đầu
      }

      // 2–3. Từng chủ, rồi từng thửa
      const items = [
        ...chuList.map(({ p, i }) => ({ kind: 'chu', key: `chu${i}`, label: `Chủ ${i + 1}: ${p.hoTen}`, values: buildValues('chu', tb, i), win: CHU_MODAL })),
        ...thua
          .map((t, i) => ({
            kind: 'thua',
            key: `thua${i}`,
            label: `Thửa ${t.soThua} tờ ${t.soTo} (${i + 1}/${thua.length})`,
            values: buildValues('thua', tb, i),
            win: THUA_MODAL,
            gaps: thuaGaps(t, tb),
            t,
          }))
          .filter((it) => !noId.includes(it.t)),
      ];
      for (const it of items) {
        stopIf();
        cur = step(it.label);
        const pendKey = `${tb.tb}|don-${it.key}|pending`;
        const finish = (msg, skip) => {
          delete S.done[pendKey];
          S.done[`${tb.tb}|${it.key}`] = true;
          saveUi();
          if (skip) cur.skip(msg);
          else cur.ok(msg);
        };
        await waitDialogs(cur);
        const top = await topNow();
        if (!top) throw new Error('cửa sổ “Nhập đơn đăng ký” đã đóng – mở lại (Xử lý tác vụ) rồi bấm “Chạy cả TB” để làm tiếp');
        if (!DON_MODAL.test(modalKey(top)))
          throw new Error(`đang mở ${top.name} – bấm Lưu hoặc Đóng cửa sổ đó để về “Nhập đơn đăng ký”, rồi bấm “Chạy cả TB” lại`);
        if ((await donHas(it)) === true) {
          finish('đã có trong đơn', true);
          continue;
        }
        // lần trước đã mở cửa sổ cho mục này mà đơn vẫn chưa có → hỏi lại trước khi mở lại (tránh nhập trùng)
        if (S.done[pendKey] === true) {
          S.done[pendKey] = 'confirm';
          saveUi();
          throw new Error(
            'lần trước cửa sổ đã đóng nhưng đơn chưa có mục này. Nếu bạn đã bấm Đóng thì bấm “▶ Chạy cả TB” lần nữa để mở lại; nếu đã bấm Lưu mà trong đơn không hiện thì kiểm tra tay'
          );
        }
        // tự bấm “Thêm → Cá nhân / Thửa đất” rồi điền
        let r = await send({ type: 'vbdlis-fill', section: it.kind, values: it.values });
        if (!r || !r.ok) throw new Error(friendly((r && r.error) || 'Không chạy được'));
        let pf = pickFrame(r, it.kind);
        if (pf.dup) {
          finish('đã có trong đơn', true);
          continue;
        }
        if (!pf.f && pf.late) {
          // đã bấm “Thêm” nhưng cửa sổ hiện chậm → chờ thêm tối đa 30 giây rồi điền vào cửa sổ đó (không bấm Thêm lần 2)
          cur.wait('đã bấm “Thêm”, đang chờ cửa sổ hiện…');
          let seen = false;
          for (let k = 0; k < 30 && !seen; k++) {
            stopIf();
            await sleep(1000);
            const tp = await topNow();
            seen = !!tp && it.win.test(modalKey(tp));
          }
          if (!seen) throw new Error(pf.err);
          r = await send({ type: 'vbdlis-fill', section: it.kind, values: it.values });
          if (!r || !r.ok) throw new Error(friendly((r && r.error) || 'Không chạy được'));
          pf = pickFrame(r, it.kind);
        }
        if (!pf.f) throw new Error(pf.err);
        const bad = pf.f.results.filter((x) => !x.ok);
        S.done[pendKey] = true; // đang chờ bạn bấm Lưu cho mục này
        saveUi();
        const gapsHere = !!(it.gaps && it.gaps.length);
        const allOk = !bad.length && !gapsHere;
        // mọi ô đã khớp → con trỏ nằm sẵn ở nút “Lưu” (không bấm): bạn liếc dòng tóm tắt rồi nhấn Enter
        const focused = allOk && S.opts.enterLuu !== false && anyOk(await act('focusSave', {}));
        const waitMsg =
          (gapsHere ? `dữ liệu chưa có ${it.gaps.join(', ')} – bạn điền tay; ` : '') +
          (bad.length && !gapsHere ? `chưa điền được ${bad.map((x) => `${x.name} (${x.msg})`).join(', ')} – điền tay; ` : '') +
          (allOk ? `đã điền: ${quickLine(it.kind, it.values, pf.f.results)} – ` : '') +
          (focused ? 'kiểm tra rồi nhấn Enter (con trỏ đang ở nút “Lưu”) hoặc tự bấm “Lưu”' : 'bạn kiểm tra rồi tự bấm “Lưu” trong cửa sổ') +
          ' (bấm “■ Dừng” để thôi)';
        cur.wait(waitMsg);
        needYou(`Bấm Lưu – ${it.label}`);
        // chờ bạn bấm Lưu: trang có thể hỏi (vd. “Giấy tờ tùy thân đã tồn tại…”) → bạn trả lời; xong thì về lại cửa sổ đơn
        const t0 = Date.now();
        let asked = '';
        for (;;) {
          stopIf();
          const tp = await topNow();
          const d = (await act('dialogState')).find((x) => x.open);
          if (!tp) throw new Error('cửa sổ “Nhập đơn đăng ký” đã đóng – mở lại rồi bấm “Chạy cả TB” để làm tiếp');
          if (DON_MODAL.test(modalKey(tp)) && !d) break;
          if (d && asked !== d.titles[0]) {
            asked = d.titles[0];
            cur.wait(`trang đang hỏi “${asked}” – bạn tự trả lời, tiện ích chờ rồi làm tiếp`);
            needYou('Trang đang hỏi – bạn trả lời');
          } else if (!d && asked) {
            asked = '';
            cur.wait(waitMsg);
          }
          if (Date.now() - t0 > WAIT_MAX_MS) throw new Error('chờ bấm Lưu quá 20 phút – đã dừng; bấm “Chạy cả TB” để làm tiếp');
          await sleep(1000);
        }
        stopNeed();
        // đã vào đơn chưa (cây Chủ sử dụng / Thửa đất và tài sản – trang có thể nạp lại chậm)
        let ok = false;
        for (let k = 0; k < 16 && !ok; k++) {
          await sleep(500);
          ok = await donHas(it);
          if (ok === null) {
            const tp = await topNow();
            if (!tp) throw new Error('cửa sổ “Nhập đơn đăng ký” đã đóng – mở lại (Xử lý tác vụ) rồi bấm “Chạy cả TB” để làm tiếp');
            if (!DON_MODAL.test(modalKey(tp))) throw new Error(`đang mở ${tp.name} – xong cửa sổ đó rồi bấm “Chạy cả TB” để làm tiếp`);
          }
        }
        if (!ok)
          throw new Error(
            'cửa sổ đã đóng nhưng đơn chưa có mục này (bấm Đóng?) – bấm “▶ Chạy cả TB” để làm tiếp (tiện ích sẽ hỏi lại trước khi mở lại)'
          );
        finish('đã vào đơn');
      }

      // 4. Đối chiếu: mọi chủ, mọi thửa đã có trong đơn
      cur = step('Đối chiếu đơn với dữ liệu');
      const miss = [];
      for (const it of items) if ((await donHas(it)) !== true) miss.push(it.label);
      if (miss.length) throw new Error('đơn còn thiếu: ' + miss.join('; '));
      cur.ok(
        `${chuList.length} chủ, ${items.length - chuList.length} thửa đã có trong đơn` +
          (noId.length ? ` · còn ${noId.length} thửa dữ liệu thiếu số thửa/số tờ – bạn tự thêm` : '')
      );

      // 4b. Phiếu đối chiếu: đọc lại cây của đơn (những gì VBDLIS đã lưu) và so từng ô với dữ liệu
      cur = step('Phiếu đối chiếu số liệu');
      {
        const f = (await act('donRead')).find((x) => x.ok);
        const page = f ? parseDon(f) : { chu: [], thua: [] };
        const thuaList = thua.map((t, i) => ({ t, i })).filter((x) => !noId.includes(x.t));
        const sh = buildSheet(tb, page, chuList, thuaList);
        sheet = sh.n.ok || sh.n.bad ? sheetHtml(sh) : '';
        // từ giờ chờ trang báo “Lưu đơn đăng ký thành công” (sau khi BẠN bấm Hoàn tất) → tự đánh dấu TB xong
        S.armed = { tb: String(tb.tb), stage: 'don', at: Date.now(), lech: sh.n.bad };
        const st = S.stage[String(tb.tb)];
        if (st && st.don && st.lech !== sh.n.bad) {
          st.lech = sh.n.bad;
          saveStage(tb.tb);
          renderTop();
        }
        if (sh.n.bad)
          throw new Error(
            `lệch ${sh.n.bad} ô so với dữ liệu (xem phiếu bên dưới) – sửa trên VBDLIS (chọn mục → Sửa) rồi bấm “▶ Chạy cả TB” lại để kiểm tra. Nếu bạn cố ý để khác thì cứ tự bấm “Lưu thông tin đăng ký” rồi “Hoàn tất”`
          );
        if (!sh.n.ok) cur.skip('trang không hiện số liệu trên cây để so – bạn tự kiểm tra từng chủ, từng thửa');
        else
          cur.ok(
            `${sh.n.ok} ô khớp` +
              (sh.n.gap ? ` · ⚠ ${sh.n.gap} ô dữ liệu thiếu – bạn tự điền / tự kiểm tra` : '') +
              (sh.n.na ? ` · ${sh.n.na} ô trang không hiện để so` : '')
          );
      }

      // 5. Chỉ chỗ nút “Lưu thông tin đăng ký” (không bấm)
      cur = step('Nút “Lưu thông tin đăng ký”');
      if (anyOk(await act('highlight', { texts: ['Lưu thông tin đăng ký'], inModal: true })))
        cur.ok('đã tô vàng – bạn kiểm tra rồi tự bấm, sau đó bấm “Hoàn tất” (1 lần là đủ)');
      else cur.skip('không thấy nút – bạn tự bấm “Lưu thông tin đăng ký” rồi “Hoàn tất”');
      cur = null;
      tailOk =
        '<div class="hint">Xong bước Nhập đơn đăng ký: bạn kiểm tra rồi tự bấm <b>Lưu thông tin đăng ký</b>, sau đó <b>Hoàn tất</b> (bấm 1 lần, thấy “Lưu đơn đăng ký thành công” là xong). Khi trang báo câu đó, tiện ích tự đánh dấu TB này <b>✓ Xong</b>.</div>';
    };
```
