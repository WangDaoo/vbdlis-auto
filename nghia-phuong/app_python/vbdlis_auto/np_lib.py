VERSION = 49

JS = r'''/*
 * Thư viện thao tác trang VBDLIS (nghiệp vụ Xã Nghĩa Phương) – chạy trong MAIN world của trang.
 * Mỗi bước được gọi qua window.__vbdNp.run(tenBuoc, thamSo) và luôn trả về {ok, data, log, error}.
 */
(() => {
  const VERSION = 49;
  let DELAY = 2000;
  if (!window.__vbdNpUserHook) {
    window.__vbdNpUserHook = true; window.__vbdNpUserAt = 0;
    ['mousedown', 'keydown', 'wheel', 'touchstart'].forEach((ev) => window.addEventListener(ev, (e) => { if (e.isTrusted) window.__vbdNpUserAt = Date.now(); }, true));
  }
  if (window.__vbdNp && window.__vbdNp.version === VERSION) return;

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const vis = (e) => !!(e && e.isConnected && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const norm = (s) => String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim();
  const low = (s) => norm(s).toLowerCase();
  const q = (sel, root = document) => (root ? root.querySelector(sel) : null);
  const qa = (sel, root = document) => (root ? [...root.querySelectorAll(sel)] : []);
  const J = () => window.jQuery;

  let inDup = false;
  const dupOpen = () => { const j = openJc(); return !!j && /đã được sử dụng/i.test(norm(j.textContent)); };
  async function waitFor(fn, timeout = 15000, step = 200, label = '') {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      try { const v = fn(); if (v) return v; } catch (e) {}
      if (!inDup && dupOpen()) throw new Error('TRÙNG_DLG');
      await sleep(step);
    }
    throw new Error('Hết thời gian chờ: ' + label);
  }

  function must(el, label) { if (!el) throw new Error('Không tìm thấy: ' + label); return el; }

  function click(el) {
    must(el, 'phần tử để bấm');
    try { el.scrollIntoView({ block: 'center' }); } catch (e) {}
    el.click();
  }

  function setVal(el, v, { blur = true } = {}) {
    must(el, 'ô nhập');
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
    try { el.focus(); } catch (e) {}
    setter.call(el, v == null ? '' : String(v));
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
    if (blur) el.dispatchEvent(new Event('blur', { bubbles: true }));
  }

  function readNum(el) {
    let v = '';
    try { if (el.inputmask && el.inputmask.unmaskedvalue) v = String(el.inputmask.unmaskedvalue()); } catch (e) {}
    if (!v) v = String(el.value || '');
    v = v.replace(/[^\d.,-]/g, '');
    if (v.includes('.') && v.includes(',')) v = v.indexOf(',') < v.indexOf('.') ? v.replace(/,/g, '') : v.replace(/\./g, '').replace(',', '.');
    else if (v.includes(',')) v = /,\d{3}$/.test(v) ? v.replace(/,/g, '') : v.replace(',', '.');
    return v === '' ? NaN : parseFloat(v);
  }
  const sameVal = (el, v, numeric) => numeric ? Math.abs(readNum(el) - parseFloat(v)) < 1e-6 : norm(el.value) === norm(v);

  async function fill(el, v, { numeric = false, label = '' } = {}) {
    must(el, label || 'ô nhập');
    const s = String(v);
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    const fire = (t) => el.dispatchEvent(new Event(t, { bubbles: true }));
    try { el.focus(); } catch (e) {}
    try {
      if (el.inputmask && el.inputmask.setValue) el.inputmask.setValue(s);
      else if (J()) J()(el).val(s);
      else setter.call(el, s);
    } catch (e) { setter.call(el, s); }
    fire('change');
    await sleep(150);
    if (sameVal(el, s, numeric)) { fire('blur'); await sleep(100); if (sameVal(el, s, numeric)) return; }
    try { el.focus(); } catch (e) {}
    setter.call(el, ''); fire('input');
    for (const ch of s) {
      const kc = ch.charCodeAt(0);
      el.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: ch, keyCode: kc, which: kc }));
      setter.call(el, el.value + ch);
      el.dispatchEvent(new InputEvent('input', { bubbles: true, data: ch, inputType: 'insertText' }));
      el.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: ch, keyCode: kc, which: kc }));
      await sleep(40);
    }
    fire('change'); fire('blur');
    await sleep(200);
    if (!sameVal(el, s, numeric)) throw new Error(`Không ghi được "${label}": cần "${s}", ô đang là "${el.value}"`);
  }

  function busy(root = document) {
    if (qa('.dataTables_processing, .blockUI, .loading, .spinner, .loader, [class*="processing"]', root)
      .some((e) => vis(e) && e.offsetWidth > 20)) return true;
    return qa('div, span', root).some((e) => vis(e) && e.children.length < 3 && /^Đang xử lý/i.test(norm(e.textContent)));
  }
  async function waitIdle(root, label = 'tải dữ liệu', timeout = 30000) {
    await sleep(300);
    await waitFor(() => !busy(root), timeout, 200, label);
    await sleep(300);
    await waitFor(() => !busy(root), timeout, 200, label);
  }

  const alerts = [];
  const origAlert = window.alert;
  function hookAlert(on) {
    if (on) window.alert = (msg) => { alerts.push(norm(msg)); console.warn('[VBDLIS-Ext] alert bị chặn:', msg); };
    else window.alert = origAlert;
  }
  function takeAlert() { return alerts.length ? alerts.splice(0).join(' | ') : ''; }

  function topModal(prefix) { return qa(`[id^="${prefix}"]`).filter(vis).pop() || null; }
  const byText = (root, sel, text) => qa(sel, root).filter(vis).find((b) => norm(b.textContent) === text);

  const openJc = () => qa('.jconfirm.jconfirm-open').filter(vis).pop() || null;
  function jcInfo(j) {
    return {
      title: norm(q('.jconfirm-title', j) && q('.jconfirm-title', j).textContent),
      text: norm((q('.jconfirm-content', j) || j).textContent).slice(0, 400),
      buttons: qa('.jconfirm-buttons button', j).map((b) => norm(b.textContent)),
      red: /jconfirm-type-red/.test(j.innerHTML) || !!q('.jconfirm-buttons button.btn-red', j),
    };
  }
  function humanDialog(info) {
    return /xac thuc nguoi dung|khong phai la nguoi may|captcha/.test(fold(info.title + ' ' + info.text));
  }
  async function jcClick(j, kind = 'ok') {
    if (humanDialog(jcInfo(j))) throw new Error('S-CAPTCHA Xác thực người dùng');
    let b;
    if (kind === 'ok') {
      b = q('.jconfirm-buttons button.btn-orange', j) ||
        qa('.jconfirm-buttons button', j).find((x) => /đồng ý|ok|có|xác nhận|đóng/i.test(x.textContent)) ||
        q('.jconfirm-buttons button', j);
    } else {
      b = q('.jconfirm-buttons button.btn-default', j);
    }
    click(must(b, 'nút trong hộp thoại'));
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, 'đóng hộp thoại');
    await sleep(DELAY);
  }
  const DUP_RE = /đã tồn tại|trùng|đã có|đã được sử dụng/i;
  async function throwIfDupDialog() {
    const j = openJc(); if (!j) return;
    const info = jcInfo(j);
    if (DUP_RE.test(info.title + ' ' + info.text)) {
      await jcClick(j, 'ok').catch(() => {});
      await waitFor(() => !openJc(), 5000, 150, 'đóng hộp thông báo').catch(() => {});
      throw new Error(`TRÙNG: ${info.title} – ${info.text}`);
    }
  }
  async function dupSoBN(waitMs) {
    if (inDup) return '';
    inDup = true;
    try { return await dupSoBN0(waitMs); } finally { inDup = false; }
  }
  async function dupSoBN0(waitMs) {
    const t0 = Date.now();
    for (;;) {
      const j = openJc();
      if (j) {
        const i = jcInfo(j);
        if (/đã được sử dụng/i.test(i.title + ' ' + i.text)) {
          await jcClick(j, 'ok').catch(() => {});
          await waitFor(() => !openJc(), 5000, 150, 'đóng hộp thông báo').catch(() => {});
          return `TRÙNG: ${i.title} – ${i.text}`;
        }
      }
      if (Date.now() - t0 >= waitMs) return '';
      await sleep(150);
    }
  }
  function inputByLabel(root, re) {
    const lb = qa('label', root).filter(vis).find((l) => re.test(norm(l.textContent).replace(/\s*\*\s*$/, '')));
    if (!lb) return null;
    if (lb.htmlFor) { const x = document.getElementById(lb.htmlFor); if (x) return x; }
    const grp = lb.closest('.form-group, .col, [class*="col-"]') || lb.parentElement;
    return q('input:not([type=hidden]), textarea', grp);
  }
  const ERR_RE = /(khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|^loi\b|\bloi:|vui long|chua chon|chua dap ung|khong co quyen|khong co ma dinh danh|\berror\b|exception)/;
  const fold = (x) => norm(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  const isErrorNotice = (info) => (!!info.red && !/\?|muon|xac nhan|that su/.test(fold(info.title + ' ' + info.text))) ||
    ERR_RE.test(fold(info.title)) || ERR_RE.test(fold(info.text));
  function errHint(info) {
    const t = fold(info.title + ' ' + info.text);
    if (/ma dinh danh/.test(t)) return ' → GỢI Ý: chủ sử dụng trong đơn chưa có mã định danh (CCCD 12 số).';
    if (/chua dap ung nhom/.test(t)) return ' → GỢI Ý: thông tin đăng ký (chủ / thửa) còn thiếu so với yêu cầu nhóm dữ liệu.';
    return '';
  }

  function collectNotices() {
    const out = [];
    const j = openJc(); if (j) out.push(jcInfo(j));
    qa('.jq-toast-single, .toast, .noty_bar, .growl, .bootbox, .swal2-popup').filter(vis)
      .forEach((t) => out.push({ title: 'toast', text: norm(t.textContent).slice(0, 300) }));
    qa('label.error, .field-validation-error').filter(vis)
      .forEach((t) => out.push({ title: 'validate', text: norm(t.textContent).slice(0, 200) }));
    return out;
  }

  async function actAndSettle(btn, doneFn, label, notices, { timeout = 30000, quietMs = 0, allow = null } = {}) {
    click(btn);
    const t0 = Date.now(); let last = Date.now();
    while (Date.now() - t0 < timeout) {
      const j = openJc();
      if (j) {
        const info = jcInfo(j); notices.push(info); last = Date.now();
        if (humanDialog(info)) throw new Error('S-CAPTCHA Xác thực người dùng');
        if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`${label}: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
        if (allow && !allow.test(info.title + ' ' + info.text) && !/thành công/i.test(info.title + ' ' + info.text)) throw new Error(`${label}: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        await jcClick(j, 'ok');
        continue;
      }
      if (quietMs && Date.now() - last > quietMs && Date.now() - t0 > quietMs) { if (!doneFn || doneFn()) return; }
      if (!quietMs && doneFn()) return;
      await sleep(200);
    }
    throw new Error('Hết thời gian chờ: ' + label);
  }

  const ERR_TOAST = /(khong thanh cong|that bai|^loi\b|\b(co|bi|gap|xay ra) loi\b|vui long|chua chon|khong the|khong duoc|khong co quyen|\berror\b)/;
  const ERR_W = /(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi)/;
  const txtSp = (el) => { const p = []; const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n && p.length < 200; n = w.nextNode()) p.push(n.nodeValue); return norm(p.join(' ')); };
  const toastEls = () => qa('.jq-toast-single, .toast, .noty_bar, .growl, .swal2-popup').filter(vis);
  const toastInfo = (t) => ({ title: 'toast', text: txtSp(t).slice(0, 300), cls: String(t.className || '') });
  const toastBad = (x) => ERR_TOAST.test(fold(x.text)) || /toast-error|toast-warning|swal2-error|jq-icon-error|jq-icon-warning/.test(x.cls);
  const toastOk = (x) => !ERR_TOAST.test(fold(x.text)) && (/toast-success|swal2-success|jq-icon-success/.test(x.cls) || /thanh cong/.test(fold(x.text)));
  function newToasts(seen) { const out = []; for (const t of toastEls()) { if (seen.has(t)) continue; seen.add(t); out.push(toastInfo(t)); } return out; }
  const AUTO_F = /cap nhat (lai )?dia chi tai san|giay to tuy than da ton tai|lien ket 3 khoi.*tiep tuc/;
  const ASK_W = /\?|co muon|co chac|ban muon|that su muon|hay khong|xac nhan/;
  const jcBtns = (j) => qa('.jconfirm-buttons button', j).filter((b) => vis(b) && norm(b.textContent) && !/^[×x]$/.test(norm(b.textContent)));
  const jcSole = (j) => { const bs = jcBtns(j); const i = jcInfo(j); return bs.length === 1 && /^(dong y|ok|dong)$/.test(fold(bs[0].textContent)) && !ASK_W.test(fold(i.title + ' ' + i.text)) ? bs[0] : null; };
  async function jcYes(j, re = /^(dong y|co|ok)$/) {
    const b = jcBtns(j).find((x) => re.test(fold(x.textContent)));
    if (!b) return false;
    click(b);
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, 'đóng hộp thoại');
    await sleep(DELAY);
    return true;
  }
  async function clickSettle(btn, doneFn, label, notices, { timeout = 30000, okRe = null, auto = AUTO_F, root = null } = {}) {
    const seen = new Set(toastEls());
    let ok = !okRe;
    click(btn);
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      for (const x of newToasts(seen)) {
        notices.push(x);
        if (toastBad(x)) throw new Error(`${label}: trang báo "${x.text}"${errHint({ title: '', text: x.text })}`);
        if (okRe && okRe.test(fold(x.text))) ok = true;
      }
      const j = openJc();
      if (j) {
        const info = jcInfo(j); const f = fold(info.title + ' ' + info.text);
        notices.push(info);
        if (auto && auto.test(f) && !ERR_W.test(f) && await jcYes(j)) continue;
        if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`${label}: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
        if (okRe && okRe.test(f)) ok = true;
        else if (!/thanh cong/.test(f)) throw new Error(`${label}: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        await jcClick(j, 'ok');
        continue;
      }
      if (ok && (!doneFn || doneFn())) return;
      await sleep(200);
    }
    const errs = root ? qa('label.error, .field-validation-error', root).filter(vis).map((x) => norm(x.textContent)).filter(Boolean) : [];
    throw new Error('Hết thời gian chờ: ' + label + (ok ? '' : ' (chưa thấy thông báo thành công)') + (errs.length ? ' – ô báo: ' + errs.slice(0, 5).join('; ') : ''));
  }

  const s2Items = () => qa('.select2-container--open .select2-results__option')
    .filter((x) => !x.classList.contains('select2-results__message') && !x.classList.contains('loading-results') &&
      x.getAttribute('aria-disabled') !== 'true');

  function typeInto(f, text) {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(f, text);
    f.dispatchEvent(new Event('input', { bubbles: true }));
    f.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'a' }));
  }

  const s2AddBtn = (re) => qa('.select2-container--open .select2-results button, .select2-container--open .select2-results a')
    .filter(vis).find((b) => re.test(norm(b.textContent)));

  async function sel2UI(el, pick, searchText, { addRe = null, addAfter = 2500 } = {}) {
    const $ = J(); const $el = $(el);
    $el.select2('open');
    await waitFor(() => qa('.select2-container--open .select2-results').length, 4000, 100, 'mở dropdown ' + el.name);
    if (searchText != null) {
      const f = await waitFor(() => qa('.select2-container--open .select2-search__field').filter(vis)[0], 3000, 100, 'ô tìm kiếm');
      typeInto(f, searchText);
      await sleep(600);
    }
    const t0 = Date.now(); let addBtn = null;
    const li = await waitFor(() => {
      const x = s2Items().find(pick); if (x) return x;
      if (addRe && Date.now() - t0 >= addAfter) { addBtn = s2AddBtn(addRe); if (addBtn) return addBtn; }
      return null;
    }, 10000, 200, 'lựa chọn phù hợp trong ' + el.name);
    if (addBtn) { click(addBtn); await sleep(600); return { added: true, text: norm(addBtn.textContent) }; }
    const data = $(li).data('data');
    $(li).trigger('mouseenter').trigger('mouseup');
    await sleep(250);
    if (qa('.select2-container--open .select2-results').length) {
      li.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      await sleep(200);
    }
    if (qa('.select2-container--open .select2-results').length) $el.select2('close');
    return data;
  }

  async function sel2(el, want, { verify } = {}) {
    must(el, 'dropdown');
    let opt = null;
    try { opt = await waitFor(() => findOpt(el, want), 20000, 200, `lựa chọn "${want}" trong ${el.name}`); }
    catch (e) {
      const have = [...el.options].filter((o) => o.value && o.value !== '0').slice(0, 8).map((o) => `${o.value}=${norm(o.textContent).slice(0, 40)}`).join('; ');
      throw new Error(`Dropdown "${el.name}" không có lựa chọn "${want}" sau 20 giây (đang có: ${have || 'trống'})`);
    }
    const value = opt.value;
    const ok = verify || (() => String(el.value) === String(value));
    const $ = J();
    if ($ && $(el).data('select2')) {
      try { await sel2UI(el, (li) => { const d = $(li).data('data'); return d && String(d.id) === String(value); }); } catch (e) {}
      if (!ok()) {
        $(el).val(value).trigger('change');
        $(el).trigger({ type: 'select2:select', params: { data: { id: value, text: opt.text, element: opt } } });
      }
    } else {
      el.value = value; el.dispatchEvent(new Event('change', { bubbles: true }));
    }
    await waitFor(ok, 6000, 100, `chọn ${el.name} = ${value}`);
  }

  function caNhanModal() {
    return topModal('mdlCaNhanChiTiet-') ||
      qa('[id^="mdlChiTietChuSuDung-"]').filter(vis).filter((m) => q('[id^="btnSaveCaNhan-"]', m) && q('[id^="vModuleCaNhanChiTiet"]', m)).pop() || null;
  }
  async function fillCaNhan(cm, a, log, who) {
    await sleep(700);
    setVal(must(q('input[name="hoTen"]', cm), 'Họ tên'), a.hoTen);
    if (a.ngaySinh && !a.onlyNamSinh) await fill(q('input[name="ngaySinh"]', cm), a.ngaySinh, { label: 'Ngày sinh' });
    await sleep(300);
    const ns = q('input[name="namSinh"]', cm) || inputByLabel(cm, /^Năm sinh\s*:?$/i);
    if (a.onlyNamSinh && a.namSinh && !ns) throw new Error('Không tìm thấy ô Năm sinh trong popup Thông tin cá nhân');
    if (ns && a.namSinh && ns.value !== a.namSinh) await fill(ns, a.namSinh, { label: 'Năm sinh' });
    if (a.onlyNamSinh && ns && a.namSinh && norm(ns.value) !== a.namSinh) throw new Error(`Không ghi được Năm sinh (${a.namSinh})`);
    const gt = must(q('input[type="checkbox"][name="gioiTinh"]', cm), 'ô Giới tính');
    if (gt.checked !== a.gioiTinhNam) { click(gt); await waitFor(() => gt.checked === a.gioiTinhNam, 3000, 100, 'giới tính'); }
    if (a.cccd) await fill(q('input[name="soGiayTo"]', cm), a.cccd, { label: 'Số giấy tờ' });
    const mdd = q('input[name="maSoDinhDanh"]', cm);
    if (mdd && /^\d{12}$/.test(a.cccd || '') && norm(mdd.value) !== a.cccd) { setVal(mdd, a.cccd); log.push('Mã số định danh = ' + a.cccd); }
    if (a.diaChiChiTiet) {
      const tdp = q('select[name="toDanPhoId"]', cm);
      if (a.thon && tdp) { try { await sel2Search(tdp, a.thon, log); } catch (e) { log.push(`Tổ dân phố "${a.thon}": ${e.message} – bỏ qua`); } }
      await sleep(400);
      const dct = must(q('input[name="diaChiChiTiet"]', cm), 'ô Địa chỉ chi tiết');
      setVal(dct, a.diaChiChiTiet); await sleep(200);
      if (norm(dct.value) !== norm(a.diaChiChiTiet)) throw new Error(`Không ghi được Địa chỉ chi tiết của ${who}`);
    } else if (a.thon && q('select[name="toDanPhoId"]', cm)) await sel2Search(q('select[name="toDanPhoId"]', cm), a.thon, log);
    if (norm(q('input[name="hoTen"]', cm).value) !== norm(a.hoTen)) throw new Error(`Họ tên ${who} không khớp`);
    { const sg = norm(q('input[name="soGiayTo"]', cm).value);
      if (a.cccd && sg !== a.cccd) throw new Error(`Số giấy tờ ${who} không khớp`);
      if (!a.cccd && sg) log.push(`${who}: trang tự điền sẵn "${sg}" – giữ nguyên`); }
    if (gt.checked !== a.gioiTinhNam) throw new Error(`Giới tính ${who} không khớp`);
    log.push(`Đã điền ${who}: ${a.hoTen}`);
  }
  async function saveCaNhan(cm, notices, log) {
    click(must(q('[id^="btnSaveCaNhan-"]', cm), 'nút Lưu cá nhân'));
    const r = await waitFor(() => { const j = openJc(); if (j) return { j }; if (!vis(cm)) return { closed: true }; return null; }, 25000, 200, 'lưu cá nhân');
    if (r.j) {
      const info = jcInfo(r.j); notices.push(info);
      if (/đã tồn tại/i.test(info.text)) { log.push('CCCD đã tồn tại → ĐỒNG Ý'); await jcClick(r.j, 'ok'); }
      else throw new Error(`Lưu cá nhân: ${info.title} – ${info.text}`);
      await waitFor(() => !vis(cm), 20000, 200, 'đóng popup cá nhân');
    }
  }

  async function pickFileVia(trigger, file, fallbackInput) {
    const P = HTMLInputElement.prototype; const oc = P.click, osp = P.showPicker;
    let used = null;
    const fake = function () {
      if (this.type !== 'file') return oc.apply(this, arguments);
      const dt = new DataTransfer(); dt.items.add(file); this.files = dt.files; used = this;
      setTimeout(() => { this.dispatchEvent(new Event('input', { bubbles: true })); this.dispatchEvent(new Event('change', { bubbles: true })); }, 0);
    };
    P.click = fake; if (osp) P.showPicker = fake;
    try {
      if (trigger) { click(trigger); try { await waitFor(() => used, 4000, 100, 'ô chọn file'); } catch (e) {} }
    } finally { P.click = oc; if (osp) P.showPicker = osp; }
    if (!used) {
      const fi = must(typeof fallbackInput === 'function' ? fallbackInput() : fallbackInput, 'ô chọn file (input type=file)');
      const dt = new DataTransfer(); dt.items.add(file); fi.files = dt.files;
      fi.dispatchEvent(new Event('change', { bubbles: true }));
      used = fi;
      return 'input';
    }
    return 'button';
  }
  const b64File = (d) => { const bin = atob(d.b64); const bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); return new File([bytes], d.fileName, { type: d.mime || 'application/pdf' }); };

  function findOpt(el, want) {
    const w = norm(want).toLowerCase(); if (!w) return null;
    const os = [...el.options];
    return os.find((o) => String(o.value) === String(want)) ||
      os.find((o) => norm(o.textContent).toLowerCase() === w) ||
      os.find((o) => o.value && o.value !== '0' && norm(o.textContent).toLowerCase().startsWith(w)) || null;
  }
  const isOpt = (el, want) => { const o = el && findOpt(el, want); return !!o && String(el.value) === String(o.value); };

  async function sel2Search(el, text, log) {
    must(el, 'dropdown tìm kiếm');
    const term = low(text);
    const $ = J();
    const esc = String(text).normalize('NFC').trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const addRe = new RegExp('^\\+?\\s*Thêm\\s+tổ\\s+dân\\s+phố\\s*["“”\']?\\s*' + esc + '\\s*["“”\']?$', 'i');
    const core = (x) => low(x).replace(/^(thôn|tổ dân phố|tdp|tổ|xóm|khu phố|khu|làng|ấp|bản)\s+/, '').trim();
    const T = core(text);
    const score = (x) => { const c = core(x); return !T ? 0 : c === T ? 4 : c.startsWith(T + ' ') ? 2 : c.includes(T) ? 1 : 0; };
    const liOk = (li) => { const d = $(li).data('data'); return d && d.id !== '' && d.id != null && String(d.id) !== '0' ? d : null; };
    const t0 = Date.now();
    const pick = (li) => {
      const d = liOk(li); if (!d) return false;
      const best = Math.max(0, ...s2Items().map((x) => { const e = liOk(x); return e ? score(e.text) : 0; }));
      if (!best || score(d.text) !== best) return false;
      if (best >= 4) return true;
      if (Date.now() - t0 < 3000 || s2AddBtn(addRe)) return false;
      return true;
    };
    let data = null;
    try { data = await sel2UI(el, pick, text, { addRe, addAfter: 3200 }); } catch (e) {}
    if (data && data.added) {
      if (log) log.push(`Tổ dân phố "${text}" chưa có → bấm “${data.text}”`);
      const rendered = () => { const c = el.nextElementSibling; const r = c && c.querySelector && c.querySelector('.select2-selection__rendered'); return low(r ? r.textContent : ''); };
      const okAdd = () => (el.value && el.value !== '0') || low(el.selectedOptions[0] ? el.selectedOptions[0].text : '').includes(term) || rendered().includes(term);
      const jcAdd = () => { const j = openJc(); if (!j) return null; const i = jcInfo(j); return /thêm tổ dân phố/i.test(i.text) && low(i.text).includes(term) ? j : null; };
      const r1 = await waitFor(() => (okAdd() ? 'ok' : jcAdd()), 6000, 150, 'hỏi xác nhận thêm tổ dân phố').catch(() => null);
      if (r1 && r1 !== 'ok') { await jcClick(r1, 'ok'); }
      else if (!r1 && openJc()) {
        const i = jcInfo(openJc());
        throw new Error(`Đã bấm “${data.text}” nhưng hiện hộp thoại lạ “${i.title}: ${i.text.slice(0, 150)}”`);
      }
      await waitFor(okAdd, 10000, 200, 'thêm tổ dân phố ' + text);
      if (qa('.select2-container--open .select2-results').length) J()(el).select2('close');
      return data;
    }
    if (!el.value || el.value === '0') {
      const cand = [...el.options].filter((o) => o.value && o.value !== '0' && score(o.text) > 0).sort((a, b) => score(b.text) - score(a.text));
      const opt = cand[0];
      if (!opt) throw new Error(`Không tìm thấy tổ dân phố/thôn "${text}"`);
      $(el).val(opt.value).trigger('change');
      $(el).trigger({ type: 'select2:select', params: { data: { id: opt.value, text: opt.text, element: opt } } });
      data = { id: opt.value, text: opt.text };
    }
    await waitFor(() => el.value && el.value !== '0', 6000, 100, 'chọn thôn ' + text);
    return data;
  }

  function resolveMdsd(sel, text) {
    const t = norm(text);
    const opts = [...sel.options].filter((o) => o.value && o.value !== '0');
    const byVal = opts.find((o) => o.value.toUpperCase() === t.toUpperCase());
    if (byVal) return byVal.value;
    const m = t.match(/^([A-ZĐ]{3})\b/i);
    if (m) { const o = opts.find((x) => x.value.toUpperCase() === m[1].toUpperCase()); if (o) return o.value; }
    const lt = low(t);
    const nameOf = (o) => { const mm = norm(o.text).match(/\((.*)\)\s*$/); return low(mm ? mm[1] : o.text); };
    let hit = opts.filter((o) => nameOf(o) === lt);
    if (hit.length === 1) return hit[0].value;
    hit = opts.filter((o) => nameOf(o).includes(lt) || lt.includes(nameOf(o)));
    if (hit.length === 1) return hit[0].value;
    return null;
  }

  function panelTree(btnSel) {
    const b = q(btnSel); if (!b) return null;
    let c = b.parentElement;
    for (let i = 0; i < 8 && c; i++, c = c.parentElement) { const t = q('.jstree', c); if (t) return t; }
    return null;
  }
  function taiSanNodes() {
    const t = panelTree('#btnThemTaiSan'); if (!t) return [];
    let lis = qa('li.jstree-node[aria-level="1"]', t);
    if (!lis.length) lis = qa(':scope > ul > li', t);
    return lis.map((li) => norm((li.querySelector(':scope > a') || li).textContent))
      .filter((x) => !/Không có dữ liệu/i.test(x));
  }
  const hasSoBN = (text, soBN) => new RegExp(String(soBN).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![\\d.])').test(text);
  const cccdCount = (text, cccd) => (String(text || '').match(new RegExp(`(^|\\D)${cccd}(?=\\D|$)`, 'g')) || []).length;
  const nameCount = (text, name) => {
    const n = norm(name).normalize('NFC');
    if (!n) return 0;
    const esc = n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp('(^|[^\\p{L}])' + esc + '(?!\\s*\\p{L})', 'giu');
    return (norm(text).normalize('NFC').match(re) || []).length;
  };
  const personCount = (text, p) => (p.cccd ? cccdCount(text, p.cccd) : nameCount(text, p.hoTen));
  const hasPerson = (text, p) => personCount(text, p) > 0;
  const idOf = (p) => (p.cccd ? `CCCD ${p.cccd}` : 'không CCCD');
  const parcelKey = (thua, to) => `${norm(thua)} (${norm(to)})`;
  const nodeHas = (n, thua, to) => n.includes(' ' + parcelKey(thua, to) + ' ') || n.includes('_ ' + parcelKey(thua, to)) || n.includes(parcelKey(thua, to) + ' -');
  function parseNode(n) {
    const m = n.match(/(\S+)\s+\((\S+)\)\s*-\s*Diện tích:\s*([\d.,]+)/);
    return m ? { thua: m[1], to: m[2], dienTich: m[3].replace(/[.,]+$/, '') } : null;
  }
  function numCands(s) {
    s = String(s || '').trim();
    const out = new Set();
    [s.replace(/,/g, ''), s.replace(/\./g, '').replace(',', '.'), s.replace(',', '.')]
      .forEach((x) => { const v = parseFloat(x); if (!isNaN(v)) out.add(v); });
    return [...out];
  }
  const sameArea = (shown, excel) => numCands(shown).some((v) => Math.abs(v - parseFloat(excel)) < 1e-6);

  const flatData = (d) => {
    const out = {};
    const put = (k, v) => { if (v == null || typeof v === 'object' || typeof v === 'function') return; const s = norm(v); if (s) out[k] = s.slice(0, 300); };
    Object.keys(d || {}).forEach((k) => {
      const v = d[k];
      if (v && typeof v === 'object' && !Array.isArray(v)) Object.keys(v).forEach((k2) => put(k + '.' + k2, v[k2]));
      else if (Array.isArray(v)) v.slice(0, 20).forEach((x, i) => { if (x && typeof x === 'object') Object.keys(x).forEach((k2) => put(`${k}[${i}].${k2}`, x[k2])); else put(`${k}[${i}]`, x); });
      else put(k, v);
    });
    return out;
  };

  const QT = '#modalQuyTrinhXuLy';
  async function ensureTicks(codes, log) {
    const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 90000, 200, 'popup Quy trình xử lý');
    await sleep(DELAY);
    for (const code of codes) {
      const cb = await waitFor(() => q(`input[type="checkbox"][data-actioncode="${code}"]`, m), 60000, 200, 'ô Đã xử lý ' + code);
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 4000, 100, 'tick ' + code); log && log.push('Đã tick Đã xử lý: ' + code); }
    }
    return qa('tbody tr', m).map((r) => norm(r.cells[1] && r.cells[1].textContent) + (q('input[type=checkbox]', r) && q('input[type=checkbox]', r).checked ? ' [x]' : ' [ ]'));
  }

  const STEPS = {
    async ping() { return true; },
    async whoAmI() {
      const x = qa('a, span, b, strong, div, li').filter((e) => e.children.length === 0 && vis(e) && e.getBoundingClientRect().top < 90)
        .map((e) => norm(e.textContent)).find((t) => /^[a-z][\w.@-]{2,49}$/i.test(t) && /[\d._@]/.test(t));
      return { user: x || '' };
    },
    async A_fill(a, log) {
      await waitFor(() => q('select[name="xaId"]') && q('select[name="quytrinh"]') && q('#hoTenNguoiNopHoSo'), 25000, 200, 'form Tiếp nhận hồ sơ');
      await sleep(500);
      const xa = q('select[name="xaId"]');
      if (!isOpt(xa, a.xaId)) { await sel2(xa, a.xaId); log.push('Chọn phường/xã ' + a.xaId); await sleep(800); }
      const hasRow = () => qa('#tblDanhSachQuyTrinh tbody tr').some((r) => r.cells.length > 2 && !/Vui lòng/i.test(r.textContent));
      if (!hasRow()) {
        await sel2(q('select[name="quytrinh"]'), a.quyTrinh, { verify: hasRow });
        log.push('Chọn quy trình ' + a.quyTrinh);
      }
      await waitIdle(document.body, 'tải quy trình');
      const n = qa('#tblDanhSachQuyTrinh tbody tr').filter((r) => r.cells.length > 2).length;
      if (n !== 1) throw new Error('Bảng quy trình có ' + n + ' dòng (mong đợi 1)');
      const start = q('#tblDanhSachQuyTrinh input.chkIsStartFirst');
      if (start && !start.checked) click(start);
      await fill(q('input[name="soBienNhan"]'), a.soBN, { label: 'Số biên nhận' });
      setVal(q('#hoTenNguoiNopHoSo'), a.hoTen);
      if (a.giayChungMinh) { const g = q('input[name="giayChungMinh"]'); if (g) await fill(g, a.giayChungMinh, { label: 'Số giấy tờ người nộp' }); }
      if (a.diaChiNguoiNop) { const d = q('input[name="diachi"]'); if (d) setVal(d, a.diaChiNguoiNop); }
      await sleep(300);
      { const t0 = Date.now(); while (Date.now() - t0 < 2500) { await throwIfDupDialog(); await sleep(250); } }
      if (norm(q('input[name="soBienNhan"]').value) !== norm(a.soBN)) throw new Error('Không ghi được Số biên nhận');
      if (norm(q('#hoTenNguoiNopHoSo').value) !== norm(a.hoTen)) throw new Error('Không ghi được Họ tên người nộp');
      return { henTra: (q('input[name="ngayhenTra"]') || {}).value };
    },
    async A_taiSanAddr(a, log) {
      const inp = inputByLabel(document, /^Địa chỉ tài sản$/i);
      if (!inp) { log.push('Không thấy ô Địa chỉ tài sản – bỏ qua'); return { skipped: true }; }
      if (norm(inp.value) !== norm(a.diaChi)) { setVal(inp, a.diaChi); await sleep(200); }
      if (norm(inp.value) !== norm(a.diaChi)) throw new Error('Không ghi được Địa chỉ tài sản');
      log.push('Địa chỉ tài sản: ' + a.diaChi);
      return {};
    },
    async A_addThua(a, log) {
      await throwIfDupDialog();
      const tbl = q('#tbThuaDat');
      const hasRow = () => !!tbl && qa('tbody tr', tbl).some((r) => r.cells.length > 3 && norm(r.cells[1].textContent) === String(+a.thua) && norm(r.cells[2].textContent) === String(+a.to));
      if (hasRow()) { log.push(`Thửa ${a.thua} tờ ${a.to} đã có trong Thông tin tài sản – bỏ qua`); return { skipped: true }; }
      click(must(q('#btnOpenFormAddThuaDat'), 'nút + Thêm thửa đất'));
      const f = await waitFor(() => { const x = q('#frmAddThuaDat'); return vis(x) ? x : null; }, 90000, 200, 'popup Thêm thửa đất');
      await sleep(500);
      await fill(must(q('input[name="soThua"]', f), 'ô Số thứ tự thửa'), a.thua, { label: 'Số thứ tự thửa' });
      await fill(must(q('input[name="soTo"]', f), 'ô Số hiệu tờ bản đồ'), a.to, { label: 'Số hiệu tờ bản đồ' });
      await fill(must(q('input[name="dienTich"]', f), 'ô Diện tích'), String(a.dienTich), { numeric: true, label: 'Diện tích' });
      const dc = must(q('input[name="diaChi"]', f), 'ô Địa chỉ (Thêm thửa đất)');
      if (a.diaChi) { setVal(dc, a.diaChi); await sleep(200); }
      if (!norm(dc.value)) throw new Error('Ô Địa chỉ của thửa trống');
      await sleep(300);
      click(must(q('#btnAddThuaDat', f), 'nút Lưu (Thêm thửa đất)'));
      const t0 = Date.now();
      while (Date.now() - t0 < 20000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); log.push(`Hộp thoại: ${info.title} – ${info.text}`);
          if (/thửa/i.test(info.title + ' ' + info.text) && /đã tồn tại|trùng|đã có/i.test(info.title + ' ' + info.text) && !/số biên nhận/i.test(info.text)) {
            await jcClick(j, 'ok').catch(() => {});
            for (let k = 0; k < 3 && vis(f); k++) {
              const c = q('#btnCancelAddThuaDat', f) || q('.close, [data-dismiss="modal"]', q('#modalAddThuaDat'));
              if (!c) break;
              click(c); await sleep(600);
              const j2 = openJc(); if (j2) await jcClick(j2, 'ok').catch(() => {});
            }
            return { dupParcel: true, notice: info };
          }
          if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Thêm thửa đất: ${info.title} – ${info.text}`); }
          await jcClick(j, 'ok');
          continue;
        }
        const other = qa('.modal').filter(vis).find((x) => x.id !== 'modalAddThuaDat' && /biến động|giấy chứng nhận|gcn/i.test(norm(x.textContent)));
        if (other) {
          const x = byText(other, 'button, a.btn', 'Đóng') || q('.close, [data-dismiss="modal"]', other);
          if (x) { click(x); await sleep(500); }
          for (let k = 0; k < 3 && vis(f); k++) {
            const c = q('#btnCancelAddThuaDat', f) || q('.close, [data-dismiss="modal"]', q('#modalAddThuaDat'));
            if (!c) break;
            click(c); await sleep(500);
          }
          return { dupParcel: true, notice: { title: 'Thửa biến động', text: 'Thửa đã có GCN biến động – bỏ qua' } };
        }
        const bad = qa('label.error, .field-validation-error', f).filter(vis).map((x) => norm(x.textContent)).filter(Boolean);
        if (bad.length) throw new Error('Popup Thêm thửa đất báo: ' + bad.join('; '));
        if (!vis(f) && hasRow()) break;
        await sleep(250);
      }
      if (vis(f)) throw new Error('Popup Thêm thửa đất chưa đóng sau khi Lưu');
      await sleep(600);
      const j2 = openJc();
      if (j2) {
        const info = jcInfo(j2);
        if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j2, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
        await jcClick(j2, 'ok');
      }
      if (!hasRow()) throw new Error(`Đã Lưu nhưng bảng Thông tin tài sản chưa có thửa ${a.thua} tờ ${a.to}`);
      return { added: true };
    },
    async A_checkThua(a, log) {
      const rows = qa('#tbThuaDat tbody tr').filter((r) => r.cells.length > 3).map((r) => ({ thua: norm(r.cells[1].textContent), to: norm(r.cells[2].textContent) }));
      const mine = new Set(a.parcels.map((t) => `${+t.to}/${+t.thua}`));
      const foreign = rows.filter((r) => !mine.has(`${+r.to}/${+r.thua}`));
      if (foreign.length) throw new Error('Bảng thửa ở Tiếp nhận có thửa không thuộc hồ sơ này: ' + foreign.map((r) => `${r.thua}/${r.to}`).join(', '));
      return { count: rows.length };
    },
    async A_save(a, log) {
      click(must(q('#btnSaveDKHoSo'), 'nút Lưu hồ sơ'));
      const j = await waitFor(() => openJc() || (collectNotices().find((n) => n.title === 'validate') ? 'invalid' : null), 15000, 150, 'hộp xác nhận thêm mới');
      if (j === 'invalid') throw new Error('Form báo thiếu dữ liệu: ' + collectNotices().map((n) => n.text).join('; '));
      const info = jcInfo(j); log.push('Hộp thoại: ' + info.title);
      if (!/THÊM MỚI/i.test(info.title)) {
        if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
        throw new Error(`Hộp thoại không mong đợi: ${info.title} – ${info.text}`);
      }
      await jcClick(j, 'ok');
      await sleep(600);
      await throwIfDupDialog();
      await waitFor(() => vis(q('#btnXuLyHoSo')), 90000, 300, 'nút Xử lý hồ sơ');
      await throwIfDupDialog();
      return info;
    },
    async A_openWorkflow(a, log) {
      const b = await waitFor(() => { const x = q('#btnXuLyHoSo'); return vis(x) ? x : null; }, 90000, 200, 'nút Xử lý hồ sơ');
      click(b);
      return await ensureTicks(['TiepNhan'], log);
    },
    async W_chuyenTiep(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      const btnCT = await waitFor(() => qa('button.btnWorkflowCommand', m).find((b) => vis(b) && /^Chuyển tiếp$/i.test(norm(b.textContent))), 45000, 250, 'nút Chuyển tiếp');
      click(must(btnCT, 'nút Chuyển tiếp'));
      const um = await waitFor(() => topModal('modalSelectUser-') || openJc(), 90000, 200, 'popup Chọn người xử lý');
      if (um.classList && um.classList.contains('jconfirm')) { const i = jcInfo(um); throw new Error(`Chuyển tiếp bị chặn: ${i.title} – ${i.text}`); }
      await sleep(DELAY);
      {
        const rows = () => qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um);
        const umBusy = () => qa('.dataTables_processing, .blockUI.blockOverlay', um).some(vis);
        const isEmpty = () => { if (umBusy()) return false; const r = rows().filter(vis); return r.length === 1 && r[0].cells.length === 1 && /^(khong co du lieu|khong tim thay)/.test(fold(r[0].textContent)); };
        let t0 = Date.now(), emptyAt = 0, reloads = 0;
        for (;;) {
          if (rows().some((r) => r.cells.length > 2)) break;
          if (isEmpty()) {
            if (!emptyAt) emptyAt = Date.now();
            else if (Date.now() - emptyAt >= 1500) {
              const link = qa('a, button, span, label', um).find((x) => vis(x) && !q('a, button', x) && /^tai lai danh sach tai khoan$/.test(fold(x.textContent)));
              if (!link) throw new Error('Danh sách cán bộ trống và không thấy nút "Tải lại danh sách tài khoản"');
              if (reloads >= 3) throw new Error('Danh sách cán bộ vẫn trống sau 3 lần "Tải lại danh sách tài khoản"');
              reloads++;
              log.push(`Danh sách cán bộ trống – bấm "Tải lại danh sách tài khoản" (lần ${reloads})`);
              click(link); emptyAt = 0; t0 = Date.now();
              await sleep(800);
              continue;
            }
          } else emptyAt = 0;
          if (Date.now() - t0 > 90000) throw new Error('Hết thời gian chờ: danh sách cán bộ');
          await sleep(200);
        }
      }
      const act = q('#cbbActivity', um);
      const actText = norm(act && act.selectedOptions[0] && act.selectedOptions[0].text);
      if (a.expectActivity && !actText.includes(a.expectActivity)) throw new Error(`Bước tiếp theo là "${actText}", không phải "${a.expectActivity}"`);
      { const st = fold(actText); if (!/\(tiep theo\)/.test(st) || /tra ve|\(truoc\)/.test(st)) throw new Error(`Ô bước nhận đang là "${actText || 'trống'}", không phải bước "(Tiếp theo)"`); }
      const sig = () => qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).map((r) => norm(r.textContent)).join('|');
      { let prev = ''; const t0 = Date.now(); for (;;) { const x = sig(); if (x && x === prev) break; prev = x; if (Date.now() - t0 > 15000) break; await sleep(700); } }
      const acc = (x) => norm(x).toLowerCase();
      let hits = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => [...r.cells].some((c) => acc(c.textContent) === acc(a.username)));
      let who = a.username;
      if (hits.length === 0 && a.expectActivity === 'Trả kết quả') {
        const data = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => r.cells.length > 2);
        if (data.length === 1) {
          hits = data;
          who = norm([...data[0].cells].map((c) => norm(c.textContent)).filter(Boolean).slice(0, 3).join(' ')).slice(0, 80) || '1 dòng';
        }
      }
      if (hits.length !== 1) throw new Error(hits.length ? `Thấy ${hits.length} dòng tài khoản ${a.username}` : `Không có tài khoản ${a.username} trong danh sách người nhận (${actText})`);
      const row = hits[0];
      if (!vis(row)) throw new Error(`Dòng tài khoản ${a.username} đang bị ẩn`);
      if (!row.classList.contains('selectUser')) { click(row.cells[1] || row); await waitFor(() => row.classList.contains('selectUser'), 5000, 100, 'chọn ' + a.username); }
      await sleep(800);
      const sel = qa('#frmChuyenTiepHoSo_tbUsers tbody tr.selectUser', um);
      if (sel.length !== 1 || sel[0] !== row) throw new Error(`Đang có ${sel.length} dòng được chọn – chỉ được chọn đúng ${a.username}`);
      log.push(`Người nhận: ${who} – bước "${actText}"`);
      return { activity: actText, user: who };
    },
    async W_execute(a, log) {
      const um = must(topModal('modalSelectUser-'), 'popup Chọn người xử lý');
      if (!q('#frmChuyenTiepHoSo_tbUsers tbody tr.selectUser', um)) throw new Error('Chưa chọn người nhận');
      const notices = [];
      await actAndSettle(must(q('#btnExecuteCommand', um), 'nút Thực thi'), () => !vis(um), 'Thực thi chuyển tiếp', notices, { timeout: 40000, allow: /chuyển|thực thi|xử lý|tiếp theo/i });
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      await sleep(DELAY);
      return { notices };
    },
    async L_search(a, log) {
      const inp = await waitFor(() => q('#txtTraCuuHoSoTiepNhan'), 90000, 200, 'ô Số biên nhận');
      await sleep(500);
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 90000, 250, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 60000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      await waitFor(() => api.settings()[0].json !== undefined, 90000, 200, 'bảng hồ sơ tải dữ liệu');
      const oldRow = q('#tblTraCuuHoSoTiepNhan tbody tr');
      const oldText = oldRow ? norm(oldRow.textContent) : '';
      let refreshed = false;
      $(t).off('draw.dt.npSearch').one('draw.dt.npSearch', () => {refreshed=true;});
      setVal(inp, a.soBN, { blur: false });
      click(must(q('#btnTraCuuHoSoTiepNhan'), 'nút tìm'));
      await sleep(1200);
      const busy2 = () => qa('.dataTables_processing').some(vis);
      const r = await waitFor(() => {
        if (busy2() || norm(inp.value) !== norm(a.soBN)) return null;
        const firstRow = q('#tblTraCuuHoSoTiepNhan tbody tr');
        if (!firstRow || (!refreshed && firstRow === oldRow && norm(firstRow.textContent) === oldText)) return null;
        const rows = qa('#tblTraCuuHoSoTiepNhan tbody tr');
        const hit = rows.find((x) => hasSoBN(x.textContent, a.soBN));
        if (hit) return { row: hit };
        if (rows.length === 1 && /Không tìm thấy|Không có dữ liệu/i.test(rows[0].textContent)) return { none: true };
        return null;
      }, 90000, 300, 'kết quả tìm kiếm');
      if (r.none) { await sleep(1200); if (!busy2() && qa('#tblTraCuuHoSoTiepNhan tbody tr').some((x) => hasSoBN(x.textContent, a.soBN))) return await this.L_search(a, log); }
      if (r.none) return { found: false };
      const txt = norm(r.row.textContent);
      const m = txt.match(/Bước XL:\s*(.+?)\s*CB chuyển/);
      return { found: true, buocXL: m ? m[1] : '', text: txt.slice(0, 300) };
    },
    async L_openWorkflow(a, log) {
      const row = must(qa('#tblTraCuuHoSoTiepNhan tbody tr').find((x) => hasSoBN(x.textContent, a.soBN)), 'dòng hồ sơ ' + a.soBN);
      if (!row.classList.contains('selected')) { click(row.cells[2] || row.cells[0] || row); await waitFor(() => row.classList.contains('selected'), 6000, 100, 'chọn dòng hồ sơ'); }
      await sleep(400);
      click(must(q('#btnXuly'), 'nút Xử lý hồ sơ'));
      await waitFor(() => vis(q(QT)) && qa(`${QT} input[type="checkbox"][data-actioncode]`).length, 90000, 200, 'popup Quy trình xử lý');
      await sleep(DELAY);
      if (a.waitCode && !q(`${QT} [data-actioncode="${a.waitCode}"]`)) throw new Error('Hồ sơ không có tác vụ ' + a.waitCode);
      return { tasks: qa(`${QT} tbody tr`).map((r) => norm(r.cells[1] && r.cells[1].textContent)) };
    },
    async L_rows(a, log) {
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 90000, 200, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 60000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      await waitFor(() => api.settings()[0].json !== undefined, 90000, 200, 'bảng hồ sơ tải dữ liệu');
      await waitIdle(document, 'bảng hồ sơ tải dữ liệu');
      const drawn = async (fn, label) => {
        let rendered = false;
        const previous = q('#tblTraCuuHoSoTiepNhan tbody tr');
        $(t).off('draw.dt.npReady').one('draw.dt.npReady', () => {rendered=true;});
        fn();
        await waitFor(() => rendered || (previous && !previous.isConnected), 90000, 200, label);
        await waitIdle(document, label);
      };
      if (api.page.len() > 10) await drawn(() => api.page.len(10).draw(), 'hiện 10 dòng/trang');
      if (api.page.info().page !== 0) await drawn(() => api.page('first').draw('page'), 'về trang đầu');
      const rows = [];
      const max = Math.max(1, Math.min(Number(a.maxPages) || 60, 200));
      for (let guard = 0; guard < max; guard++) {
        const nodes = api.rows({ page: 'current' }).nodes().toArray();
        api.rows({ page: 'current' }).data().toArray().forEach((d, i) => {
          const soBN = norm(d && d.soBienNhan);
          if (soBN && rows.some((y) => y.soBN === soBN)) return;
          rows.push({ soBN, state: norm((d && (d.StateName || (d.state && d.state.State))) || ''), stateTitle: norm(d && d.state && d.state.Title),
                      text: norm(nodes[i] && nodes[i].textContent).slice(0, 600), data: flatData(d) });
        });
        const info = api.page.info();
        if (info.page >= info.pages - 1) break;
        if (guard === max - 1) break;
        await drawn(() => api.page('next').draw('page'), 'trang ' + (info.page + 2));
      }
      const info = api.page.info();
      log.push(`Đọc ${rows.length}/${info.recordsDisplay} hồ sơ trong danh sách`);
      return { total: info.recordsDisplay, rows };
    },
    async B_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      click(must(q(`a.btnXuLyTacVu[data-actioncode="${a.code}"]`, m), 'Xử lý tác vụ ' + a.code));
      const R = '#mdlRemoteForm';
      if (a.code === 'NhapDangKy') {
        await waitFor(() => vis(q(R)) && vis(q('#btnThemTaiSan')) && q(`${R} input[name="maDon"]`), 90000, 300, 'popup Nhập đơn đăng ký');
        const maDonEl = () => q(`${R} input[name="maDon"]`);
        await waitFor(() => maDonEl() && norm(maDonEl().value), 60000, 400, 'Mã đơn được điền');
        await waitIdle(q(R), 'tải đơn đăng ký');
        await sleep(DELAY + 1000);
        const maDon = maDonEl().value;
        if (a.soBN && norm(maDon) !== norm(a.soBN)) throw new Error(`Mã đơn "${maDon}" khác số biên nhận "${a.soBN}"`);
        return { maDon };
      }
      await waitFor(() => vis(q(R)) && vis(q('#txtFileName')) && vis(q('#btnNewFile')), 30000, 300, 'popup Giấy tờ đính kèm');
      await waitIdle(q(R), 'tải danh sách giấy tờ');
      await sleep(DELAY + 1000);
      await waitIdle(q(R), 'tải danh sách giấy tờ');
      return {};
    },
    async B_donInfo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, a.dieuKienCapGiay)) { await sel2(dk, a.dieuKienCapGiay); }
      const cb = must(q('#chkdangKyLanDau'), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); }
      return { chu: norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), thua: taiSanNodes() };
    },
    async B_addHGD(a, log) {
      const tree = panelTree('#btnThemChuSuDung');
      if (tree && hasPerson(norm(tree.textContent), a)) { return { skipped: true }; }
      const household = () => {
        const dlg = topModal('mdlChiTietChuSuDung-');
        return dlg && q('[id^="btnSaveHoGiaDinh-"]', dlg) ? dlg : null;
      };
      let hm = household();
      if (!hm) {
        const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
        click(btn);
        const item = await waitFor(() => { const x = btn.parentElement.querySelector(`.dropdown-menu a[data-value="${a.loaiChu}"]`); return vis(x) ? x : null; }, 5000, 100, 'menu Hộ gia đình');
        click(item);
        hm = await waitFor(household, 90000, 200, 'popup Hộ gia đình');
      }
      if (hasPerson(norm(hm.textContent), a) || caNhanModal()) throw new Error('Cửa sổ đang có dữ liệu chủ hộ. Kiểm tra trước khi lưu tiếp.');
      await sleep(700);
      await sel2Search(q('select[name="toDanPhoId"]', hm), a.thon, log);
      let plus = null;
      const label = qa('*', hm).find((e) => [...e.childNodes].filter((n) => n.nodeType === 3).map((n) => n.textContent).join('').trim() === 'Chủ hộ');
      for (let c = label, i = 0; c && i < 4 && !plus; c = c.parentElement, i++) {
        plus = qa('.btn-green, .btn-success', c).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      }
      if (!plus) plus = qa('.btn-green, .btn-success', hm).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      click(must(plus, 'nút + Chủ hộ'));
      const cm = await waitFor(() => caNhanModal(), 90000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'chủ hộ');
      const notices = [];
      await saveCaNhan(cm, notices, log);
      await waitFor(() => vis(hm) && hasPerson(norm(hm.textContent), a), 20000, 200, 'chủ hộ hiện trong Hộ gia đình');
      await actAndSettle(must(q('[id^="btnSaveHoGiaDinh-"]', hm), 'nút Lưu Hộ gia đình'), () => !vis(hm), 'Lưu Hộ gia đình', notices, { timeout: 25000 });
      await waitFor(() => { const t = panelTree('#btnThemChuSuDung'); return t && hasPerson(norm(t.textContent), a); }, 20000, 200, 'cây Chủ sử dụng');
      return { added: true };
    },
    async B_addCoOwner(a, log) {
      const treeText = () => norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      if (hasPerson(treeText(), a)) { return { skipped: true }; }
      const open = caNhanModal();
      if (open) throw new Error('Đang mở một cửa sổ Thông tin cá nhân khác');
      const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
      click(btn);
      const item = await waitFor(() => {
        const box = btn.closest('.dropdown, .btn-group') || btn.parentElement;
        const list = box && box.querySelector('.dropdown-menu, [role="menu"]');
        if (!list) return null;
        const items = qa('a, button, li', list).filter((x) => norm(x.textContent).toLowerCase() === 'cá nhân');
        const deep = items.filter((x) => !items.some((o) => o !== x && x.contains(o)));
        return deep.length === 1 && vis(deep[0]) ? deep[0] : null;
      }, 5000, 100, 'mục "Cá nhân"');
      if (item.tagName === 'A' && item.getAttribute('href') && !/^#|^javascript/i.test(item.getAttribute('href')))
        item.addEventListener('click', (e) => e.preventDefault(), { capture: true, once: true });
      click(item);
      const cm = await waitFor(() => caNhanModal(), 90000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'người đồng sử dụng');
      return { filled: true };
    },
    async B_saveCoOwner(a, log) {
      const treeHas = () => hasPerson(norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), a);
      const cm = caNhanModal();
      const notices = [];
      if (cm) {
        const mine = a.cccd ? norm(q('input[name="soGiayTo"]', cm).value) === a.cccd
          : norm((q('input[name="hoTen"]', cm) || {}).value || '').toLowerCase() === norm(a.hoTen).toLowerCase();
        if (!mine) throw new Error(`Cửa sổ Cá nhân đang mở không phải của ${a.hoTen}`);
        await saveCaNhan(cm, notices, log);
      } else if (!treeHas()) throw new Error(`Cửa sổ Cá nhân của ${a.hoTen} đã đóng mà đơn chưa có`);
      await waitFor(treeHas, 20000, 200, `${a.hoTen} hiện trong cây Chủ sử dụng`);
      return { added: true };
    },
    async B_checkChu(a) {
      const t = norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      const problems = [];
      const nameWarn = [];
      const nodes = qa('li.jstree-node', panelTree('#btnThemChuSuDung') || document.createElement('div')).map((l) => norm((l.querySelector(':scope > a') || l).textContent));
      for (const p of a.people) {
        const n = personCount(t, p);
        if (!n) problems.push(`thiếu ${p.hoTen} (${idOf(p)})`);
        else if (n > 1) problems.push(`${p.hoTen} (${idOf(p)}) có ${n} lần`);
        else {
          const node = nodes.find((x) => personCount(x, p) > 0);
          if (node && p.cccd && !fold(node).includes(fold(p.hoTen))) nameWarn.push(`CCCD ${p.cccd}: trong đơn là "${node.slice(0, 90)}"`);
          if (node) {
            const ns = (node.match(/Năm sinh\s*:\s*(\d{0,4})/i) || [])[1];
            if (ns !== undefined && p.namSinh) { if (!ns) problems.push(`${p.hoTen}: Năm sinh trong đơn đang trống`); else if (ns !== String(p.namSinh)) problems.push(`${p.hoTen}: Năm sinh trong đơn ${ns}, Excel ${p.namSinh}`); }
            const g = (node.match(/^(Ông\/Bà|Ông|Bà)\s*:/) || [])[1];
            if (g === 'Ông/Bà') problems.push(`${p.hoTen}: giới tính trong đơn chưa chọn`);
            else if (g && p.gioiTinhNam != null && (g === 'Ông') !== !!p.gioiTinhNam) problems.push(`${p.hoTen}: trong đơn là "${g}"`);
          }
        }
      }
      return { ok: !problems.length, problems, nameWarn };
    },
    async B_addParcel(a, log) {
      if (taiSanNodes().some((n) => nodeHas(n, a.thua, a.to))) { return { skipped: true }; }
      const openedParcel = topModal('mdlChiTietTaiSan-');
      let pm = openedParcel;
      if (openedParcel) {
        const entered = ['soThuTuThua','soHieuToBanDo','dienTich'].map(n => q('input[name="' + n + '"]', openedParcel));
        if (entered.some(el => !el || norm(el.value))) throw new Error('Kiểm tra thửa đang mở trước khi nhập lại');
        log.push('Dùng lại cửa sổ thêm thửa trống mở chậm');
      } else {
        const btn = must(q('#btnThemTaiSan'), 'nút Thêm tài sản');
        click(btn);
        const item = await waitFor(() => { const x = btn.parentElement.querySelector('.dropdown-menu a[data-value="6"]'); return vis(x) ? x : null; }, 5000, 100, 'menu Thửa đất');
        click(item);
        pm = await waitFor(() => topModal('mdlChiTietTaiSan-'), 90000, 200, 'popup Thông tin thửa đất');
      }
      await sleep(700);
      const dt = String(a.dienTich);
      const dts = () => qa('input[name="dienTich"]', pm);
      await fill(q('input[name="soThuTuThua"]', pm), a.thua, { label: 'Số thửa' });
      await fill(q('input[name="soHieuToBanDo"]', pm), a.to, { label: 'Số tờ' });
      await sleep(600);
      { const j0 = openJc(); if (j0 && /đã tồn tại|trùng|đã được sử dụng/i.test(jcInfo(j0).title + ' ' + jcInfo(j0).text)) return await parcelDup({ j: j0 }); }
      await fill(dts()[0], dt, { numeric: true, label: 'Diện tích thửa' });
      const pl = q('input[name="dienTichPhapLy"]', pm); if (pl) await fill(pl, dt, { numeric: true, label: 'Diện tích PL' });
      const md = must(q('select[name="loaiMucDichSuDungId"]', pm), 'MĐSD cấp giấy');
      let code = resolveMdsd(md, a.loaiDat);
      if (!code) throw new Error(`Không xác định được mã MĐSD cho "${a.loaiDat}"`);
      let rule = a.nhomDat.nongNghiep.includes(code) ? a.quyTac.nongNghiep : (a.nhomDat.datO.includes(code) ? a.quyTac.datO : null);
      if (!rule) throw new Error(`Mã ${code} không thuộc nhóm đã cấu hình`);
      await sel2(md, code);
      await sleep(400);
      if (dts()[1]) await fill(dts()[1], dt, { numeric: true, label: 'Diện tích MĐSD' });
      setVal(must(q('input[name="thoiHanSuDung"]', pm), 'Thời hạn SD'), rule.thoiHan);
      await sel2(must(q('select[name="loaiNguonGocSuDungDatId"]', pm), 'Nguồn gốc đất'), rule.nguonGoc);
      await sleep(400);
      if (dts()[2]) await fill(dts()[2], dt, { numeric: true, label: 'Diện tích nguồn gốc' });
      await sel2Search(q('select[name="toDanPhoId"]', pm), a.thon, log);
      await sleep(300);
      const save = must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu thửa');
      click(save);
      const r = await waitFor(() => {
        const j = openJc(); if (j) return { j };
        const other = qa('.modal').filter(vis).find((x) => x !== pm && x.id !== 'mdlRemoteForm' && x.id !== 'modalQuyTrinhXuLy');
        if (other) return { other };
        if (!vis(pm)) return { closed: true };
        return null;
      }, 90000, 200, 'lưu thửa');
      if (r.closed) {
        await waitFor(() => taiSanNodes().some((n) => nodeHas(n, a.thua, a.to)), 90000, 200, 'thửa hiện trong cây');
        return { added: true, code };
      }
      return await parcelDup(r);
      async function parcelDup(r) {
        const info = r.j ? jcInfo(r.j) : { title: 'Popup', text: norm(r.other.textContent).slice(0, 300) };
        let dismissed = false;
        if (a.dismiss) {
          try {
            if (r.j) { await jcClick(r.j, 'ok'); await sleep(500); }
            else if (r.other) {
              const x = byText(r.other, 'button, a.btn', 'Đóng') || q('.close, [data-dismiss="modal"]', r.other);
              if (x) { click(x); await waitFor(() => !vis(r.other), 8000, 150, 'đóng thông báo'); }
            }
            for (let k = 0; k < 3 && vis(pm); k++) {
              const close = byText(pm, 'button, a.btn', 'Đóng') || byText(pm, 'button, a.btn', 'Hủy bỏ') || q('.close, [data-dismiss="modal"]', pm);
              if (!close) break;
              click(close);
              const j2 = await waitFor(() => openJc() || (!vis(pm) ? 'closed' : null), 8000, 150, 'đóng cửa sổ thửa').catch(() => null);
              if (j2 && j2 !== 'closed') await jcClick(j2, 'ok');
            }
            dismissed = !vis(pm) && vis(q('#mdlRemoteForm')) && !openJc();
          } catch (e) {}
        }
        return { duplicate: true, notice: info, dismissed };
      }
    },
    async B_checkTree(a) {
      const parsed = taiSanNodes().map(parseNode).filter(Boolean);
      const problems = [];
      for (const p of a.parcels) {
        const hit = parsed.filter((x) => x.thua === String(p.thua) && x.to === String(p.to));
        if (hit.length === 0) problems.push(`thiếu thửa ${parcelKey(p.thua, p.to)}`);
        else if (hit.length > 1) problems.push(`trùng thửa ${parcelKey(p.thua, p.to)}`);
        else if (!sameArea(hit[0].dienTich, p.dienTich)) problems.push(`thửa ${parcelKey(p.thua, p.to)} diện tích ${hit[0].dienTich} ≠ ${p.dienTich}`);
      }
      const ign = (x) => (a.ignore || []).some((p) => String(+p.thua) === String(+x.thua) && String(+p.to) === String(+x.to));
      const extra = parsed.filter((x) => !a.parcels.some((p) => String(p.thua) === x.thua && String(p.to) === x.to) && !ign(x));
      extra.forEach((x) => problems.push(`thừa thửa ${parcelKey(x.thua, x.to)}`));
      return { ok: problems.length === 0, problems, count: parsed.length };
    },
    async B_finishDK(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const notices = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKy'), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices, { timeout: 30000, quietMs: 5000 });
      const n2 = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKyx'), 'nút Hoàn tất'), () => !vis(m) && vis(q(QT)), 'Hoàn tất', n2, { timeout: 40000 });
      await sleep(600);
      const ticks = await ensureTicks(['NhapDangKy'], log);
      return { notices: notices.concat(n2), ticks };
    },
    async C_donTask(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const notices = [];
      let changed = false;
      const want = a.dieuKienCapGiay || 'Chưa đủ điều kiện cấp giấy';
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, want)) { await sel2(dk, want); changed = true; }
      const cb = must(q('#chkdangKyLanDau', m), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); changed = true; }
      if (changed) await sleep(800);
      const maEl = () => q('input[name="maDon"]', m);
      await waitFor(() => maEl() && norm(maEl().value), 5000, 200, 'Mã đơn').catch(() => null);
      const ma = norm(maEl() && maEl().value);
      if (!ma || ma !== norm(a.soBN)) throw new Error(`Mã đơn "${ma}" khác số biên nhận "${a.soBN}"`);
      const numRe = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? `0*${parseInt(t, 10)}` : t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
      const idN = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? String(parseInt(t, 10)) : norm(t); };
      const ths = (a.parcels || []).filter((p) => p && norm(p.thua) && norm(p.to));
      if (!ths.length) throw new Error('Hồ sơ không có số thửa / số tờ');
      const treeOf = () => q('#treeTaiSan', m) || panelTree('#btnThemTaiSan');
      const firstParcel = () => {
        const tree = treeOf();
        if (!tree || q('.jstree-loading', tree)) return null;
        let as = qa('a.jstree-anchor', tree);
        if (!as.length) as = qa('a', tree);
        for (const el of as.filter(vis)) {
          const s = norm(el.textContent);
          const t = ths.find((p) => new RegExp(`(^|[^\\d])${numRe(p.thua)}\\s*\\(\\s*${numRe(p.to)}\\s*\\)`).test(s));
          if (t) return { a: el, t };
        }
        return null;
      };
      const picked = (el) => el.classList.contains('jstree-clicked') || el.getAttribute('aria-selected') === 'true' ||
        (!!el.closest('li') && el.closest('li').getAttribute('aria-selected') === 'true');
      const fp = await waitFor(firstParcel, 10000, 300, 'thửa trên cây').catch(() => null);
      if (!fp) throw new Error('Cây Thửa đất chưa có thửa của hồ sơ');
      for (let k = 0; k < 2 && !picked(fp.a); k++) { click(fp.a); await waitFor(() => picked(fp.a), 3000, 100, 'chọn thửa').catch(() => null); }
      let sua = qa('#btnSuaTaiSan', m).find(vis) || null;
      if (!sua) {
        const tree = treeOf();
        const box = (tree && tree.closest('fieldset, .panel, .box, .card')) || m;
        const bs = qa('button, a', box).filter((b) => vis(b) && /^sua$/.test(fold(b.textContent)));
        sua = bs.length === 1 ? bs[0] : null;
      }
      if (!sua) throw new Error('Không thấy nút Sửa của khối Thửa đất');
      click(sua);
      const thuaWin = () => topModal('mdlChiTietTaiSan-') || qa('.modal').filter((y) => vis(y) && y !== m && !y.matches(QT) && q('input[name="soThuTuThua"]', y)).pop() || null;
      const r1 = await waitFor(() => { const j = openJc(); if (j) return { j }; const pm = thuaWin(); return pm ? { pm } : null; }, 15000, 200, 'cửa sổ thửa đất').catch(() => null);
      if (!r1 || r1.j) throw new Error('Không mở được cửa sổ thửa đất');
      const pm = r1.pm;
      const sv = (n) => norm((q(`input[name="${n}"]`, pm) || {}).value);
      await waitFor(() => sv('soThuTuThua') && sv('soHieuToBanDo'), 10000, 200, 'Số thửa / Số tờ').catch(() => null);
      const nThua = sv('soThuTuThua'), nTo = sv('soHieuToBanDo');
      if (!nThua || !nTo || idN(nThua) !== idN(fp.t.thua) || idN(nTo) !== idN(fp.t.to))
        throw new Error(`Cửa sổ thửa đang mở (${nThua}/${nTo}) không khớp`);
      await clickSettle(must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu cửa sổ thửa'), () => !vis(pm) && vis(m), 'Lưu cửa sổ thửa', notices, { timeout: 30000, root: pm });
      await clickSettle(must(q('#btnLuuDangKyThongTinDangKy', m), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices,
        { timeout: 90000, okRe: /(cap nhat|luu) (don|thong tin) dang ky thanh cong/, root: m });
      await clickSettle(must(byText(m, 'button, a.btn', 'Đóng'), 'nút Đóng cửa sổ đơn'), () => !vis(m) && vis(q(QT)), 'Đóng cửa sổ đơn', notices, { timeout: 20000 });
      await sleep(600);
      return { notices, ticks: await ensureTicks(['NhapDangKy'], log), thua: parcelKey(fp.t.thua, fp.t.to) };
    },
    async B_giayTo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Giấy tờ');
      const rowsOf = () => qa('table tbody tr', m).filter((r) => r.cells.length > 5);
      const rowByName = (n) => rowsOf().find((r) => [...r.cells].slice(0, 4).some((c) => norm(c.textContent) === n));
      for (const d of a.docs) {
        let r = rowByName(d.name);
        if (!r) {
          await waitIdle(m, 'trước khi thêm ' + d.name);
          setVal(must(q('#txtFileName', m), 'ô Tên tài liệu'), d.name, { blur: false });
          await sleep(400);
          click(must(q('#btnNewFile', m), 'nút + Thêm tài liệu'));
          const rr = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const x = rowByName(d.name); return x ? { x } : null; }, 15000, 200, 'dòng giấy tờ ' + d.name);
          if (rr.al) throw new Error(`Trang báo lỗi khi thêm dòng ${d.name}: ${rr.al}`);
          r = rr.x;
          await waitIdle(m, 'sau khi thêm ' + d.name);
          await sleep(800);
        }
        const hid = () => { const rr = rowByName(d.name); return rr ? q('input[name="tepDinhKem"]', rr) : null; };
        if (!(hid() && hid().value)) {
          const fi = must(q('input[type="file"]', rowByName(d.name)), 'ô chọn file dòng ' + d.name);
          const bin = atob(d.b64); const bytes = new Uint8Array(bin.length);
          for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
          const file = new File([bytes], d.fileName, { type: d.mime || 'application/pdf' });
          const dtf = new DataTransfer(); dtf.items.add(file); fi.files = dtf.files;
          fi.dispatchEvent(new Event('change', { bubbles: true }));
          const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return hid() && hid().value ? { ok: true } : null; }, 120000, 400, 'tải lên ' + d.fileName);
          if (up.al) throw new Error(`Trang báo lỗi khi tải ${d.fileName}: ${up.al}`);
          if (up.j) {
            const i = jcInfo(up.j);
            if (isErrorNotice(i)) throw new Error(`Tải lên ${d.fileName}: ${i.title} – ${i.text}`);
            await jcClick(up.j, 'ok');
            await waitFor(() => hid() && hid().value, 60000, 400, 'tải lên ' + d.fileName);
          }
        }
        const mc = q('input[name="dongBoLenMotCua"]', rowByName(d.name));
        if (mc && mc.checked !== !!d.motCua) { click(mc); await waitFor(() => mc.checked === !!d.motCua, 3000, 100, 'Gửi về một cửa ' + d.name); }
      }
      await waitIdle(m, 'trước khi chọn tất cả');
      await sleep(DELAY);
      const sa = must(q('thead input[name="selectAll"]', m), 'ô Chọn tất cả');
      const allSel = () => rowsOf().length > 0 && rowsOf().every((r) => r.classList.contains('selected'));
      if (!allSel()) { if (sa.checked) { click(sa); await sleep(400); } click(sa); await waitFor(allSel, 6000, 150, 'chọn tất cả giấy tờ'); }
      const notices = [];
      await actAndSettle(must(q('#btnUpdateAttactFile', m), 'nút Cập nhật'), () => rowsOf().every((r) => /Nhập thông tin/.test(r.textContent)) && !openJc(), 'Cập nhật giấy tờ', notices, { timeout: Math.max(120000, 12000 * rowsOf().length) });
      const close = must(byText(m, 'button, a.btn', 'Đóng'), 'nút Đóng');
      click(close);
      await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
      await sleep(500);
      return { notices, ticks: await ensureTicks(['GiayToDinhKem'], log) };
    },
    async QT_ticked(a, log) {
      const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 90000, 200, 'popup Quy trình xử lý');
      const cb = q(`input[type="checkbox"][data-actioncode="${a.code}"]`, m);
      return { found: !!cb, checked: !!(cb && cb.checked) };
    },
    async SCR_detect(a, log) {
      const R = '#mdlRemoteForm';
      const readQt = () => {
        const m = q(QT);
        if (!vis(m)) return null;
        return qa('input[type="checkbox"][data-actioncode]', m).map((cb) => {
          const tr = cb.closest('tr');
          return { code: cb.getAttribute('data-actioncode') || '', name: norm(tr && tr.cells[1] && tr.cells[1].textContent).slice(0, 120), checked: !!cb.checked };
        });
      };
      let t1 = readQt(), settled = false;
      for (let i = 0; i < 8 && t1; i++) {
        await sleep(700);
        const t2 = readQt();
        if (t2 && JSON.stringify(t1) === JSON.stringify(t2)) { settled = true; break; }
        t1 = t2;
      }
      const out = { url: location.href, qt: t1 ? { tasks: t1, settled } : null, win: '', winTitle: '', maDon: '',
                    row: null, selCount: 0, rowCount: 0, jc: null, busy: busy() };
      const r = q(R);
      if (vis(r)) {
        const has = (s) => vis(q(s, r));
        const tt0 = qa('.modal-title, .modal-header h4, .modal-header h3', r).find(vis);
        const lk = has('#btnAddHoSoQuet') || (!!q('#btnAddHoSoQuet', r) && /lưu kho hồ sơ quét/i.test(norm(tt0 && tt0.textContent)));
        out.win = has('#btnCapNhatDuLieuPhapLy') ? 'CapNhatDuLieuPhapLy' : lk ? 'LuuKhoHoSoQuet'
          : has('#btnLuuKetISO') ? 'KetISO' : has('#btnLuuTraHoSo') ? 'TraHoSo'
          : (has('#btnThemTaiSan') && q('input[name="maDon"]', r)) ? 'NhapDangKy'
          : (has('#txtFileName') && has('#btnNewFile')) ? 'GiayToDinhKem' : 'khac';
        out.winTitle = norm(tt0 && tt0.textContent).slice(0, 120);
        const md = q('input[name="maDon"]', r);
        out.maDon = md ? norm(md.value) : '';
      }
      const t = q('#tblTraCuuHoSoTiepNhan');
      if (t) {
        const trs = qa('tbody tr', t).filter((x) => x.cells.length > 1);
        out.rowCount = trs.length;
        const sel = trs.filter((x) => x.classList.contains('selected'));
        out.selCount = sel.length;
        if (sel.length === 1) {
          let d = null;
          try { const $ = J(); if ($ && $.fn.dataTable && $.fn.dataTable.isDataTable(t)) d = $(t).DataTable().row(sel[0]).data(); } catch (e) { d = null; }
          out.row = { soBN: norm(d && d.soBienNhan), state: norm((d && (d.StateName || (d.state && d.state.State))) || ''),
                      stateTitle: norm(d && d.state && d.state.Title), text: norm(sel[0].textContent).slice(0, 600), data: flatData(d) };
        }
      }
      { const sb = q('input[name="soBienNhan"]'); out.pageSBN = (/CapNhatHoSo/i.test(location.href) && sb) ? norm(sb.value).replace(/\D/g, '') : ''; }
      const j = openJc(); if (j) out.jc = jcInfo(j);
      return out;
    },
    async W_closeRemote(a, log) {
      const R = q('#mdlRemoteForm');
      if (!vis(R)) return { closed: false };
      const btn = byText(R, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', R).find(vis);
      click(must(btn, 'nút Đóng cửa sổ tác vụ'));
      await waitFor(() => !vis(q('#mdlRemoteForm')) || openJc(), 15000, 200, 'đóng cửa sổ tác vụ');
      const j = openJc();
      if (j) { const i = jcInfo(j); throw new Error(`Đóng cửa sổ tác vụ hiện hộp "${i.title} – ${i.text}"`); }
      await sleep(DELAY);
      return { closed: true };
    },
    async HT_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      click(must(q(`a.btnXuLyTacVu[data-actioncode="${a.code}"]`, m), 'Xử lý tác vụ ' + a.code));
      const R = '#mdlRemoteForm';
      const marker = { CapNhatDuLieuPhapLy: '#btnCapNhatDuLieuPhapLy', LuuKhoHoSoQuet: '#btnAddHoSoQuet', KetISO: '#btnLuuKetISO', TraHoSo: '#btnLuuTraHoSo' }[a.code];
      const ready = a.code === 'LuuKhoHoSoQuet'
        ? () => vis(q(R)) && (!!q(marker, q(R)) || !!q('#lstDonDangKy', q(R)))
        : () => vis(q(R)) && vis(q(marker, q(R)));
      await waitFor(ready, 30000, 300, 'popup ' + a.code);
      await waitIdle(q(R), 'tải popup ' + a.code);
      await sleep(DELAY);
      return {};
    },
    async HT_phapLy(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Cập nhật dữ liệu pháp lý');
      // Nghĩa Phương: chuyển sang tab 3 "Thông tin sau biến động" và chọn dòng Đơn đăng ký khớp mã đơn
      const tab = q('a[href="#paneGiayChungNhanSBD"]', m);
      if (tab) {
        click(tab);
        const pane = () => q('#paneGiayChungNhanSBD', m);
        const donNodes = () => qa('#treeGiayChungNhanSBD a.jstree-anchor, #paneGiayChungNhanSBD a.jstree-anchor', m)
          .filter((x) => vis(x) && /^don dang ky\b/.test(fold(x.textContent)));
        const hasDon = await waitFor(() => {
          const ns = donNodes();
          if (ns.length && !q('#treeGiayChungNhanSBD .jstree-loading', m)) return ns;
          const t = norm(pane() && pane().textContent);
          if (/Đơn đăng ký/i.test(t) && hasSoBN(t, a.soBN)) return 'text';
          return null;
        }, 60000, 300, 'Đơn đăng ký trong Thông tin sau biến động').catch(() => null);
        if (Array.isArray(hasDon) && hasDon.length) {
          const matches = hasDon.filter((x) => hasSoBN(norm(x.textContent), a.soBN));
          if (matches.length !== 1) throw new Error('Chưa thấy đúng một mã đơn khớp ở Thông tin sau biến động');
          const pick = matches[0];
          const picked = () => pick.classList.contains('jstree-clicked') || (pick.closest('li') && pick.closest('li').getAttribute('aria-selected') === 'true');
          if (!picked()) { click(pick); await waitFor(picked, 3000, 100, 'chọn dòng Đơn đăng ký').catch(() => null); }
          log.push('Đã chọn Đơn đăng ký trong Thông tin sau biến động: ' + a.soBN);
        }
      }
      const ngay = q('input[name="ngayGioCapNhatDuLieuPhapLy"]', m);
      if (ngay && !ngay.value) throw new Error('Ô Ngày giờ cập nhật dữ liệu pháp lý đang trống');
      const PL_HOAN = /khong the cap nhat du lieu phap ly|chua dap ung nhom \d|khong co .{0,40}(de|can) cap nhat/;
      const BAD = /loi|khong thanh cong|that bai|vui long|chua chon|khong the|khong duoc|khong co/;
      const jcAll = (j) => { const i = jcInfo(j); return fold(i.title + ' ' + i.text); };
      const why = (f) => {
        const g = f.match(/chua dap ung nhom (\d+)/);
        if (g) return 'chưa đáp ứng nhóm ' + g[1];
        if (/ma dinh danh/.test(f)) return 'không có mã định danh cá nhân';
        if (/khong co .{0,40}(de|can) cap nhat/.test(f)) return 'không có gì để cập nhật';
        return 'không thể cập nhật';
      };
      const notices = [];
      const stray = (where) => { const j = openJc(); if (!j) return; const i = jcInfo(j); throw new Error(`Cập nhật dữ liệu pháp lý: ${where} trang hiện hộp lạ "${i.title} – ${i.text}"`); };
      const plNothing = async (j) => {
        const f = jcAll(j);
        if (/khong the cap nhat|chua dap ung nhom|ma dinh danh/.test(f)) throw new Error('Cập nhật dữ liệu pháp lý bị chặn: '+why(f));
        const one = jcSole(j);
        if (!one) throw new Error('Cập nhật dữ liệu pháp lý: hộp có nhiều nút – kiểm tra tay');
        click(one);
        await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại');
        await sleep(DELAY);
        if (vis(m)) {
          const x = byText(m, 'button, a.btn', 'Đóng') || byText(m, 'button, a.btn', 'Thoát') ||
            qa('.close, [data-dismiss="modal"]', m).find(vis) || qa('button, a', m).find((b) => vis(b) && /^[×x]$/.test(norm(b.textContent)));
          if (x) { click(x); await waitFor(() => !vis(m) || openJc(), 15000, 200, '').catch(() => {}); }
          stray('khi đóng cửa sổ,');
        }
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
        stray('khi về Quy trình xử lý,');
        await sleep(600);
        const ticks = await ensureTicks(['CapNhatDuLieuPhapLy'], log);
        return { notices: [], ticks, nothing: true, note: `Cập nhật dữ liệu pháp lý: trang báo (${why(f)}) – đã đóng và tích Đã xử lý` };
      };
      { const j0 = openJc(); if (j0) { if (PL_HOAN.test(jcAll(j0))) return await plNothing(j0); stray('trước khi bấm Thực hiện,'); } }
      const seen = new Set(toastEls());
      click(must(q('#btnCapNhatDuLieuPhapLy', m), 'nút Thực hiện'));
      const t0 = Date.now();
      let answered = false, okToast = false, done = false;
      while (Date.now() - t0 < 180000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); const f = fold(info.title + ' ' + info.text); const bad = BAD.test(f);
          if (PL_HOAN.test(f)) return await plNothing(j);
          const yes = jcBtns(j).find((b) => /^dong y$/.test(fold(b.textContent)));
          if (!answered && yes && !bad && (/phap ly|cap nhat/.test(f) || /\?/.test(info.title + ' ' + info.text))) {
            notices.push(info); click(yes); answered = true; await sleep(800); continue;
          }
          const one = jcSole(j);
          if (one && !bad && /thanh cong/.test(f)) {
            notices.push(info); click(one);
            await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại').catch(() => null);
            okToast = true; done = true; break;
          }
          if (answered && !bad) { await sleep(500); continue; }
          if (bad || isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Cập nhật dữ liệu pháp lý: "${info.title} – ${info.text}"${errHint(info)}`); }
          throw new Error(`Cập nhật dữ liệu pháp lý: hộp lạ "${info.title} – ${info.text}"`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật dữ liệu pháp lý: trang báo "${x.text}"`);
          if (toastOk(x) && /phap ly/.test(fold(x.text))) okToast = true;
        }
        if (okToast || (!vis(m) && vis(q(QT)) && !busy(document) && Date.now() - t0 > 1500)) { done = true; break; }
        await sleep(400);
      }
      if (!done) throw new Error('Hết thời gian chờ: Cập nhật dữ liệu pháp lý (180 giây)');
      const back = await waitFor(() => !vis(m) && vis(q(QT)), 20000, 300, '').then(() => true, () => false);
      if (!back) {
        const x = vis(m) && (byText(m, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', m).find(vis));
        if (x) click(x);
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
      }
      await sleep(600);
      return { notices, ticks: await ensureTicks(['CapNhatDuLieuPhapLy'], log), ok: okToast };
    },
    async HT_luuKho(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Lưu kho hồ sơ quét');
      const greens = () => qa('#vModuleHoSoQuetChon span.value.green', m).filter(vis).map((x) => norm(x.textContent));
      const allGreen = () => a.docs.every((d) => greens().includes(d.moTa));
      if (a.verifyOnly && !allGreen()) throw new Error('Chưa thấy đủ tệp sau xác thực. Cần kiểm tra lại sổ.');
      if (a.verifyOnly) {
        const sel = qa('#lstDonDangKy .dondangky-item.selected', m);
        if (sel.length !== 1 || !hasSoBN(norm(sel[0].textContent), a.soBN)) throw new Error('Chưa đối chiếu được đơn sau xác thực.');
      }
      if (!allGreen()) {
        const item = await waitFor(() => qa('#lstDonDangKy .dondangky-item', m).find((x) => hasSoBN(norm(x.textContent), a.soBN)), 20000, 300, 'đơn đăng ký mã ' + a.soBN);
        if (!item.classList.contains('selected')) { click(item); await waitFor(() => item.classList.contains('selected'), 8000, 150, 'chọn đơn đăng ký'); }
        await waitIdle(m, 'tải thông tin đăng ký');
        await sleep(DELAY);
      }
      if (!allGreen()) {
        const thua = () => qa('#treeThongTinDangKy li.jstree-node', m).map((l) => norm((l.querySelector(':scope > a') || l).textContent)).filter((t) => /^Thửa đất\s/.test(t));
        try { await waitFor(() => thua().length > 0, 75000, 300, 'thửa đất trong Thông tin đăng ký'); }
        catch (e) { return { noParcel: true }; }
        if (greens().length) throw new Error('Hồ sơ quét đã có một phần tập tin (' + greens().join(', ') + ') – cần xử lý tay');
        const plus = await waitFor(() => { const b = q('#btnAddHoSoQuet', m); return vis(b) ? b : null; }, 60000, 300, 'nút + Thêm mới hồ sơ quét');
        click(plus);
        const am = await waitFor(() => topModal('mdlAddHoSoQuet-'), 90000, 200, 'popup Hồ sơ quét');
        await waitIdle(am, 'tải popup Hồ sơ quét');
        await sleep(DELAY);
        const rowsOf = () => qa('#tbDanhSachFile tbody tr', am).filter((r) => r.cells.length > 3);
        const rowOf = (moTa) => rowsOf().find((r) => norm(r.cells[0].textContent) === moTa);
        const hasFile = (r) => !!(r && qa('a[id="btnReviewFileHoSoQuet"]', r).some(vis));
        for (const d of a.docs) {
          if (!rowOf(d.moTa)) {
            click(must(q('#btnAddFileHoSoQuet', am), 'nút Thêm tập tin'));
            const cm = await waitFor(() => topModal('mdlChiTietHoSoQuet-'), 90000, 200, 'popup Thông tin hồ sơ quét');
            await sleep(500);
            await sel2(must(q('select[name="loaiHoSoQuet"]', cm), 'Loại giấy tờ'), d.loai);
            setVal(must(q('input[name="moTa"]', cm), 'Mô tả'), d.moTa);
            setVal(must(q('input[name="tenGiayTo"]', cm), 'Tên giấy tờ'), d.tenGiayTo);
            await sleep(200);
            const n1 = [];
            await actAndSettle(must(q('#btnLuuHoSoQuet', cm), 'nút Lưu giấy tờ'), () => !vis(cm) && !!rowOf(d.moTa), 'Lưu giấy tờ ' + d.moTa, n1, { timeout: 90000 });
            await sleep(400);
          }
          if (a.upload && !hasFile(rowOf(d.moTa))) {
            if (!d.b64) throw new Error('Không có file để tải lên cho ' + d.moTa);
            const row = rowOf(d.moTa);
            const btn = qa('[id="btnUploadFile"]', row).find(vis);
            const how = await pickFileVia(btn || null, b64File(d), () => q('input[type="file"]', rowOf(d.moTa)));
            const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return hasFile(rowOf(d.moTa)) ? { ok: true } : null; }, 120000, 400, 'tải lên ' + d.fileName);
            if (up.al) throw new Error(`Trang báo lỗi khi tải ${d.fileName}: ${up.al}`);
            if (up.j) {
              const i = jcInfo(up.j);
              if (isErrorNotice(i)) throw new Error(`Tải lên ${d.fileName}: ${i.title} – ${i.text}`);
              log.push(`Thông báo khi tải ${d.moTa}: ${i.title} – ${i.text}`);
              await jcClick(up.j, 'ok');
              await waitFor(() => hasFile(rowOf(d.moTa)), 60000, 400, 'tải lên ' + d.fileName);
            }
            log.push(`Tải lên ${d.fileName} → ${d.moTa} (${how === 'button' ? 'nút Tải lên' : 'ô file'})`);
            await sleep(400);
          }
          if (!a.upload && !hasFile(rowOf(d.moTa))) {
            click(must(qa('a[id="btnSelectFile"]', rowOf(d.moTa)).find(vis), 'nút Chọn tập tin dòng ' + d.moTa));
            const fm = await waitFor(() => topModal('mdlChonFileHoSoQuet-'), 15000, 200, 'popup Chọn file hồ sơ quét');
            await waitIdle(fm, 'tải danh sách file');
            const frows = await waitFor(() => { const r = qa('tbody tr', fm).filter((x) => x.cells.length > 2 && q('input[type="checkbox"]', x)); return r.length ? r : null; }, 15000, 200, 'danh sách file đính kèm');
            const nameOf = (r) => norm(r.cells[1].textContent);
            if (!frows.some((r) => nameOf(r) === d.file)) throw new Error(`Popup Chọn file không có giấy tờ "${d.file}"`);
            for (const r of frows) {
              const cb = q('input[type="checkbox"]', r); const want = nameOf(r) === d.file;
              if (cb.checked !== want) { click(cb); await waitFor(() => cb.checked === want, 3000, 100, 'tick ' + nameOf(r)); }
            }
            const n2 = [];
            await actAndSettle(must(q('#btnChonFileHoSoQuet', fm), 'nút Chọn'), () => !vis(fm) && hasFile(rowOf(d.moTa)), 'Gán ' + d.file, n2, { timeout: 20000 });
            await sleep(400);
          }
        }
        const n3 = [];
        await actAndSettle(must(q('#btnCapNhatHoSoQuet', am), 'nút Cập nhật hồ sơ quét'), () => !vis(am), 'Cập nhật hồ sơ quét', n3, { timeout: Math.max(150000, 12000 * a.docs.length) });
        await waitFor(allGreen, 20000, 300, 'tập tin xanh trong Thông tin hồ sơ quét');
      }
      click(must(byText(m, 'button, a.btn', 'Đóng'), 'nút Đóng'));
      await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
      await sleep(500);
      return { ticks: await ensureTicks(['LuuKhoHoSoQuet'], log) };
    },
    async HT_ketISO(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Kết ISO');
      const r0 = must(q('input[type="radio"][name="trangThai"][value="0"]', m), 'Trạng thái Đã kết ISO thành công');
      if (!r0.checked) { click(r0); await waitFor(() => r0.checked, 3000, 100, 'chọn Đã kết ISO thành công'); }
      const skip = qa('input[type="checkbox"]', m).find((x) => /Bỏ qua kiểm tra/i.test(norm((x.closest('label, div') || {}).textContent)));
      if (skip && skip.checked) { click(skip); await sleep(200); }
      const ISO_Q = /^(?!.*(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|chua nhap|chua chon|bat buoc|khong co quyen|xoa)).*(xac nhan|ban co|co chac|chac chan|that su|co muon).*(ket iso|thuc hien)/;
      const notices = [];
      if (openJc()) { const i = jcInfo(openJc()); throw new Error(`Kết ISO: trang đang hiện hộp "${i.title} – ${i.text}"`); }
      const seen = new Set(toastEls());
      click(must(q('#btnLuuKetISO', m), 'nút Thực hiện Kết ISO'));
      const t0 = Date.now();
      let lk3 = false, confirmed = false, good = false, closedAt = 0, done = false;
      while (Date.now() - t0 < 90000) {
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Kết ISO: trang báo "${x.text}"`);
          if (toastOk(x)) good = true;
        }
        const j = openJc();
        if (j) {
          const info = jcInfo(j); const f = fold(info.title + ' ' + info.text);
          notices.push(info);
          if (!lk3 && /lien ket 3 khoi/.test(f) && /tiep tuc/.test(f) && await jcYes(j)) { lk3 = true; continue; }
          if (!confirmed && ISO_Q.test(f) && await jcYes(j, /^(dong y|co|ok|xac nhan)$/)) { confirmed = true; continue; }
          const one = jcSole(j);
          if (one && /thanh cong|da ket iso/.test(f) && !ERR_W.test(f)) {
            click(one);
            await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại').catch(() => null);
            good = true; continue;
          }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Kết ISO: "${info.title} – ${info.text}"`); }
          throw new Error(`Kết ISO: hộp lạ "${info.title} – ${info.text}"`);
        }
        if (!vis(m)) {
          if (!closedAt) closedAt = Date.now();
          if (good || Date.now() - closedAt > 2500) { done = true; break; }
        }
        await sleep(300);
      }
      if (!done) throw new Error('Hết thời gian chờ: 90 giây cửa sổ Kết ISO chưa đóng');
      await waitFor(() => vis(q(QT)), 20000, 300, 'quay về Quy trình xử lý');
      const autoTick = await waitFor(() => { const cb = q('input[type="checkbox"][data-actioncode="KetISO"]', q(QT)); return !!(cb && cb.checked); }, 20000, 300, '')
        .then(() => true, () => false);
      const note = autoTick ? '' : 'Kết ISO xong mà ô Đã xử lý chưa tự tích – xem trên VBDLIS';
      return { notices, autoTick, good, note };
    },
    async HT_traHoSo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Trả hồ sơ');
      const notices = [];
      const working = () => !!qa('.blockUI, .blockOverlay, .loading, .dataTables_processing, div, span').find((x) =>
        vis(x) && /^(Đang xử lý|Đang tải|Loading)/i.test(norm(x.textContent)) && norm(x.textContent).length < 40 && ['fixed', 'absolute'].includes(getComputedStyle(x).position));
      click(must(q('#btnLuuTraHoSo', m), 'nút Thực hiện Trả hồ sơ'));
      const t0 = Date.now(); let quietAt = 0;
      while (Date.now() - t0 < 300000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); notices.push(info);
          if (isErrorNotice(info)) throw new Error(`Trả hồ sơ: hệ thống báo "${info.title} – ${info.text}"`);
          if (!/trả hồ sơ|thành công|liên kết 3 khối/i.test(info.title + ' ' + info.text)) throw new Error(`Trả hồ sơ: hộp lạ "${info.title} – ${info.text}" – kiểm tra tay`);
          await jcClick(j, 'ok'); quietAt = 0; continue;
        }
        if (!vis(m) && !working()) { if (!quietAt) quietAt = Date.now(); else if (Date.now() - quietAt > 2000) break; }
        else quietAt = 0;
        await sleep(300);
      }
      if (vis(m) || working()) throw new Error('Trả hồ sơ: quá 5 phút trang vẫn đang xử lý – kiểm tra trên VBDLIS');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      await sleep(DELAY);
      return {};
    },
    async HT_ticks() {
      const m = must(q(QT), 'popup Quy trình xử lý');
      return Object.fromEntries(qa('input[type="checkbox"][data-actioncode]', m).map((x) => [x.getAttribute('data-actioncode'), x.checked]));
    },
    async B_ensureTicks(a, log) { return { ticks: await ensureTicks(a.codes, log) }; },
    async A_quyTrinhBL(a, log) {
      await waitFor(() => q('select[name="xaId"]') && q('select[name="quytrinh"]') && q('#hoTenNguoiNopHoSo'), 30000, 200, 'form Tiếp nhận hồ sơ');
      await sleep(500);
      const xa = q('select[name="xaId"]');
      if (!isOpt(xa, a.xaId)) { await sel2(xa, a.xaId); await sleep(800); }
      const hasRow = () => qa('#tblDanhSachQuyTrinh tbody tr').some((r) => r.cells.length > 2 && !/Vui lòng/i.test(r.textContent));
      if (!hasRow()) { await sel2(q('select[name="quytrinh"]'), a.quyTrinh, { verify: hasRow }); }
      await waitIdle(document.body, 'tải quy trình');
      const start = q('#tblDanhSachQuyTrinh input.chkIsStartFirst');
      if (start && !start.checked) click(start);
      const opt = xa.selectedOptions && xa.selectedOptions[0];
      return { xa: norm(opt && opt.text) };
    },
    async A_nguoiNopBL(a, log) {
      const el = must(q('#hoTenNguoiNopHoSo'), 'ô Họ tên người nộp');
      setVal(el, a.hoTen);
      if (a.giayChungMinh) { const g = q('input[name="giayChungMinh"]'); if (g) await fill(g, a.giayChungMinh, { label: 'Số giấy tờ người nộp' }); }
      if (a.diaChi) { const d = q('input[name="diachi"]'); if (d) setVal(d, a.diaChi); }
      await sleep(300);
      if (norm(el.value) !== norm(a.hoTen)) throw new Error('Không ghi được Họ tên người nộp');
      return {};
    },
    async A_giayToBL(a, log) {
      const nameInp = q('#txtFileName') ||
        qa('input[type="text"], input:not([type])').filter(vis).find((x) => /tên tài liệu/i.test(x.placeholder || '')) ||
        inputByLabel(document, /tên tài liệu/i);
      must(nameInp, 'ô Tên tài liệu muốn thêm');
      const tables = () => qa('table').filter((t) => /Đã ký số/i.test(norm((t.tHead || t).textContent)) && /Tên giấy tờ/i.test(norm((t.tHead || t).textContent)));
      const tbl = () => tables().find(vis) || tables()[0] || null;
      const rowsOf = () => qa('tbody tr', tbl()).filter((r) => r.cells.length > 4);
      const cellTxt = (c) => norm(c.textContent) || qa('input[type="text"], textarea', c).map((x) => norm(x.value)).join(' ');
      const rowByName = (nm) => rowsOf().find((r) => [...r.cells].slice(0, 4).some((c) => low(cellTxt(c)) === low(nm)));
      must(tbl(), 'bảng Giấy tờ');
      let r = rowByName(a.name);
      if (!r) {
        setVal(nameInp, a.name, { blur: false });
        await sleep(400);
        let plus = q('#btnNewFile');
        for (let c = nameInp.parentElement, i = 0; c && i < 4 && !plus; c = c.parentElement, i++) {
          plus = qa('button, a.btn', c).filter(vis).find((x) => x !== nameInp && (q('.fa-plus, .glyphicon-plus', x) || /^\+$/.test(norm(x.textContent)) || /btn-(success|green)/.test(x.className)));
        }
        click(must(plus, 'nút + thêm giấy tờ'));
        const rr = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const x = rowByName(a.name); return x ? { x } : null; }, 15000, 200, 'dòng giấy tờ ' + a.name);
        if (rr.al) throw new Error(`Trang báo lỗi khi thêm giấy tờ ${a.name}: ${rr.al}`);
        r = rr.x;
        await sleep(600);
      }
      const stem = norm(a.fileName).replace(/\.pdf$/i, '');
      const hasFile = () => {
        const x = rowByName(a.name); if (!x) return false;
        const hid = q('input[name="tepDinhKem"]', x);
        if (hid && hid.value) return true;
        return !!stem && norm(x.textContent).includes(stem);
      };
      if (!hasFile()) {
        const row = rowByName(a.name);
        const btn = qa('button, a.btn, label', row).filter(vis).find((x) => /tải lên/i.test(norm(x.textContent)));
        await pickFileVia(btn || null, b64File(a), () => q('input[type="file"]', rowByName(a.name)));
        const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return hasFile() ? { ok: true } : null; }, 120000, 400, 'tải lên ' + a.fileName);
        if (up.al) throw new Error(`Trang báo lỗi khi tải ${a.fileName}: ${up.al}`);
        if (up.j) {
          const i = jcInfo(up.j);
          if (isErrorNotice(i)) throw new Error(`Tải lên ${a.fileName}: ${i.title} – ${i.text}`);
          await jcClick(up.j, 'ok');
          await waitFor(hasFile, 60000, 400, 'tải lên ' + a.fileName);
        }
        await sleep(500);
      }
      if (a.daKySo) {
        const heads = qa('thead th, thead td', tbl());
        const idx = heads.findIndex((h) => /Đã ký số/i.test(norm(h.textContent)));
        const row = rowByName(a.name);
        let cb = idx >= 0 && row.cells[idx] ? q('input[type="checkbox"]', row.cells[idx]) : null;
        if (!cb) cb = qa('input[type="checkbox"]', row).find((x) => /ky ?so|kyso|daky/i.test((x.name || '') + ' ' + (x.id || '')));
        must(cb, 'ô Đã ký số của ' + a.name);
        if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đã ký số'); }
      }
      return { file: hasFile() };
    },
    async A_readSBN(a, log) {
      const r = await waitFor(() => {
        const j = openJc();
        if (j) { const i = jcInfo(j); if (isErrorNotice(i)) return { err: i }; }
        const s = q('input[name="soBienNhan"]');
        const v = s ? norm(s.value).replace(/\D/g, '') : '';
        if (/CapNhatHoSo/i.test(location.href) && v.length >= 10) return { v };
        return null;
      }, 60000, 300, 'Số biên nhận sau khi Lưu hồ sơ');
      if (r.err) throw new Error(`Lưu hồ sơ: "${r.err.title} – ${r.err.text}"`);
      const j = openJc();
      if (j && /thành công/i.test(jcInfo(j).title + ' ' + jcInfo(j).text)) await jcClick(j, 'ok').catch(() => {});
      return { soBN: r.v, url: location.href };
    },
    async notices() { return collectNotices(); },
  };

  window.__vbdNp = {
    version: VERSION,
    async run(step, args) {
      const log = [];
      const NODUP = step === 'SCR_detect';
      if (args && args.__delay != null) DELAY = Number(args.__delay) || 0;
      takeAlert(); hookAlert(true);
      try {
        if (!STEPS[step]) throw new Error('Bước không tồn tại: ' + step);
        const READONLY = new Set(['ping', 'whoAmI', 'SCR_detect', 'HT_ticks', 'notices', 'L_rows', 'B_checkChu', 'B_checkTree', 'A_checkThua']);
        if (!NODUP) { const d = await dupSoBN(0); if (d) throw new Error(d); }
        if (!READONLY.has(step)) {
          const t0 = Date.now();
          while (Date.now() - (window.__vbdNpUserAt || 0) < 3000 && Date.now() - t0 < 120000) { await sleep(300); }
          if (!['A_fill', 'A_addThua', 'A_save', 'A_readSBN'].includes(step)) {
            const j = openJc();
            if (j) { const i = jcInfo(j); throw new Error(`Trang đang hiện hộp "${i.title} – ${i.text}"`); }
          }
        }
        const data = await STEPS[step](args || {}, log);
        if (!NODUP) { const d = await dupSoBN(/^A_/.test(step) && step !== 'A_save' ? 800 : 0); if (d) throw new Error(d); }
        const al = takeAlert(); if (al) log.push('Cảnh báo alert: ' + al);
        return { ok: true, data, log };
      } catch (e) {
        if (!NODUP && !/^TRÙNG:/.test(String((e && e.message) || e))) {
          try { const d = await dupSoBN(0); if (d) e = new Error(d); } catch (x) {}
        }
        let notices = [];
        try { notices = collectNotices(); } catch (x) {}
        return { ok: false, error: String((e && e.message) || e), log, notices };
      } finally { hookAlert(false); }
    },
  };
})();
'''
