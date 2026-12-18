# Thư viện thao tác trang VBDLIS chạy trong trang (Selenium execute_async_script).
#
# Lấy từ np-lib.js của tiện ích «VBDLIS điền nhanh Bắc Lũng» 1.0.1 (VERSION 34) – không sửa tay file này,
# sinh lại bằng build_np_lib.py. Khác bản gốc:
# - VERSION 35; Lưu kho: so Loại giấy tờ bằng isOpt, chờ Cập nhật hồ sơ quét tới 150 giây;
# - Kết ISO: cho phép hộp hỏi liên kết không gian / Tiếp tục;
# - thêm A_quyTrinhBL, A_nguoiNopBL, A_giayToBL, A_readSBN (Tiếp nhận theo video «Nhập bước 1»);
# - VERSION 37 (Python và JS cùng số); thêm QT_ticked (hỏi ô Đã xử lý của 1 tác vụ – Kết ISO không bấm lại);
# - VERSION 38: thêm SCR_detect (CHỈ ĐỌC màn hình đang mở: Quy trình xử lý, cửa sổ tác vụ, dòng hồ sơ đang chọn).
# - VERSION 41: bước 5 tác vụ theo tiện ích 1.22.3 (C_donTask, pháp lý 180 s + không có gì cập nhật, ISO tự tích,
#   Lưu kho chờ nút +, chọn người tải lại danh sách / 1 dòng)
# - VERSION 42: soát đối kháng – pháp lý đóng cửa sổ / không cập nhật được, ô bước nhận phải là «(Tiếp theo)»,
#   Lưu kho chờ Cập nhật theo số giấy tờ
# - VERSION 43: nghiệp vụ theo tiện ích 1.22.3 + 3 video: Tiếp nhận không tích «Đã xử lý», tích «Giấy tờ gửi về
#   một cửa»; Nhập đơn lấy «Số thứ tự hồ sơ» (B_soThuTu), Diện tích PL để trống; 5 tác vụ tích «Đã xử lý» trước
#   khi mở (pháp lý / giấy tờ / lưu kho), Giấy tờ chờ «Cập nhật thành công», Lưu kho «Chọn tập tin» + «Chỉnh sửa» Loại
# - VERSION 44: Lưu kho theo luồng Việt Yên mới – HT_lkOpen / HT_lkFile / HT_lkSave («+» → «Thêm tập tin» → Loại / Mô tả /
#   Tên giấy tờ → Lưu → «Tải lên» từng dòng → «Cập nhật» một lần); lỗi trước «Cập nhật» → «CHUA_LUU: …», captcha →
#   «CAPTCHA: …»; HT_luuKho giữ nguyên (không dùng từ v44 – giữ lại)
# - VERSION 45: hộp captcha nhận theo PHẦN TỬ (#vbd-ajax-recaptcha…, jcCap) – app không bấm nút nào của hộp đó, mọi bước
#   gặp hộp / ô captcha → «CAPTCHA: …»; bước mới CAP_after (giải xong: đóng hộp «… thành công» còn sót, đọc màn hình đang
#   ở đâu); hộp «… thành công» còn sót trước 1 bước → đóng rồi làm; HT_lkSave gọi lại sau captcha (again) không bấm
#   «Cập nhật» lần hai khi trang đã báo «Cập nhật thành công»

VERSION = 45

JS = r'''/*
 * Thư viện thao tác trang VBDLIS (bước riêng của Xã Bắc Lũng) – chạy trong MAIN world của trang (để dùng jQuery/Select2 của trang).
 * Mỗi bước được gọi qua window.__vbdBl.run(tenBuoc, thamSo) và luôn trả về {ok, data, log, error}.
 * Không đọc cookie/token, không gọi API nội bộ – chỉ thao tác giao diện như người dùng.
 */
(() => {
  const VERSION = 45;
  let DELAY = 2000; // thời gian chờ tải dữ liệu sau xác nhận/chuyển tiếp (ms), Extension gửi sang
  // Lần cuối NGƯỜI DÙNG bấm / gõ trên trang (sự kiện thật, isTrusted) – luồng Việt Yên không bấm nút khi người dùng đang thao tác
  if (!window.__vbdBlUserHook) {
    window.__vbdBlUserHook = true; window.__vbdBlUserAt = 0;
    ['mousedown', 'keydown', 'wheel', 'touchstart'].forEach((ev) => window.addEventListener(ev, (e) => { if (e.isTrusted) window.__vbdBlUserAt = Date.now(); }, true));
  }
  if (window.__vbdBl && window.__vbdBl.version === VERSION) return;

  // ---------- tiện ích chung ----------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const vis = (e) => !!(e && e.isConnected && (e.offsetWidth || e.offsetHeight || e.getClientRects().length));
  const norm = (s) => String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim();
  const low = (s) => norm(s).toLowerCase();
  const q = (sel, root = document) => (root ? root.querySelector(sel) : null);
  const qa = (sel, root = document) => (root ? [...root.querySelectorAll(sel)] : []);
  const J = () => window.jQuery;

  // đang chờ gì đó mà trang bật hộp "Số biên nhận … đã được sử dụng" → thôi chờ ngay (không đợi hết thời gian)
  let inDup = false;
  const dupOpen = () => { const j = openJc(); return !!j && /đã được sử dụng/i.test(norm(j.textContent)); };
  async function waitFor(fn, timeout = 15000, step = 200, label = '') {
    const t0 = Date.now();
    while (Date.now() - t0 < timeout) {
      try { const v = fn(); if (v) return v; } catch (e) { /* bỏ qua, thử lại */ }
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

  // Gán giá trị ô nhập như người dùng gõ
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


  // ---------- điền ô có định dạng (input mask / số) ----------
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
    // Cách 1: API inputmask hoặc jQuery .val() (thư viện mask móc vào valHooks)
    try {
      if (el.inputmask && el.inputmask.setValue) el.inputmask.setValue(s);
      else if (J()) J()(el).val(s);
      else setter.call(el, s);
    } catch (e) { setter.call(el, s); }
    fire('change');
    await sleep(150);
    if (sameVal(el, s, numeric)) { fire('blur'); await sleep(100); if (sameVal(el, s, numeric)) return; }
    // Cách 2: gõ từng ký tự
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


  // ---------- chờ trang tải xong dữ liệu ----------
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

  // ---------- bắt hộp alert() của trang trong lúc Extension thao tác ----------
  const alerts = [];
  const origAlert = window.alert;
  function hookAlert(on) {
    if (on) window.alert = (msg) => { alerts.push(norm(msg)); console.warn('[VBDLIS-Ext] alert bị chặn:', msg); };
    else window.alert = origAlert;
  }
  function takeAlert() { return alerts.length ? alerts.splice(0).join(' | ') : ''; }

  function topModal(prefix) { return qa(`[id^="${prefix}"]`).filter(vis).pop() || null; }
  const byText = (root, sel, text) => qa(sel, root).filter(vis).find((b) => norm(b.textContent) === text);

  // ---------- jQuery-confirm ----------
  const openJc = () => qa('.jconfirm.jconfirm-open').filter(vis).pop() || null;
  // ô captcha (VBDLIS: #vbd-ajax-recaptcha – canvas nền, mảnh ghép, thanh kéo «Thử lại» – nằm trong 1 hộp jconfirm):
  // nhận theo PHẦN TỬ đang hiện, cùng bộ chọn / cách xét «đang hiện» với cdp.CAPTCHA_DETECT_JS (chữ của hộp có thể không
  // nói gì tới captcha)
  const CAP_SEL = '#vbd-ajax-recaptcha, [id*="captcha" i], [class*="captcha" i], [data-sitekey], img[src*="captcha" i], iframe[src*="captcha" i], iframe[title*="captcha" i]';
  const capShown = (e) => {
    if (!e || !e.isConnected || e.closest('#vbdlis-auto-hud')) return false;
    const r = e.getBoundingClientRect(); if (!(r.width > 0 && r.height > 0)) return false;
    const s = getComputedStyle(e); return s.visibility !== 'hidden' && s.display !== 'none';
  };
  // hộp jconfirm đang chứa ô captcha → app KHÔNG bấm nút nào của hộp đó (AI / người dùng giải)
  const jcCap = (j) => !!j && qa(CAP_SEL, j).some(capShown);
  function jcInfo(j) {
    return {
      title: norm(q('.jconfirm-title', j) && q('.jconfirm-title', j).textContent),
      text: norm((q('.jconfirm-content', j) || j).textContent).slice(0, 400),
      buttons: qa('.jconfirm-buttons button', j).map((b) => norm(b.textContent)),
      red: /jconfirm-type-red/.test(j.innerHTML) || !!q('.jconfirm-buttons button.btn-red', j),
      cap: jcCap(j),
    };
  }
  async function jcClick(j, kind = 'ok') {
    if (jcCap(j)) throw new Error('CAPTCHA: trang đang hiện hộp captcha – app không bấm nút nào của hộp đó; bạn giải rồi bấm Tiếp tục');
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
  // thông báo trùng: "đã tồn tại", "Số biên nhận … đã được sử dụng cho hồ sơ khác"…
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
  // Hộp "Số biên nhận … đã được sử dụng cho hồ sơ khác" có thể bật ra ở BẤT KỲ lúc nào của Tiếp nhận (rời ô Số biên nhận,
  // thêm thửa, Lưu…) → bấm ĐỒNG Ý ngay và báo TRÙNG để tool ghi Trạng thái, sang hồ sơ sau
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
  // ô nhập theo nhãn (đúng nhãn, bỏ dấu *) trong một vùng
  function inputByLabel(root, re) {
    const lb = qa('label', root).filter(vis).find((l) => re.test(norm(l.textContent).replace(/\s*\*\s*$/, '')));
    if (!lb) return null;
    if (lb.htmlFor) { const x = document.getElementById(lb.htmlFor); if (x) return x; }
    const grp = lb.closest('.form-group, .col, [class*="col-"]') || lb.parentElement;
    return q('input:not([type=hidden]), textarea', grp);
  }
  // Hộp báo lỗi: hộp đỏ (jconfirm-type-red / nút btn-red, vd. "Không thể cập nhật dữ liệu pháp lý"), hoặc chữ báo lỗi
  // (theo DLG_ERR / ERR_TOAST của luồng Việt Yên – so không dấu)
  const ERR_RE = /(khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|^loi\b|\bloi:|vui long|chua chon|chua dap ung|khong co quyen|khong co ma dinh danh|\berror\b|exception)/;
  const fold = (x) => norm(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  // hộp đỏ chỉ tính là lỗi khi không phải câu hỏi xác nhận ("…có muốn / thật sự / xác nhận…?")
  const isErrorNotice = (info) => (!!info.red && !/\?|muon|xac nhan|that su/.test(fold(info.title + ' ' + info.text))) ||
    ERR_RE.test(fold(info.title)) || ERR_RE.test(fold(info.text));
  // gợi ý cách sửa cho các lỗi hay gặp trên trang thật
  function errHint(info) {
    const t = fold(info.title + ' ' + info.text);
    if (/ma dinh danh/.test(t)) return ' → GỢI Ý: chủ sử dụng trong đơn chưa có mã định danh (CCCD 12 số; CMND 9 số không đủ). Mở Nhập đơn đăng ký → sửa người đó: Loại giấy tờ = Căn cước công dân, Số giấy tờ + Mã số định danh = số CCCD 12 số → Lưu, rồi làm lại Cập nhật dữ liệu pháp lý.';
    if (/chua dap ung nhom/.test(t)) return ' → GỢI Ý: thông tin đăng ký (chủ / thửa) còn thiếu so với yêu cầu nhóm dữ liệu – xem chi tiết trong hộp, sửa ở Nhập đơn đăng ký rồi làm lại.';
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

  // Bấm một nút rồi xử lý mọi hộp thông báo cho tới khi doneFn() đúng
  // allow: chỉ Đồng ý những hộp có chữ khớp (hộp hỏi của đúng bước này / báo thành công); hộp lạ → dừng, không bấm
  async function actAndSettle(btn, doneFn, label, notices, { timeout = 30000, quietMs = 0, allow = null } = {}) {
    click(btn);
    const t0 = Date.now(); let last = Date.now();
    while (Date.now() - t0 < timeout) {
      const j = openJc();
      if (j) {
        const info = jcInfo(j); notices.push(info); last = Date.now();
        if (info.cap) throw new Error(`CAPTCHA: ${label}: trang hiện hộp captcha – app không bấm gì; bạn giải rồi bấm Tiếp tục`);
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

  // ---------- theo tiện ích 1.22.3: thông báo nổi + hộp tự trả lời ----------
  const ERR_TOAST = /(khong thanh cong|that bai|^loi\b|\b(co|bi|gap|xay ra) loi\b|vui long|chua chon|khong the|khong duoc|khong co quyen|\berror\b)/;
  const ERR_W = /(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi)/;
  const txtSp = (el) => { const p = []; const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n && p.length < 200; n = w.nextNode()) p.push(n.nodeValue); return norm(p.join(' ')); };
  const toastEls = () => qa('.jq-toast-single, .toast, .noty_bar, .growl, .swal2-popup').filter(vis);
  const toastInfo = (t) => ({ title: 'toast', text: txtSp(t).slice(0, 300), cls: String(t.className || '') });
  const toastBad = (x) => ERR_TOAST.test(fold(x.text)) || /toast-error|toast-warning|swal2-error|jq-icon-error|jq-icon-warning/.test(x.cls);
  const toastOk = (x) => !ERR_TOAST.test(fold(x.text)) && (/toast-success|swal2-success|jq-icon-success/.test(x.cls) || /thanh cong/.test(fold(x.text)));
  function newToasts(seen) { const out = []; for (const t of toastEls()) { if (seen.has(t)) continue; seen.add(t); out.push(toastInfo(t)); } return out; }
  // hộp hỏi được tự Đồng ý (AUTO_DIALOGS của tiện ích)
  const AUTO_F = /cap nhat (lai )?dia chi tai san|giay to tuy than da ton tai|lien ket 3 khoi.*tiep tuc/;
  const ASK_W = /\?|co muon|co chac|ban muon|that su muon|hay khong|xac nhan/;
  // hộp captcha: không có nút nào để app bấm (jcSole / jcYes / lkAck đều bỏ qua)
  const jcBtns = (j) => (jcCap(j) ? [] : qa('.jconfirm-buttons button', j).filter((b) => vis(b) && norm(b.textContent) && !/^[×x]$/.test(norm(b.textContent))));
  // hộp chỉ có đúng 1 nút Đồng ý / OK / Đóng và không hỏi gì (soleOk của tiện ích)
  const jcSole = (j) => { const bs = jcBtns(j); const i = jcInfo(j); return bs.length === 1 && /^(dong y|ok|dong)$/.test(fold(bs[0].textContent)) && !ASK_W.test(fold(i.title + ' ' + i.text)) ? bs[0] : null; };
  // hộp «… thành công» app đã đóng (window.__vbdBlOk, giữ 30 hộp cuối): HT_lkSave gọi lại sau captcha nhờ đó biết trang
  // đã lưu cho lần bấm «Cập nhật» trước → không bấm lần hai
  const okNote = (i) => {
    const a = (window.__vbdBlOk = Array.isArray(window.__vbdBlOk) ? window.__vbdBlOk : []);
    a.push({ t: Date.now(), title: String(i.title || ''), text: String(i.text || '').slice(0, 200) });
    if (a.length > 30) a.splice(0, a.length - 30);
  };
  // hộp chỉ báo «… thành công» (đúng 1 nút Đồng ý / OK / Đóng, không hỏi, không báo lỗi, không có captcha) còn mở
  // → bấm cho đóng, ghi lại; trả về chữ của hộp (null: không phải hộp đó, không bấm gì)
  async function jcOkClose(j, log) {
    if (!j) return null;
    const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
    const one = jcSole(j);
    if (!one || i.cap || !/thanh cong/.test(f) || ERR_W.test(f) || isErrorNotice(i)) return null;
    okNote(i);
    click(one);
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, '').catch(() => null);
    if (log) log.push(`Đóng hộp «${i.title ? i.title + ': ' : ''}${i.text.slice(0, 120)}» còn mở`);
    return { title: i.title, text: i.text.slice(0, 200) };
  }
  // trang báo tập tin chưa ký số (KY_SO của tiện ích 1.22.3)
  const KY_SO = /chua duoc ky so|ky so tap tin/;
  // so tên dòng / tên giấy tờ (không dấu, bỏ dấu * cuối)
  const sameName = (s, n) => fold(s).replace(/[\s*]+$/, '') === fold(n);
  // chữ của ô (ô có ô nhập chữ: giá trị ô đó)
  const cellVal = (td) => { if (!td) return ''; const i = q('input[type="text"], input:not([type]), textarea', td); const v = i ? norm(i.value) : ''; return v || norm(td.textContent); };
  // chữ của nút (nút chỉ có biểu tượng: theo title / aria-label)
  const btnTxt = (b) => {
    const f = (s) => fold(s || '').replace(/[^a-z0-9 ]+/g, ' ').replace(/\s+/g, ' ').trim();
    return f(b.value || b.textContent) || f(b.title || b.getAttribute('aria-label') || b.getAttribute('data-original-title'));
  };
  // đúng MỘT nút khớp chữ trong root (trùng thì lấy nút ở chân cửa sổ, vẫn phải một) – btn1 của tiện ích
  const btnOne = (root, re) => {
    if (!root) return null;
    const cs0 = qa('button, a, input[type="button"], input[type="submit"]', root).filter((b) => vis(b) && !b.disabled && re.test(btnTxt(b)));
    const cs = cs0.filter((b) => !cs0.some((o) => o !== b && b.contains(o)));
    if (cs.length <= 1) return cs[0] || null;
    const f = cs.filter((b) => b.closest('.modal-footer, .panel-footer'));
    return f.length === 1 ? f[0] : null;
  };
  // bảng trong root có hàng tiêu đề chứa cột headRe (so không dấu) – DataTables có thể tách tiêu đề / thân thành 2 bảng
  function gridOf(root, headRe) {
    if (!root) return null;
    const head = qa('tr', root).find((tr) => [...tr.cells].some((h) => headRe.test(fold(h.textContent))));
    if (!head) return null;
    const hc = [...head.cells];
    const heads = hc.map((h) => fold(h.textContent));
    const n = hc.length;
    const t0 = head.closest('table');
    const bodyOf = (t) => (t ? qa('tbody > tr', t).filter((tr) => tr !== head && !q('th', tr) && tr.cells.length > 1) : []);
    let body = bodyOf(t0).filter((tr) => tr.cells.length === n);
    if (!body.length) {
      const t1 = qa('table', root).find((t) => t !== t0 && bodyOf(t).some((tr) => tr.cells.length === n));
      body = bodyOf(t1).filter((tr) => tr.cells.length === n);
    }
    return { hc, heads, col: (re) => heads.findIndex((h) => re.test(h)), rows: body.filter(vis) };
  }
  // đóng 1 cửa sổ (Đóng / Thoát / ×) – không lưu; hiện hộp hỏi → dừng
  async function closeWin(w, what) {
    if (!w || !vis(w)) return;
    const x = byText(w, 'button, a.btn', 'Đóng') || byText(w, 'button, a.btn', 'Thoát') || qa('.close, [data-dismiss="modal"]', w).find(vis);
    click(must(x, 'nút Đóng ' + what));
    await waitFor(() => !vis(w) || openJc(), 15000, 200, 'đóng ' + what);
    const j = openJc();
    if (j) { const i = jcInfo(j); throw new Error(`Đóng ${what} hiện hộp "${i.title} – ${i.text}" – kiểm tra tay`); }
    await sleep(300);
  }
  async function jcYes(j, re = /^(dong y|co|ok)$/) {
    const b = jcBtns(j).find((x) => re.test(fold(x.textContent)));
    if (!b) return false;
    click(b);
    await waitFor(() => !j.isConnected || !j.classList.contains('jconfirm-open') || !vis(j), 8000, 100, 'đóng hộp thoại');
    await sleep(DELAY);
    return true;
  }
  // Bấm nút rồi theo dõi: thông báo nổi báo lỗi → dừng; hộp tự trả lời (AUTO_F) → Đồng ý; hộp lỗi → OK rồi dừng;
  // hộp báo thành công → OK; hộp lạ → dừng, không bấm. okRe (so không dấu): phải thấy thông báo khớp mới coi là xong.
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
        if (info.cap) throw new Error(`CAPTCHA: ${label}: trang hiện hộp captcha – app không bấm gì; bạn giải rồi bấm Tiếp tục`);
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

  // ---------- Select2 ----------
  const s2Items = () => qa('.select2-container--open .select2-results__option')
    .filter((x) => !x.classList.contains('select2-results__message') && !x.classList.contains('loading-results') &&
      x.getAttribute('aria-disabled') !== 'true');

  function typeInto(f, text) {
    const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    setter.call(f, text);
    f.dispatchEvent(new Event('input', { bubbles: true }));
    f.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'a' }));
  }

  // Nút “+ Thêm tổ dân phố "…"” VBDLIS hiện trong dropdown khi gõ tên không có trong danh sách (vd. Ba Gò)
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
    // có gợi ý khớp → chọn; không có gợi ý mà có nút “+ Thêm …” (chờ addAfter ms cho chắc danh sách đã lọc xong) → bấm nút đó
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
    // Danh sách lựa chọn có thể tải sau (vd. quy trình tải sau khi chọn xã) → chờ tối đa 20 giây
    // "want" là value của lựa chọn hoặc chữ hiển thị (khớp nguyên văn, hoặc chữ hiển thị bắt đầu bằng "want")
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
      try { await sel2UI(el, (li) => { const d = $(li).data('data'); return d && String(d.id) === String(value); }); } catch (e) { /* dùng cách dự phòng */ }
      if (!ok()) {
        $(el).val(value).trigger('change');
        $(el).trigger({ type: 'select2:select', params: { data: { id: value, text: opt.text, element: opt } } });
      }
    } else {
      el.value = value; el.dispatchEvent(new Event('change', { bubbles: true }));
    }
    await waitFor(ok, 6000, 100, `chọn ${el.name} = ${value}`);
  }

  // Tìm theo chữ, chọn gợi ý đầu tiên khớp (dùng cho Tổ dân phố)
  // Điền cửa sổ "Thông tin cá nhân": Họ tên, Ngày/Năm sinh, Giới tính, Số giấy tờ (CCCD), Tổ dân phố; đọc lại kiểm tra
  // Popup "Thông tin cá nhân": Bắc Lũng (trong Hộ gia đình) = #mdlCaNhanChiTiet-…;
  // Việt Yên (Thêm → Cá nhân, đọc DOM 24/11) = #mdlChiTietChuSuDung-… chứa #vModuleCaNhanChiTietV2-… và nút #btnSaveCaNhan-…
  function caNhanModal() {
    return topModal('mdlCaNhanChiTiet-') ||
      qa('[id^="mdlChiTietChuSuDung-"]').filter(vis).filter((m) => q('[id^="btnSaveCaNhan-"]', m) && q('[id^="vModuleCaNhanChiTiet"]', m)).pop() || null;
  }
  async function fillCaNhan(cm, a, log, who) {
    await sleep(700);
    setVal(must(q('input[name="hoTen"]', cm), 'Họ tên'), a.hoTen);
    if (a.ngaySinh && !a.onlyNamSinh) await fill(q('input[name="ngaySinh"]', cm), a.ngaySinh, { label: 'Ngày sinh' });
    await sleep(300);
    // Năm sinh: ô name=namSinh, không có thì tìm theo nhãn "Năm sinh :" (Việt Yên chỉ điền ô này, Ngày sinh để trống)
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
      // Việt Yên: tổ dân phố chọn thử (không được thì bỏ qua), Địa chỉ chi tiết = địa chỉ trong dữ liệu
      const tdp = q('select[name="toDanPhoId"]', cm);
      if (a.thon && tdp) { try { await sel2Search(tdp, a.thon, log); } catch (e) { log.push(`Tổ dân phố "${a.thon}": ${e.message} – bỏ qua, chỉ ghi Địa chỉ chi tiết`); } }
      await sleep(400);
      const dct = must(q('input[name="diaChiChiTiet"]', cm), 'ô Địa chỉ chi tiết');
      setVal(dct, a.diaChiChiTiet); await sleep(200);
      if (norm(dct.value) !== norm(a.diaChiChiTiet)) throw new Error(`Không ghi được Địa chỉ chi tiết của ${who}`);
    } else if (a.thon && q('select[name="toDanPhoId"]', cm)) await sel2Search(q('select[name="toDanPhoId"]', cm), a.thon, log);
    if (norm(q('input[name="hoTen"]', cm).value) !== norm(a.hoTen)) throw new Error(`Họ tên ${who} không khớp`);
    { const sg = norm(q('input[name="soGiayTo"]', cm).value);
      if (a.cccd && sg !== a.cccd) throw new Error(`Số giấy tờ ${who} không khớp`);
      if (!a.cccd && sg) log.push(`${who}: Excel không có số giấy tờ, trang tự điền sẵn "${sg}" – giữ nguyên`); }
    if (gt.checked !== a.gioiTinhNam) throw new Error(`Giới tính ${who} không khớp`);
    log.push(`Đã điền ${who}: ${a.hoTen} · ${a.onlyNamSinh ? 'năm sinh ' + a.namSinh : (a.ngaySinh || a.namSinh)} · ${a.gioiTinhNam ? 'Nam' : 'Nữ'} · ${idOf(a)}${a.diaChiChiTiet ? ' · ' + a.diaChiChiTiet : ''}`);
  }
  // Bấm Lưu cửa sổ Cá nhân; "Giấy tờ tùy thân đã tồn tại…" → ĐỒNG Ý (quy tắc Q3); thông báo khác → dừng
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

  // Bấm nút mở hộp chọn file (vd. "Tải lên") nhưng không để hộp chọn file của máy hiện ra:
  // trong lúc bấm, mọi input[type=file] bị gọi click()/showPicker() nhận luôn "file" rồi phát sự kiện change.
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
      if (trigger) { click(trigger); try { await waitFor(() => used, 4000, 100, 'ô chọn file'); } catch (e) { /* dùng dự phòng */ } }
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

  // lựa chọn khớp "want": value bằng want, hoặc chữ hiển thị bằng / bắt đầu bằng want (không phân biệt hoa thường)
  function findOpt(el, want) {
    const w = norm(want).toLowerCase(); if (!w) return null;
    const os = [...el.options];
    return os.find((o) => String(o.value) === String(want)) ||
      os.find((o) => norm(o.textContent).toLowerCase() === w) ||
      os.find((o) => o.value && o.value !== '0' && norm(o.textContent).toLowerCase().startsWith(w)) || null;
  }
  // ô chọn đang ở đúng lựa chọn "want" chưa
  const isOpt = (el, want) => { const o = el && findOpt(el, want); return !!o && String(el.value) === String(o.value); };

  async function sel2Search(el, text, log) {
    must(el, 'dropdown tìm kiếm');
    const term = low(text);
    const $ = J();
    // chỉ bấm “+ Thêm tổ dân phố” khi nút ghi đúng tên đang tìm (vd. Thêm tổ dân phố "Ba Gò")
    const esc = String(text).normalize('NFC').trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const addRe = new RegExp('^\\+?\\s*Thêm\\s+tổ\\s+dân\\s+phố\\s*["“”\']?\\s*' + esc + '\\s*["“”\']?$', 'i');
    // (3.1.11) chọn gợi ý KHỚP NHẤT, không lấy gợi ý đầu tiên có chứa chữ (ảnh 27/11: gõ “Ngạc” → gợi ý đầu “Ngạc Làng”,
    // đúng phải là “Thôn Ngạc” ở dưới). Bỏ chữ “Thôn / Tổ dân phố / Xóm…” ở đầu rồi so:
    // 4 = trùng hẳn (“Thôn Ngạc” = “Ngạc”) · 2 = bắt đầu bằng tên + chữ khác (“Ngạc Làng”) · 1 = chỉ chứa tên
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
      // chỉ có gợi ý gần đúng: chờ thêm cho danh sách lọc xong; có nút “+ Thêm tổ dân phố "<đúng tên>"” thì để bấm nút đó
      if (Date.now() - t0 < 3000 || s2AddBtn(addRe)) return false;
      return true;
    };
    let data = null;
    try { data = await sel2UI(el, pick, text, { addRe, addAfter: 3200 }); } catch (e) { /* dự phòng */ }
    if (data && data.added) {
      if (log) log.push(`Tổ dân phố "${text}" chưa có trong danh sách → bấm “${data.text}”`);
      const rendered = () => { const c = el.nextElementSibling; const r = c && c.querySelector && c.querySelector('.select2-selection__rendered'); return low(r ? r.textContent : ''); };
      const okAdd = () => (el.value && el.value !== '0') || low(el.selectedOptions[0] ? el.selectedOptions[0].text : '').includes(term) || rendered().includes(term);
      // VBDLIS hỏi lại (ảnh 27/11): “Xác nhận – Bạn có thật sự muốn thêm tổ dân phố <b>Ba Gò</b> vào đơn vị hành chính đang chọn hay không?”
      // [Đồng ý] [Không] → chỉ bấm Đồng ý khi hộp đúng câu hỏi thêm tổ dân phố VÀ có đúng tên đang thêm
      const jcAdd = () => { const j = openJc(); if (!j) return null; const i = jcInfo(j); return /thêm tổ dân phố/i.test(i.text) && low(i.text).includes(term) ? j : null; };
      const r1 = await waitFor(() => (okAdd() ? 'ok' : jcAdd()), 6000, 150, 'hỏi xác nhận thêm tổ dân phố').catch(() => null);
      if (r1 && r1 !== 'ok') {
        const i = jcInfo(r1);
        await jcClick(r1, 'ok');
        if (log) log.push(`Hộp “${i.title}”: ${i.text.slice(0, 120)} → bấm “Đồng ý”`);
      } else if (!r1 && openJc()) {
        const i = jcInfo(openJc());
        throw new Error(`Đã bấm “${data.text}” nhưng hiện hộp thoại lạ “${i.title}: ${i.text.slice(0, 150)}” – xem và bấm tay rồi chạy tiếp`);
      }
      try { await waitFor(okAdd, 10000, 200, 'thêm tổ dân phố ' + text); }
      catch (e) { throw new Error(`Đã bấm “${data.text}” nhưng ô Tổ dân phố chưa nhận "${text}" sau 10 giây – xem trang, chọn tay rồi chạy tiếp`); }
      if (qa('.select2-container--open .select2-results').length) J()(el).select2('close');
      if (log) log.push(`Tổ dân phố: "${text}" → ${el.value || '(mới thêm)'} (${norm(el.selectedOptions[0] ? el.selectedOptions[0].text : '') || rendered()})`);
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
    const chon = norm(el.selectedOptions[0] && el.selectedOptions[0].text);
    if (log) log.push(`Tổ dân phố: "${text}" → ${el.value} (${chon})` + (score(chon) < 4 ? ` ⚠ không có thôn trùng hẳn tên "${text}" – đã chọn gợi ý gần nhất, kiểm tra lại` : ''));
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

  // ---------- cây jsTree trong popup Nhập đơn đăng ký ----------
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
  // Số biên nhận khớp chính xác (không để .160.21 khớp nhầm .160.212)
  const hasSoBN = (text, soBN) => new RegExp(String(soBN).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![\\d.])').test(text);
  // CCCD xuất hiện đúng dãy số (không dính chữ số khác) trong text; đếm số lần (phát hiện thêm trùng)
  const cccdCount = (text, cccd) => (String(text || '').match(new RegExp(`(^|\\D)${cccd}(?=\\D|$)`, 'g')) || []).length;
  const hasCccd = (text, cccd) => cccdCount(text, cccd) > 0;
  // Chủ không có CCCD (Bắc Lũng cho để trống): nhận theo họ tên, không dính chữ cái trước/sau
  const nameCount = (text, name) => {
    const n = norm(name).normalize('NFC');
    if (!n) return 0;
    const esc = n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    // sau tên không được là chữ, kể cả sau dấu cách: "Trần Thị Thu" không khớp trong "Trần Thị Thu Hà"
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
  // Diện tích trên cây có thể là 1445.3 / 1445,3 / 1.445,3 / 1,445.3 → thử mọi cách đọc
  function numCands(s) {
    s = String(s || '').trim();
    const out = new Set();
    [s.replace(/,/g, ''), s.replace(/\./g, '').replace(',', '.'), s.replace(',', '.')]
      .forEach((x) => { const v = parseFloat(x); if (!isNaN(v)) out.add(v); });
    return [...out];
  }
  const sameArea = (shown, excel) => numCands(shown).some((v) => Math.abs(v - parseFloat(excel)) < 1e-6);

  // Dữ liệu 1 dòng DataTables → {khóa: chữ} phẳng (để app ghép họ tên / số thửa) – chỉ đọc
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

  // ---------- Quy trình xử lý ----------
  const QT = '#modalQuyTrinhXuLy';
  async function ensureTicks(codes, log) {
    const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 15000, 200, 'popup Quy trình xử lý');
    await sleep(DELAY);
    for (const code of codes) {
      const cb = await waitFor(() => q(`input[type="checkbox"][data-actioncode="${code}"]`, m), 15000, 200, 'ô Đã xử lý ' + code);
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 4000, 100, 'tick ' + code); log && log.push('Đã tick Đã xử lý: ' + code); }
    }
    return qa('tbody tr', m).map((r) => norm(r.cells[1] && r.cells[1].textContent) + (q('input[type=checkbox]', r) && q('input[type=checkbox]', r).checked ? ' [x]' : ' [ ]'));
  }

  // ---------- Lưu kho hồ sơ quét – luồng Việt Yên mới (v44: HT_lkOpen / HT_lkFile / HT_lkSave) ----------
  // Chép từ các hàm cục bộ của HT_luuKho (HT_luuKho giữ nguyên – không dùng từ v44, giữ lại).
  const lkWin = () => q('#mdlRemoteForm');
  const lkModalOf = (sel) => { const x = qa(sel).find(vis); const w = x && x.closest('.modal'); return w && w !== lkWin() && vis(w) ? w : null; };
  // cửa sổ «Hồ sơ quét» (mdlAddHoSoQuet-…): «Thêm tập tin», bảng «Danh sách tập tin» (#tbDanhSachFile), «Cập nhật»
  const lkHsqWin = () => topModal('mdlAddHoSoQuet-') || lkModalOf('#btnCapNhatHoSoQuet') || lkModalOf('#btnAddFileHoSoQuet') || lkModalOf('#tbDanhSachFile');
  // cửa sổ «Thông tin hồ sơ quét» (mdlChiTietHoSoQuet-…): Loại hồ sơ quét / Mô tả / Tên giấy tờ, «Lưu»
  const lkTtWin = () => topModal('mdlChiTietHoSoQuet-') || lkModalOf('#btnLuuHoSoQuet');
  // hồ sơ quét ĐÃ lưu của Lưu kho (mỗi lần «Cập nhật» thành công thêm 1 mục)
  const lkRecs = (m = lkWin()) => qa('#lstHoSoQuet .hosoquet-item', m);
  const lkEsc = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // tên n có trong chữ t (t đã fold) thành một cụm riêng (không dính chữ / số liền trước, liền sau: «TBT 12_3» ≠ «TBT 12_34»)
  const lkWordIn = (t, n) => new RegExp('(^|[^a-z0-9_])' + lkEsc(fold(n)) + '($|[^a-z0-9_])').test(t);
  // «Dòng đã có tập tin tải lên» – MỘT hàm duy nhất cho cả 3 bước (theo scanRows().uploaded của tiện ích Việt Yên):
  // dòng chưa có tập tin chỉ hiện nút «Tải lên» (#btnUploadFile); tải lên xong trang ẩn «Tải lên» và hiện nút «Xem tập tin»
  // (#btnReviewFileHoSoQuet) / «Xóa tập tin» (#btnDeleteFile) của dòng. Chỉ tin các nút đó đang HIỆN: không đoán theo chữ
  // tên tập tin trong ô (chữ có thể hiện trước khi tải xong), không đòi «Tải lên» phải ẩn (trang có thể vẫn để nút đó).
  function lkUploaded(tr) {
    return qa('a, button, input[type="button"]', tr)
      .some((b) => vis(b) && (/^btn(ReviewFile|DeleteFile)/i.test(b.id || '') || /^(xem|xoa) tap tin$/.test(btnTxt(b))));
  }
  // bảng «Danh sách tập tin» của cửa sổ Hồ sơ quét → [{tr, input, id, ten, loai, uploaded}] (null: cửa sổ chưa mở).
  // Nhận dòng theo cột «Tên giấy tờ» (Bắc Lũng có nhiều dòng cùng loại Thông báo); bảng không có cột đó thì theo «Mô tả»
  // (app ghi Mô tả = Tên giấy tờ). loai = chữ cột «Loại hồ sơ quét» (null: bảng không có cột này).
  function lkRows() {
    const w = lkHsqWin();
    if (!w) return null;
    const t = qa('#tbDanhSachFile', w).find(vis);
    const root = t ? (t.closest('.dataTables_wrapper') || t) : w;
    const g = gridOf(root, /^ten giay to\b/) || gridOf(root, /^mo ta\b/) || gridOf(root, /^loai (ho so quet|giay to)\b/);
    const iTen = g ? g.col(/^ten giay to\b/) : -1;
    const iName = iTen >= 0 ? iTen : (g ? g.col(/^mo ta\b/) : -1);
    const iLoai = g ? g.col(/^loai (ho so quet|giay to)\b/) : -1;
    const trs = g ? g.rows : qa('tbody tr', root).filter((r) => vis(r) && q('input[type="file"]', r));
    if (trs.length && iName < 0) throw new Error('Bảng «Danh sách tập tin» không có cột «Tên giấy tờ» / «Mô tả» – app không biết dòng nào là giấy tờ nào');
    return trs.map((tr) => {
      const cs = [...tr.cells];
      const input = q('input[type="file"]', tr);
      const lc = iLoai >= 0 ? cs[iLoai] : null;
      const sl = lc && q('select', lc);
      return {
        tr, input,
        id: (input && input.getAttribute('data-id')) || tr.getAttribute('data-id') || '',
        ten: cellVal(cs[iName]),
        loai: !lc ? null : sl ? norm((sl.options[sl.selectedIndex] || {}).text || '') : cellVal(lc),
        uploaded: lkUploaded(tr),
      };
    });
  }
  const lkBrief = (r) => ({ ten: r.ten, loai: r.loai, uploaded: r.uploaded });

  // ---------- captcha «Tôi không phải là người máy»: chỉ PHÁT HIỆN (không giải) – TƯƠNG ĐƯƠNG cdp.CAPTCHA_DETECT_JS ----------
  const CAP_RE = /captcha|recaptcha|hcaptcha|geetest|turnstile|g-recaptcha/i;
  // hộp / chữ hỏi xác thực người dùng (so không dấu) – như captchaText của tiện ích
  const CAP_TXT = /xac (thuc|nhan) nguoi dung|khong phai (la )?nguoi may|not a robot|captcha/;
  // ô mã trả lời của reCAPTCHA / hCaptcha / Turnstile: có mã (> 20 ký tự) = người dùng đã giải xong
  const CAP_DONE = 'textarea[name="g-recaptcha-response"], textarea.g-recaptcha-response, textarea[name="h-captcha-response"], input[name="cf-turnstile-response"]';
  // giải xong thì khung reCAPTCHA / hCaptcha / Turnstile vẫn hiện (dấu tích xanh) → không tính khung đó nữa
  const capSolved = () => qa(CAP_DONE).some((x) => String(x.value || '').length > 20);
  // phần tử captcha đang hiện (như cdp.CAPTCHA_DETECT_JS – Python cũng thấy)
  function capVisEl() {
    const solved = capSolved();
    const done = (e) => solved && !!e.closest('[data-sitekey], .g-recaptcha, .h-captcha, .cf-turnstile');
    if (qa('[id*="captcha" i], [class*="captcha" i], [data-sitekey], img[src*="captcha" i]').some((e) => capShown(e) && !done(e))) return true;
    return qa('iframe').some((f) => CAP_RE.test([f.src, f.title, f.name, f.id, String(f.className || '')].join(' ')) && capShown(f) && !done(f));
  }
  function capVis() {
    if (capVisEl()) return true;
    const shown = capShown;
    const solved = capSolved();
    const done = (e) => solved && !!e.closest('[data-sitekey], .g-recaptcha, .h-captcha, .cf-turnstile');
    // cộng thêm: chữ «Tôi không phải là người máy» / «not a robot» đang hiện
    const tw = document.createTreeWalker(document.body || document.documentElement, NodeFilter.SHOW_TEXT);
    for (let n = tw.nextNode(); n; n = tw.nextNode()) {
      const v = n.nodeValue;
      if (!v || v.length > 300 || !/[yY]|robot/.test(v)) continue;
      const p = n.parentElement;
      if (p && !p.closest('script, style, template, noscript') && /khong phai (la )?nguoi may|not a robot/.test(fold(v)) && shown(p) && !done(p)) return true;
    }
    return false;
  }

  // hộp captcha: có ô captcha (jcCap) hoặc chữ hỏi xác thực người dùng
  const capDlg = (i) => !!i.cap || CAP_TXT.test(fold(i.title + ' ' + i.text));
  // captcha đang hiện: trong hộp jconfirm đang mở, hoặc phần tử captcha ở đâu đó trên trang (Python cũng thấy)
  const capNow = () => jcCap(openJc()) || capVisEl();
  // hộp jconfirm bật ra khi đang làm Lưu kho mới → lỗi: hộp hỏi xác thực người dùng → «CAPTCHA: …», hộp khác → lỗi thường
  const lkDlgErr = (i, what) => (capDlg(i)
    ? new Error(`CAPTCHA: ${what}, trang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`)
    : new Error(`${what}, trang báo "${i.title} – ${i.text}"${errHint(i)} – xem trên trang rồi chạy lại`));
  // trước khi bấm nút: đang có hộp mở sẵn → không bấm
  const lkNoDlg = (what) => {
    const j = openJc(); if (!j) return;
    const i = jcInfo(j);
    if (capDlg(i)) throw new Error(`CAPTCHA: trang đang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`);
    throw new Error(`Trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm ${what}; trả lời / đóng hộp đó rồi chạy lại`);
  };
  // hộp có 1 nút (OK / Đồng ý) báo lỗi → bấm cho hộp đóng (trang chưa lưu gì), rồi báo lỗi
  async function lkAck(j) {
    const one = jcSole(j);
    if (one) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thông báo').catch(() => null); }
  }
  // lỗi TRƯỚC khi bấm «Cập nhật»: đóng cửa sổ con (Thông tin hồ sơ quét, Hồ sơ quét – không lưu) nếu đóng được;
  // trả ghi chú phần chưa đóng được (đang có hộp mở / bấm Đóng bị hỏi lại) để người dùng đóng tay
  async function lkCloseKids(log) {
    const left = [];
    for (const [fn, what] of [[lkTtWin, 'cửa sổ Thông tin hồ sơ quét'], [lkHsqWin, 'cửa sổ Hồ sơ quét']]) {
      const w = fn();
      if (!w) continue;
      if (openJc()) { left.push(what); continue; }
      try { await closeWin(w, what); log && log.push(`Đã đóng ${what} (chưa lưu gì)`); } catch (e) { left.push(what); }
    }
    return left.length ? ` (app chưa đóng được ${left.join(', ')} – bạn đóng tay)` : '';
  }
  // lỗi trước «Cập nhật» → «CHUA_LUU: …» (Python: an toàn, không khoá TB) sau khi đóng cửa sổ con;
  // «CAPTCHA: …» giữ nguyên, KHÔNG đóng gì (người dùng giải trên cửa sổ đang mở rồi app làm tiếp)
  async function lkFail(e, log) {
    const msg = String((e && e.message) || e);
    if (/^CAPTCHA:/.test(msg)) return e instanceof Error ? e : new Error(msg);
    const why = msg.replace(/^CHUA_LUU:\s*/, '');
    if (/^CAPTCHA:/.test(why)) return e instanceof Error ? e : new Error(msg);
    // lỗi lúc captcha đang hiện (hộp captcha không nói gì tới captcha, hết giờ chờ…) → coi là captcha, không đóng cửa sổ nào
    if (capNow()) return new Error('CHUA_LUU: CAPTCHA: ' + why);
    let note = '';
    try { note = await lkCloseKids(log); } catch (x) { note = ''; }
    return new Error('CHUA_LUU: ' + why + note);
  }
  // run(): hộp đang mở sẵn trước 3 bước Lưu kho mới – hộp hỏi xác thực người dùng → «CAPTCHA: …»; HT_lkOpen / HT_lkFile
  // → «CHUA_LUU: …» (chưa lưu gì; hộp đang mở nên không đóng cửa sổ nào – chạy lại sẽ làm tiếp trên cửa sổ đang mở);
  // HT_lkSave giữ lỗi thường (lần gọi trước có thể đã bấm «Cập nhật»)
  function lkPreDlg(step, i, e) {
    if (!/^HT_lk(Open|File|Save)$/.test(step)) return e;
    if (capDlg(i)) return new Error(`CAPTCHA: trang đang hỏi "${i.title} – ${i.text}" – bạn xác nhận / giải rồi bấm Tiếp tục`);
    return step === 'HT_lkSave' ? e : new Error('CHUA_LUU: ' + e.message);
  }
  // chờ cửa sổ Lưu kho tải xong danh sách hồ sơ quét: 3 lần đọc liền (cách 0,5 giây) giống nhau
  // (danh sách của đơn / hồ sơ trước có thể còn hiện một lúc sau khi chọn đơn)
  async function lkSettled(m, ms = 30000) {
    const t0 = Date.now(); let prev = ''; let same = 0;
    for (;;) {
      const list = q('#lstHoSoQuet', m); const tree = q('#treeThongTinDangKy', m);
      const ready = !!list && !!q('.empty, .hosoquet-item', list) && !(tree && q('.jstree-loading', tree)) && !busy(m);
      const sg = ready ? lkRecs(m).length + '#' + norm(list.textContent).length : '';
      same = sg && sg === prev ? same + 1 : 0;
      if (same >= 2) return;
      prev = sg;
      if (Date.now() - t0 > ms) throw new Error('Hết thời gian chờ: cửa sổ Lưu kho hồ sơ quét chưa tải xong danh sách hồ sơ quét – chờ trang tải xong rồi chạy lại');
      await sleep(500);
    }
  }
  // trang đang ở đâu (chỉ đọc) – để app ghi nhật ký sau khi giải captcha rồi làm tiếp đúng bước
  function pageWhere() {
    const out = {}; const say = [];
    const j = openJc();
    if (j) { const i = jcInfo(j); out.dlg = { title: i.title, text: i.text.slice(0, 160), cap: i.cap }; say.push(`hộp «${i.title ? i.title + ': ' : ''}${i.text.slice(0, 80)}»`); }
    if (lkTtWin()) { out.ttWin = true; say.push('cửa sổ Thông tin hồ sơ quét'); }
    if (lkHsqWin()) {
      let rs = []; try { rs = lkRows() || []; } catch (e) { rs = []; }
      out.hsqWin = { rows: rs.length, uploaded: rs.filter((r) => r.uploaded).length };
      say.push(`cửa sổ Hồ sơ quét (${rs.length} dòng, ${out.hsqWin.uploaded} đã tải tập tin)`);
    }
    const m = lkWin();
    if (m && vis(m)) { out.lkWin = { recs: lkRecs(m).length }; say.push(`cửa sổ Lưu kho (${out.lkWin.recs} hồ sơ quét đã lưu)`); }
    if (vis(q(QT))) { out.qt = true; say.push('Quy trình xử lý'); }
    out.path = location.pathname;
    out.text = say.length ? say.join(' › ') : `trang ${location.pathname}`;
    return out;
  }
  // «Thêm tập tin» → cửa sổ Thông tin hồ sơ quét: Loại hồ sơ quét / Mô tả / Tên giấy tờ → «Lưu» → chờ dòng «ten» hiện trong bảng
  async function lkAddRow(a, ten, log) {
    const h = must(lkHsqWin(), 'cửa sổ Hồ sơ quét');
    const loai = norm(a.loai);
    if (!loai) throw new Error(`Chưa có tên loại hồ sơ quét cho «${ten}» – điền trong Cài đặt rồi chạy lại`);
    const add = qa('#btnAddFileHoSoQuet', h).find(vis) || btnOne(h, /^them tap tin$/);
    lkNoDlg('«Thêm tập tin»');
    click(must(add, 'nút «Thêm tập tin» của cửa sổ Hồ sơ quét'));
    const r = await waitFor(() => {
      const al = takeAlert(); if (al) return { al };
      const j = openJc(); if (j) return { j };
      const w = lkTtWin(); return w ? { w } : null;
    }, 15000, 200, 'cửa sổ Thông tin hồ sơ quét sau khi bấm «Thêm tập tin»');
    if (r.al) throw new Error(`Bấm «Thêm tập tin», trang báo: ${r.al}`);
    if (r.j) { const i = jcInfo(r.j); const err = lkDlgErr(i, 'Bấm «Thêm tập tin»'); if (!/^CAPTCHA:/.test(err.message) && isErrorNotice(i)) await lkAck(r.j); throw err; }
    const w = r.w;
    await waitIdle(w, 'tải cửa sổ Thông tin hồ sơ quét');
    const sl = await waitFor(() => qa('select[name="loaiHoSoQuet"]', w).find((x) => vis(x) || (x.nextElementSibling && vis(x.nextElementSibling))),
      10000, 200, 'ô Loại hồ sơ quét của cửa sổ Thông tin hồ sơ quét');
    if (!findOpt(sl, loai)) await waitFor(() => findOpt(sl, loai), 8000, 200, '').catch(() => null);
    if (!findOpt(sl, loai)) {
      const have = [...sl.options].filter((o) => o.value && o.value !== '0').map((o) => norm(o.textContent)).filter(Boolean);
      throw new Error(`Trang không có loại hồ sơ quét "${loai}" (đang có: ${have.slice(0, 8).join('; ') || 'trống'}) – sửa tên loại trong Cài đặt cho khớp rồi chạy lại`);
    }
    if (!isOpt(sl, loai)) await sel2(sl, loai);
    await sleep(300);
    const moTa = norm(a.moTa) || ten;
    const iMoTa = must(qa('input[name="moTa"], textarea[name="moTa"]', w).find(vis) || q('[name="moTa"]', w), 'ô Mô tả của cửa sổ Thông tin hồ sơ quét');
    const iTen = must(qa('input[name="tenGiayTo"], textarea[name="tenGiayTo"]', w).find(vis) || q('[name="tenGiayTo"]', w), 'ô Tên giấy tờ của cửa sổ Thông tin hồ sơ quét');
    setVal(iMoTa, moTa);
    setVal(iTen, ten);
    await sleep(250);
    if (!isOpt(sl, loai) || norm(iMoTa.value) !== moTa || norm(iTen.value) !== ten) {
      throw new Error(`Không ghi được Loại «${loai}» / Mô tả / Tên giấy tờ «${ten}» vào cửa sổ Thông tin hồ sơ quét`);
    }
    const save = qa('#btnLuuHoSoQuet', w).find(vis) || btnOne(w, /^luu$/);
    lkNoDlg('«Lưu» (Thông tin hồ sơ quét)');
    const seen = new Set(toastEls());
    click(must(save, 'nút «Lưu» của cửa sổ Thông tin hồ sơ quét'));
    const what = `Lưu Thông tin hồ sơ quét «${ten}»`;
    const t0 = Date.now();
    for (;;) {
      await sleep(250);
      const al = takeAlert(); if (al) throw new Error(`${what}, trang báo: ${al}`);
      for (const x of newToasts(seen)) if (toastBad(x)) throw new Error(`${what}, trang báo "${x.text}"`);
      const j = openJc();
      if (j) {
        const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
        if (capDlg(i)) throw lkDlgErr(i, what);
        const one = jcSole(j);
        if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
        if (isErrorNotice(i) || ERR_W.test(f)) await lkAck(j);
        throw lkDlgErr(i, what);
      }
      if (capVis()) throw new Error(`CAPTCHA: trang hiện ô «Tôi không phải là người máy» khi lưu «${ten}» – bạn giải rồi bấm Tiếp tục`);
      if (!lkTtWin() && (lkRows() || []).some((x) => sameName(x.ten, ten))) break;
      if (Date.now() - t0 > 20000) {
        const tw = lkTtWin();
        const errs = tw ? qa('label.error, .field-validation-error', tw).filter(vis).map((x) => norm(x.textContent)).filter(Boolean) : [];
        throw new Error(`Hết thời gian chờ: 20 giây chưa thấy dòng «${ten}» trong Danh sách tập tin sau khi Lưu`
          + (errs.length ? ' – ô báo: ' + errs.slice(0, 5).join('; ') : '') + ' – chạy lại TB này');
      }
    }
    log.push(`Thêm dòng «${ten}» (${loai})`);
  }
  // tải tập tin của dòng lên: nút «Tải lên» của dòng (dòng không có ô chọn file riêng thì nút chung của cửa sổ),
  // trang không mở hộp chọn file của máy (pickFileVia) → chờ dòng có tập tin (lkUploaded) tới 60 giây
  async function lkUpload(r, a, ten, log) {
    if (!a.b64) throw new Error(`Không có nội dung tập tin cho «${ten}» – app chưa đọc được file`);
    const h = must(lkHsqWin(), 'cửa sổ Hồ sơ quét');
    const rowNow = () => {
      const rs = lkRows() || [];
      const byId = r.id ? rs.find((x) => x.id === r.id) : null;
      if (byId) return byId;
      const same = rs.filter((x) => sameName(x.ten, ten));
      return same.length === 1 ? same[0] : null;
    };
    // nút «Tải lên»: của dòng; dòng không có ô chọn file riêng thì nút chung của cửa sổ (không lấy nút của dòng khác)
    const upOf = (root, inRow) => qa('a, button, input[type="button"]', root)
      .find((b) => vis(b) && (inRow || !b.closest('tr')) && (/^btnUploadFile$/i.test(b.id || '') || /^tai len$/.test(btnTxt(b))));
    const trig = upOf(r.tr, true) || (r.input ? null : upOf(h, false)) || null;
    lkNoDlg(`«Tải lên» (${ten})`);
    const seen = new Set(toastEls());
    const how = await pickFileVia(trig, b64File(a), () => {
      const x = rowNow();
      return (x && x.input) || (r.id ? qa('input[type="file"]', h).find((i) => i.getAttribute('data-id') === r.id) : null) || r.input;
    });
    const what = `Tải lên «${ten}»`;
    const t0 = Date.now();
    for (;;) {
      await sleep(300);
      const al = takeAlert(); if (al) throw new Error(`${what}, trang báo: ${al}`);
      for (const x of newToasts(seen)) if (toastBad(x)) throw new Error(`${what}, trang báo "${x.text}"`);
      const j = openJc();
      if (j) {
        const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
        if (capDlg(i)) throw lkDlgErr(i, what);
        if (KY_SO.test(f)) { await lkAck(j); throw new Error(`Trang báo tập tin «${ten}» chưa được ký số – ký số tập tin rồi chạy lại`); }
        const one = jcSole(j);
        if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
        if (isErrorNotice(i) || ERR_W.test(f)) await lkAck(j);
        throw lkDlgErr(i, what);
      }
      if (capVis()) throw new Error(`CAPTCHA: trang hiện ô «Tôi không phải là người máy» khi tải «${ten}» lên – bạn giải rồi bấm Tiếp tục`);
      const x = rowNow();
      if (x && x.uploaded) break;
      if (!lkHsqWin()) throw new Error(`Cửa sổ Hồ sơ quét đã đóng khi đang tải «${ten}» lên – chạy lại TB này`);
      if (Date.now() - t0 > 60000) throw new Error(`Hết thời gian chờ: 60 giây chưa thấy «${ten}» tải lên xong – xem dòng đó trên trang rồi chạy lại`);
    }
    log.push(`Tải lên «${ten}»: ${a.fileName || 'tập tin'}${how === 'input' ? ' (gán thẳng vào ô chọn file của dòng)' : ''}`);
  }

  // =====================================================================
  const STEPS = {
    // ---------- Giai đoạn A: Tiếp nhận ----------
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
      const n = qa('#tblDanhSachQuyTrinh tbody tr').filter((r) => r.cells.length > 2).length;
      if (n !== 1) throw new Error('Bảng quy trình có ' + n + ' dòng (mong đợi 1)');
      const start = q('#tblDanhSachQuyTrinh input.chkIsStartFirst');
      if (start && !start.checked) click(start);
      await fill(q('input[name="soBienNhan"]'), a.soBN, { label: 'Số biên nhận' });
      setVal(q('#hoTenNguoiNopHoSo'), a.hoTen);
      if (a.giayChungMinh) { const g = q('input[name="giayChungMinh"]'); if (g) await fill(g, a.giayChungMinh, { label: 'Số giấy tờ người nộp' }); }
      if (a.diaChiNguoiNop) { const d = q('input[name="diachi"]'); if (d) setVal(d, a.diaChiNguoiNop); }
      await sleep(300);
      // trang kiểm tra số biên nhận ngay khi rời ô (ảnh 24/11: "Số biên nhận … đã được sử dụng cho hồ sơ khác") → chờ tối đa 3 giây
      { const t0 = Date.now(); while (Date.now() - t0 < 3000) { await throwIfDupDialog(); await sleep(250); } }
      if (q('input[name="soBienNhan"]').value !== a.soBN) throw new Error('Không ghi được Số biên nhận');
      if (norm(q('#hoTenNguoiNopHoSo').value) !== norm(a.hoTen)) throw new Error('Không ghi được Họ tên người nộp');
      return { henTra: (q('input[name="ngayhenTra"]') || {}).value };
    },

    // Việt Yên: Thông tin tài sản → "+ Thêm thửa đất" → popup Thêm thửa đất (Số thứ tự thửa, Số hiệu tờ bản đồ, Diện tích) → Lưu
    async A_addThua(a, log) {
      // DOM thật (đọc 24/11, Việt Yên): nút a#btnOpenFormAddThuaDat → #modalAddThuaDat > form#frmAddThuaDat
      //   input[name=soThua], [name=soTo], [name=dienTich] (inputmask .area), [name=diaChi] (sẵn) → button#btnAddThuaDat "Lưu"
      //   bảng #tbThuaDat (DataTables): STT | Số thửa | Số tờ | Diện tích | Địa chỉ | Xóa
      await throwIfDupDialog();
      const tbl = q('#tbThuaDat');
      const hasRow = () => !!tbl && qa('tbody tr', tbl).some((r) => r.cells.length > 3 && norm(r.cells[1].textContent) === String(+a.thua) && norm(r.cells[2].textContent) === String(+a.to));
      if (hasRow()) { log.push(`Thửa ${a.thua} tờ ${a.to} đã có trong Thông tin tài sản – bỏ qua`); return { skipped: true }; }
      click(must(q('#btnOpenFormAddThuaDat'), 'nút + Thêm thửa đất'));
      const f = await waitFor(() => { const x = q('#frmAddThuaDat'); return vis(x) ? x : null; }, 15000, 200, 'popup Thêm thửa đất');
      await sleep(500);
      await fill(must(q('input[name="soThua"]', f), 'ô Số thứ tự thửa'), a.thua, { label: 'Số thứ tự thửa' });
      await fill(must(q('input[name="soTo"]', f), 'ô Số hiệu tờ bản đồ'), a.to, { label: 'Số hiệu tờ bản đồ' });
      await fill(must(q('input[name="dienTich"]', f), 'ô Diện tích'), String(a.dienTich), { numeric: true, label: 'Diện tích' });
      // Địa chỉ: theo dữ liệu (Địa chỉ thửa đất trong Excel; trống thì Địa chỉ người SDĐ); không có thì giữ giá trị trang điền sẵn
      const dc = must(q('input[name="diaChi"]', f), 'ô Địa chỉ (Thêm thửa đất)');
      if (a.diaChi) { setVal(dc, a.diaChi); await sleep(200); if (norm(dc.value) !== norm(a.diaChi)) throw new Error('Không ghi được Địa chỉ của thửa'); }
      if (!norm(dc.value)) throw new Error('Ô Địa chỉ của thửa trống');
      await sleep(300);
      if (norm(q('input[name="soThua"]', f).value) !== String(a.thua) || norm(q('input[name="soTo"]', f).value) !== String(a.to)) throw new Error('Không ghi được Số thửa / Số tờ vào popup Thêm thửa đất');
      click(must(q('#btnAddThuaDat', f), 'nút Lưu (Thêm thửa đất)'));
      const t0 = Date.now();
      while (Date.now() - t0 < 20000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); log.push(`Hộp thoại: ${info.title} – ${info.text}`);
          if (/thửa/i.test(info.title + ' ' + info.text) && /đã tồn tại|trùng|đã có/i.test(info.title + ' ' + info.text) && !/số biên nhận/i.test(info.text)) {
            // "Thửa đất đã tồn tại" (1 nút ĐỒNG Ý) → Đồng ý → Hủy bỏ cửa sổ thửa → bỏ qua thửa này
            await jcClick(j, 'ok').catch(() => {});
            for (let k = 0; k < 3 && vis(f); k++) { const c = q('#btnCancelAddThuaDat', f) || q('.close, [data-dismiss="modal"]', q('#modalAddThuaDat')); if (!c) break; click(c); await sleep(600); const j2 = openJc(); if (j2) await jcClick(j2, 'ok').catch(() => {}); }
            if (vis(f)) throw new Error('Thửa đã tồn tại nhưng không đóng được cửa sổ Thêm thửa đất');
            log.push(`Thửa ${a.thua} tờ ${a.to}: ${info.title} – ${info.text} → bỏ qua thửa này`);
            return { dupParcel: true, notice: info };
          }
          if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Thêm thửa đất: ${info.title} – ${info.text}`); }
          await jcClick(j, 'ok');   // vd. "Cập nhật địa chỉ tài sản" → Đồng ý
          continue;
        }
        const bad = qa('label.error, .field-validation-error', f).filter(vis).map((x) => norm(x.textContent)).filter(Boolean);
        if (bad.length) throw new Error('Popup Thêm thửa đất báo: ' + bad.join('; '));
        if (!vis(f) && hasRow()) break;
        await sleep(250);
      }
      if (vis(f)) throw new Error('Popup Thêm thửa đất chưa đóng sau khi Lưu');
      await sleep(600);
      const j2 = openJc();
      if (j2) { const info = jcInfo(j2); log.push(`Hộp thoại: ${info.title} – ${info.text}`); if (DUP_RE.test(info.title + ' ' + info.text)) { await jcClick(j2, 'ok').catch(() => {}); throw new Error(`TRÙNG: ${info.title} – ${info.text}`); } await jcClick(j2, 'ok'); }
      if (!hasRow()) throw new Error(`Đã Lưu nhưng bảng Thông tin tài sản chưa có thửa ${a.thua} tờ ${a.to}`);
      const row = qa('#tbThuaDat tbody tr').find((r) => r.cells.length > 3 && norm(r.cells[1].textContent) === String(+a.thua));
      log.push(`Thêm thửa đất (tiếp nhận): thửa ${a.thua}, tờ ${a.to}, diện tích trên trang ${norm(row.cells[3].textContent)}, địa chỉ "${norm(row.cells[4].textContent)}"`);
      return { added: true };
    },

    // Tài khoản đang đăng nhập (chữ "abcct123" / "bgi.xxx" ở thanh trên cùng)
    async whoAmI() {
      const x = qa('a, span, b, strong, div, li').filter((e) => e.children.length === 0 && vis(e) && e.getBoundingClientRect().top < 90)
        .map((e) => norm(e.textContent)).find((t) => /^[a-z][\w.@-]{2,49}$/i.test(t) && /[\d._@]/.test(t));
      return { user: x || '' };
    },

    // Ô "Địa chỉ tài sản" (mục Thông tin tài sản) = địa chỉ theo dữ liệu
    async A_taiSanAddr(a, log) {
      const inp = inputByLabel(document, /^Địa chỉ tài sản$/i);
      if (!inp) { log.push('Không thấy ô Địa chỉ tài sản – bỏ qua'); return { skipped: true }; }
      if (norm(inp.value) !== norm(a.diaChi)) { setVal(inp, a.diaChi); await sleep(200); }
      if (norm(inp.value) !== norm(a.diaChi)) throw new Error('Không ghi được Địa chỉ tài sản');
      log.push('Địa chỉ tài sản: ' + a.diaChi);
      return {};
    },

    // Đối chiếu bảng thửa ở Tiếp nhận: không được có thửa lạ (của hồ sơ khác còn sót trên trang)
    async A_checkThua(a, log) {
      const rows = qa('#tbThuaDat tbody tr').filter((r) => r.cells.length > 3).map((r) => ({ thua: norm(r.cells[1].textContent), to: norm(r.cells[2].textContent) }));
      const mine = new Set(a.parcels.map((t) => `${+t.to}/${+t.thua}`));
      const foreign = rows.filter((r) => !mine.has(`${+r.to}/${+r.thua}`));
      if (foreign.length) throw new Error('Bảng thửa ở Tiếp nhận có thửa không thuộc hồ sơ này: ' + foreign.map((r) => `${r.thua}/${r.to}`).join(', ') + ' – mở màn hình Tiếp nhận mới');
      const dup = rows.filter((r, i) => rows.findIndex((x) => x.to === r.to && x.thua === r.thua) !== i);
      if (dup.length) throw new Error('Bảng thửa ở Tiếp nhận có thửa bị thêm 2 lần: ' + dup.map((r) => `${r.thua}/${r.to}`).join(', '));
      return { count: rows.length };
    },

    // chỉ để kiểm tra hộp "Số biên nhận … đã được sử dụng" (run() bắt và bấm Đồng ý trước khi chạy bước)
    async ping() { return true; },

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
      return info;
    },

    // Bắc Lũng (video «Nhập bước 1», tiện ích 1.22.3): Xử lý hồ sơ → chờ Quy trình xử lý – KHÔNG tích «Đã xử lý» của Tiếp nhận
    async A_openWorkflow(a, log) {
      const b = await waitFor(() => { const x = q('#btnXuLyHoSo'); return vis(x) ? x : null; }, 20000, 200, 'nút Xử lý hồ sơ');
      click(b);
      const m = await waitFor(() => { const x = q(QT); return vis(x) && q('input[type="checkbox"][data-actioncode]', x) ? x : null; }, 30000, 200, 'popup Quy trình xử lý');
      await waitIdle(m, 'tải Quy trình xử lý');
      await sleep(DELAY);
      const codes = qa('input[type="checkbox"][data-actioncode]', m).map((x) => x.getAttribute('data-actioncode'));
      if (!codes.includes('TiepNhan')) throw new Error('Quy trình xử lý không có tác vụ Tiếp nhận hồ sơ (đang có: ' + (codes.join(', ') || 'trống') + ')');
      log.push('Mở Quy trình xử lý (không tích «Đã xử lý» – như video)');
      return { codes };
    },

    // ---------- Chuyển tiếp ----------
    async W_chuyenTiep(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      // "Chuyển tiếp" và "Chuyển lại" cùng class → chọn theo chữ
      const btnCT = qa('button.btnWorkflowCommand', m).find((b) => /^Chuyển tiếp$/i.test(norm(b.textContent)));
      click(must(btnCT, 'nút Chuyển tiếp'));
      const um = await waitFor(() => topModal('modalSelectUser-') || openJc(), 20000, 200, 'popup Chọn người xử lý');
      if (um.classList && um.classList.contains('jconfirm')) { const i = jcInfo(um); throw new Error(`Chuyển tiếp bị chặn: ${i.title} – ${i.text}`); }
      await sleep(DELAY);
      { // danh sách trống ("Không có dữ liệu") quá 1,5 giây → bấm "Tải lại danh sách tài khoản" (tối đa 3 lần), như tiện ích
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
          if (Date.now() - t0 > 20000) throw new Error('Hết thời gian chờ: danh sách cán bộ');
          await sleep(200);
        }
      }
      const act = q('#cbbActivity', um);
      const actText = norm(act && act.selectedOptions[0] && act.selectedOptions[0].text);
      if (a.expectActivity && !actText.includes(a.expectActivity)) throw new Error(`Bước tiếp theo là "${actText}", không phải "${a.expectActivity}"`);
      { const st = fold(actText); if (!/\(tiep theo\)/.test(st) || /tra ve|\(truoc\)/.test(st)) throw new Error(`Ô bước nhận đang là "${actText || 'trống'}", không phải bước "(Tiếp theo)" – tool không chuyển`); }
      // danh sách phải đứng yên (không còn tải / thay đổi) rồi mới chọn
      const sig = () => qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).map((r) => norm(r.textContent)).join('|');
      { let prev = ''; const t0 = Date.now(); for (;;) { const x = sig(); if (x && x === prev) break; prev = x; if (Date.now() - t0 > 15000) break; await sleep(700); } }
      const acc = (x) => norm(x).toLowerCase();
      let hits = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => [...r.cells].some((c) => acc(c.textContent) === acc(a.username)));
      let who = a.username;
      if (hits.length === 0 && a.expectActivity === 'Trả kết quả') {
        // như tiện ích: không có tài khoản đã đặt mà bảng chỉ có đúng 1 tài khoản → chọn dòng đó
        const data = qa('#frmChuyenTiepHoSo_tbUsers tbody tr', um).filter((r) => r.cells.length > 2);
        if (data.length === 1) {
          hits = data;
          who = norm([...data[0].cells].map((c) => norm(c.textContent)).filter(Boolean).slice(0, 3).join(' ')).slice(0, 80) || '1 dòng';
          log.push(`Không có tài khoản ${a.username} – bảng chỉ có 1 tài khoản (${who}), chọn dòng đó (như tiện ích)`);
        }
      }
      if (hits.length !== 1) throw new Error(hits.length ? `Thấy ${hits.length} dòng tài khoản ${a.username}` : `Không có tài khoản ${a.username} trong danh sách người nhận (${actText})`);
      const row = hits[0];
      if (!vis(row)) throw new Error(`Dòng tài khoản ${a.username} đang bị ẩn (ô tìm kiếm đang lọc?)`);
      // không gõ vào ô tìm kiếm (Enter có thể làm trang chạy lệnh) – chỉ bấm đúng dòng
      if (!row.classList.contains('selectUser')) { click(row.cells[1] || row); await waitFor(() => row.classList.contains('selectUser'), 5000, 100, 'chọn ' + a.username); }
      await sleep(800);
      const sel = qa('#frmChuyenTiepHoSo_tbUsers tbody tr.selectUser', um);
      if (sel.length !== 1 || sel[0] !== row) throw new Error(`Đang có ${sel.length} dòng được chọn${sel.length ? ' (' + sel.map((r) => norm(r.textContent).slice(0, 40)).join('; ') + ')' : ''} – chỉ được chọn đúng ${a.username}, không Thực thi`);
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

    // ---------- Danh sách hồ sơ ----------
    async L_search(a, log) {
      const inp = await waitFor(() => q('#txtTraCuuHoSoTiepNhan'), 25000, 200, 'ô Số biên nhận');
      await sleep(500);
      setVal(inp, a.soBN, { blur: false });
      click(must(q('#btnTraCuuHoSoTiepNhan'), 'nút tìm'));
      await sleep(1200);
      // "1 lần tìm chắc chắn": bảng không còn đang tải, ô tìm vẫn đúng số đó, mới kết luận có / không
      const busy = () => qa('.dataTables_processing').some(vis);
      const r = await waitFor(() => {
        if (busy() || norm(inp.value) !== norm(a.soBN)) return null;
        const rows = qa('#tblTraCuuHoSoTiepNhan tbody tr');
        const hit = rows.find((x) => hasSoBN(x.textContent, a.soBN));
        if (hit) return { row: hit };
        if (rows.length === 1 && /Không tìm thấy|Không có dữ liệu/i.test(rows[0].textContent)) return { none: true };
        return null;
      }, 25000, 300, 'kết quả tìm kiếm');
      if (r.none) { await sleep(1200); if (!busy() && qa('#tblTraCuuHoSoTiepNhan tbody tr').some((x) => hasSoBN(x.textContent, a.soBN))) return await this.L_search(a, log); }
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
      await waitFor(() => vis(q(QT)) && qa(`${QT} input[type="checkbox"][data-actioncode]`).length, 20000, 200, 'popup Quy trình xử lý');
      await sleep(DELAY);
      if (a.waitCode && !q(`${QT} [data-actioncode="${a.waitCode}"]`)) throw new Error('Hồ sơ không có tác vụ ' + a.waitCode + ' (đang ở bước khác?)');
      return { tasks: qa(`${QT} tbody tr`).map((r) => norm(r.cells[1] && r.cells[1].textContent)) };
    },

    // ---------- Lãnh đạo: liệt kê hồ sơ theo tiền tố số biên nhận (đi qua mọi trang như bấm ›) ----------
    async LD_list(a, log) {
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 25000, 200, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 15000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      // Chờ bảng nhận xong dữ liệu lần đầu từ máy chủ (ngay sau khi tải trang bảng còn rỗng)
      await waitFor(() => api.settings()[0].json !== undefined, 30000, 200, 'bảng hồ sơ tải dữ liệu');
      await waitIdle(document, 'bảng hồ sơ tải dữ liệu');
      await sleep(DELAY);
      const drawn = async (fn, label) => {
        const d0 = api.settings()[0].iDraw;
        fn();
        try { await waitFor(() => api.settings()[0].iDraw > d0, 20000, 200, label); } catch (e) { log.push('Không thấy bảng tải lại: ' + label); }
        await waitIdle(document, label);
      };
      const inp = q('#txtTraCuuHoSoTiepNhan');
      if (inp && inp.value) await drawn(() => { setVal(inp, '', { blur: false }); click(must(q('#btnTraCuuHoSoTiepNhan'), 'nút tìm')); }, 'bỏ lọc số biên nhận');
      await sleep(500);
      if (api.page.info().page !== 0) await drawn(() => api.page('first').draw('page'), 'về trang đầu');
      const all = [];
      for (let guard = 0; guard < 50; guard++) {
        api.rows({ page: 'current' }).data().toArray().forEach((d) => {
          const x = norm(d && d.soBienNhan);
          if (!x || all.some((y) => y.soBN === x)) return;
          all.push({ soBN: x, state: norm(d.StateName || (d.state && d.state.State) || ''), stateTitle: norm(d.state && d.state.Title) });
        });
        const info = api.page.info();
        if (info.page >= info.pages - 1) break;
        await drawn(() => api.page('next').draw('page'), 'trang ' + (info.page + 2));
      }
      const info = api.page.info();
      if (!all.length && info.recordsDisplay > 0) throw new Error(`Bảng báo ${info.recordsDisplay} hồ sơ nhưng chưa đọc được dòng nào – bấm Quét lại`);
      const titleRe = a.titleRe ? new RegExp(a.titleRe, 'i') : null;
      const stepOk = (x) => {
        if (!a.state && !a.states && !titleRe) return true;
        if (a.state && x.state === a.state) return true;
        if (a.states && a.states.includes(x.state)) return true;
        return !!(titleRe && titleRe.test(x.stateTitle || ''));
      };
      const mine = all.filter((x) => x.soBN.startsWith(a.prefix));
      const list = mine.filter(stepOk).map((x) => x.soBN);
      log.push(`Danh sách: ${info.recordsDisplay} hồ sơ, ${list.length} hồ sơ khớp "${a.prefix}"${a.states ? ' và bước ' + a.states.join('/') : ''}${titleRe ? ' hoặc tên bước ~ ' + a.titleRe : ''}`);
      if (mine.length && !list.length) {
        const seen = [...new Set(mine.map((x) => `${x.state || '?'} = "${x.stateTitle || '?'}"`))].slice(0, 8);
        log.push('Các bước đang có của hồ sơ khớp tiền tố (mã = tên): ' + seen.join('; '));
      }
      return { total: info.recordsDisplay, list, others: all.length - list.length };
    },

    // ---------- Chỉ đọc: mọi dòng của bảng hồ sơ (số biên nhận, bước, chữ trên dòng, dữ liệu dòng) – không bấm gì ----------
    async L_rows(a, log) {
      const t = await waitFor(() => q('#tblTraCuuHoSoTiepNhan'), 25000, 200, 'bảng hồ sơ');
      const $ = J();
      await waitFor(() => $ && $.fn.dataTable && $.fn.dataTable.isDataTable(t), 15000, 200, 'bảng DataTables');
      const api = $(t).DataTable();
      await waitFor(() => api.settings()[0].json !== undefined, 30000, 200, 'bảng hồ sơ tải dữ liệu');
      await waitIdle(document, 'bảng hồ sơ tải dữ liệu');
      const drawn = async (fn, label) => {
        const d0 = api.settings()[0].iDraw;
        fn();
        try { await waitFor(() => api.settings()[0].iDraw > d0, 20000, 200, label); } catch (e) { log.push('Không thấy bảng tải lại: ' + label); }
        await waitIdle(document, label);
      };
      const inp = q('#txtTraCuuHoSoTiepNhan');
      if (inp && inp.value) log.push('Ô tìm đang lọc "' + inp.value + '" – chỉ đọc các dòng đang hiện');
      if (api.page.len() < 100) { try { await drawn(() => api.page.len(100).draw(), 'hiện 100 dòng/trang'); } catch (e) { log.push('Không đổi được số dòng/trang'); } }
      if (api.page.info().page !== 0) await drawn(() => api.page('first').draw('page'), 'về trang đầu');
      const flat = flatData;
      const rows = [];
      const max = Math.max(1, Math.min(Number(a.maxPages) || 60, 200));
      for (let guard = 0; guard < max; guard++) {
        const nodes = api.rows({ page: 'current' }).nodes().toArray();
        api.rows({ page: 'current' }).data().toArray().forEach((d, i) => {
          const soBN = norm(d && d.soBienNhan);
          if (soBN && rows.some((y) => y.soBN === soBN)) return;
          rows.push({ soBN, state: norm((d && (d.StateName || (d.state && d.state.State))) || ''), stateTitle: norm(d && d.state && d.state.Title),
                      text: norm(nodes[i] && nodes[i].textContent).slice(0, 600), data: flat(d) });
        });
        const info = api.page.info();
        if (info.page >= info.pages - 1) break;
        if (guard === max - 1) { log.push(`Dừng ở trang ${info.page + 1}/${info.pages} (giới hạn ${max} trang)`); break; }
        await drawn(() => api.page('next').draw('page'), 'trang ' + (info.page + 2));
      }
      const info = api.page.info();
      log.push(`Đọc ${rows.length}/${info.recordsDisplay} hồ sơ trong danh sách`);
      return { total: info.recordsDisplay, rows };
    },

    async B_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      if (a.tickFirst) await ensureTicks([a.code], log);   // Giấy tờ đính kèm: tích «Đã xử lý» trước khi mở (video «Bước 4»)
      click(must(q(`a.btnXuLyTacVu[data-actioncode="${a.code}"]`, m), 'Xử lý tác vụ ' + a.code));
      const R = '#mdlRemoteForm';
      if (a.code === 'NhapDangKy') {
        await waitFor(() => vis(q(R)) && vis(q('#btnThemTaiSan')) && q(`${R} input[name="maDon"]`), 30000, 300, 'popup Nhập đơn đăng ký');
        // Mã đơn được hệ thống điền chậm (có khi vài chục giây) → chờ tới khi có giá trị
        const maDonEl = () => q(`${R} input[name="maDon"]`);
        try { await waitFor(() => maDonEl() && norm(maDonEl().value), 60000, 400, 'Mã đơn được điền'); }
        catch (e) { throw new Error('Sau 60 giây ô Mã đơn vẫn trống – hệ thống chưa tạo đơn đăng ký cho hồ sơ này'); }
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

    // ---------- Nhập đơn đăng ký ----------
    // «Số thứ tự hồ sơ thủ tục đăng ký» (tiện ích 1.22.3 bl-buoc2 stt(), video «Nhập bước 2»): ô trống → bấm nút «…» MỘT lần →
    // hộp «Bạn muốn lấy số thứ tự hồ sơ thủ tục đăng ký mới?» → Đồng ý → ô có số. Mỗi lần bấm VBDLIS cấp một số mới nên
    // không bao giờ bấm lại (bấm rồi mà ô vẫn trống → lỗi, engine khoá M-SOTHUTU). a.read = chỉ đọc ô (precheck, chưa bấm gì).
    async B_soThuTu(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const STT_RE = /so thu tu ho so/;
      const box = () => {
        const lb = qa('label', m).filter(vis).find((l) => STT_RE.test(fold(l.textContent)));
        if (lb) {
          if (lb.htmlFor) { const x = document.getElementById(lb.htmlFor); if (x) return x; }
          const grp = lb.closest('.form-group, .col, [class*="col-"]') || lb.parentElement;
          const x = q('input:not([type=hidden]):not([type=checkbox]), textarea', grp);
          if (x) return x;
        }
        return q('input[name="soThuTuHoSo"]', m) ||
          qa('input:not([type=hidden]):not([type=checkbox])', m).find((x) => /sothutu/i.test((x.name || '') + ' ' + (x.id || ''))) || null;
      };
      const val = () => { const x = box(); return x ? norm(x.value) : ''; };
      const has = () => /\d/.test(val());
      const findBtn = () => {
        const inp = box(); if (!inp) return null;
        let b = q('#btnLaySoThuTu', m);
        for (let c = inp.parentElement, i = 0; c && i < 4 && !(b && vis(b)); c = c.parentElement, i++) {
          b = qa('button, a, span.input-group-addon, span.input-group-btn > *, i', c).filter(vis).find((x) =>
            x !== inp && (/^(…|\.\.\.)$/.test(norm(x.textContent)) || x.matches('.fa-ellipsis-h, .fa-ellipsis') ||
              !!q('.fa-ellipsis-h, .fa-ellipsis', x))) || null;
        }
        if (!(b && vis(b))) return null;
        return b.tagName === 'I' ? (b.closest('button, a') || b) : b;
      };
      if (a.read) return { found: !!box(), value: val(), btn: !!findBtn() };
      must(box(), 'ô «Số thứ tự hồ sơ thủ tục đăng ký»');
      // hộp hỏi lấy số / thông báo: Đồng ý; hộp lỗi / hộp hỏi khác → dừng (không đoán)
      const answer = async () => {
        const al = takeAlert();
        if (al) throw new Error('Trang báo lỗi khi lấy Số thứ tự hồ sơ: ' + al);
        const j = openJc(); if (!j) return false;
        const i = jcInfo(j);
        if (/lay so thu tu/.test(fold(i.title + ' ' + i.text))) {
          if (!(await jcYes(j, /^(dong y|co|ok)$/))) throw new Error('Không thấy nút «Đồng ý» trong hộp lấy số thứ tự hồ sơ');
          log.push('Hộp «lấy số thứ tự hồ sơ … mới?» → Đồng ý');
          return true;
        }
        if (isErrorNotice(i)) throw new Error(`Lấy Số thứ tự hồ sơ: ${i.title} – ${i.text}`);
        const sole = jcSole(j);
        if (sole) { click(sole); await sleep(DELAY); log.push(`Thông báo: ${i.title} – ${i.text}`); return true; }
        throw new Error(`Hộp thoại không mong đợi khi lấy Số thứ tự hồ sơ: ${i.title} – ${i.text}`);
      };
      const waitNum = async (ms) => {
        let t0 = Date.now();
        while (Date.now() - t0 < ms) {
          await sleep(400);
          if (await answer()) { t0 = Date.now(); continue; }
          if (has()) return true;
        }
        return has();
      };
      // hộp hỏi đang mở (bấm «…» tay từ trước) → trả lời rồi mới đọc ô
      if (openJc()) await waitNum(8000);
      if (!has()) { await sleep(600); }
      if (has()) { log.push('Số thứ tự hồ sơ đã có: ' + val()); return { value: val(), taken: false }; }
      click(must(findBtn(), 'nút «…» cạnh ô Số thứ tự hồ sơ'));
      log.push('Bấm «…» lấy Số thứ tự hồ sơ (một lần)');
      if (!(await waitNum(20000))) throw new Error('Đã bấm «…» lấy Số thứ tự hồ sơ mà ô vẫn trống sau 20 giây – không bấm lại (mỗi lần bấm VBDLIS cấp một số mới), xem trang');
      await waitIdle(m, 'điền Số thứ tự hồ sơ');
      log.push('Số thứ tự hồ sơ: ' + val());
      return { value: val(), taken: true };
    },

    async B_donInfo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, a.dieuKienCapGiay)) { await sel2(dk, a.dieuKienCapGiay); log.push('Điều kiện cấp giấy = ' + a.dieuKienCapGiay); }
      const cb = must(q('#chkdangKyLanDau'), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); }
      return { chu: norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), thua: taiSanNodes() };
    },

    async B_addHGD(a, log) {
      const tree = panelTree('#btnThemChuSuDung');
      if (tree && hasPerson(norm(tree.textContent), a)) { log.push('Chủ sử dụng đã có – bỏ qua'); return { skipped: true }; }
      const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
      click(btn);
      const item = await waitFor(() => { const x = btn.parentElement.querySelector(`.dropdown-menu a[data-value="${a.loaiChu}"]`); return vis(x) ? x : null; }, 5000, 100, 'menu Hộ gia đình');
      click(item);
      const hm = await waitFor(() => topModal('mdlChiTietChuSuDung-'), 20000, 200, 'popup Hộ gia đình');
      await sleep(700);
      await sel2Search(q('select[name="toDanPhoId"]', hm), a.thon, log);

      // nút + của mục Chủ hộ
      let plus = null;
      const label = qa('*', hm).find((e) => [...e.childNodes].filter((n) => n.nodeType === 3).map((n) => n.textContent).join('').trim() === 'Chủ hộ');
      for (let c = label, i = 0; c && i < 4 && !plus; c = c.parentElement, i++) {
        plus = qa('.btn-green, .btn-success', c).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      }
      if (!plus) plus = qa('.btn-green, .btn-success', hm).find((x) => vis(x) && !/^btnSave/.test(x.id || ''));
      click(must(plus, 'nút + Chủ hộ'));

      const cm = await waitFor(() => topModal('mdlCaNhanChiTiet-'), 20000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'chủ hộ');
      const notices = [];
      await saveCaNhan(cm, notices, log);
      await waitFor(() => vis(hm) && hasPerson(norm(hm.textContent), a), 20000, 200, 'chủ hộ hiện trong Hộ gia đình');
      const chuLine = (norm(hm.textContent).match(/Cá nhân[^:]*:\s*(Ông|Bà)?/) || [])[1] || '';
      if (chuLine && (chuLine === 'Ông') !== a.gioiTinhNam) log.push(`CẢNH BÁO: danh xưng "${chuLine}" không khớp giới tính`);

      await actAndSettle(must(q('[id^="btnSaveHoGiaDinh-"]', hm), 'nút Lưu Hộ gia đình'), () => !vis(hm), 'Lưu Hộ gia đình', notices, { timeout: 25000 });
      await waitFor(() => { const t = panelTree('#btnThemChuSuDung'); return t && hasPerson(norm(t.textContent), a); }, 20000, 200, 'cây Chủ sử dụng');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      return { added: true };
    },

    // ---------- Chung quyền: người đồng sử dụng thứ 2, 3… = mỗi người một lần "Thêm → Cá nhân" trong đơn ----------
    // Bước 1: mở cửa sổ Cá nhân và điền (chưa Lưu). Đã có CCCD trong cây Chủ sử dụng → bỏ qua (chạy lại không thêm trùng)
    async B_addCoOwner(a, log) {
      const treeText = () => norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      if (hasPerson(treeText(), a)) { log.push(`${a.hoTen} (${idOf(a)}) đã có trong đơn – bỏ qua`); return { skipped: true }; }
      const open = caNhanModal();
      if (open) throw new Error('Đang mở một cửa sổ Thông tin cá nhân khác – Lưu hoặc Đóng cửa sổ đó rồi chạy tiếp');
      const btn = must(q('#btnThemChuSuDung'), 'nút Thêm chủ sử dụng');
      click(btn);
      // mục "Cá nhân" trong danh sách thả xuống: so theo chữ, phải duy nhất (không đoán data-value)
      const item = await waitFor(() => {
        const box = btn.closest('.dropdown, .btn-group') || btn.parentElement;
        const list = box && box.querySelector('.dropdown-menu, [role="menu"]');
        if (!list) return null;
        const items = qa('a, button, li', list).filter((x) => norm(x.textContent).toLowerCase() === 'cá nhân');
        const deep = items.filter((x) => !items.some((o) => o !== x && x.contains(o)));
        return deep.length === 1 && vis(deep[0]) ? deep[0] : null;
      }, 5000, 100, 'mục "Cá nhân" trong nút Thêm chủ sử dụng');
      if (item.tagName === 'A' && item.getAttribute('href') && !/^#|^javascript/i.test(item.getAttribute('href')))
        item.addEventListener('click', (e) => e.preventDefault(), { capture: true, once: true });
      click(item);
      const cm = await waitFor(() => caNhanModal(), 30000, 200, 'popup Thông tin cá nhân');
      await fillCaNhan(cm, a, log, 'người đồng sử dụng');
      return { filled: true };
    },
    // Bước 2: Lưu cửa sổ Cá nhân đang mở (người dùng có thể đã tự Lưu trong lúc tạm dừng) → chờ CCCD hiện trong cây
    async B_saveCoOwner(a, log) {
      const treeHas = () => hasPerson(norm((panelTree('#btnThemChuSuDung') || {}).textContent || ''), a);
      const cm = caNhanModal();
      const notices = [];
      if (cm) {
        const mine = a.cccd ? norm(q('input[name="soGiayTo"]', cm).value) === a.cccd
          : norm((q('input[name="hoTen"]', cm) || {}).value || '').toLowerCase() === norm(a.hoTen).toLowerCase();
        if (!mine) throw new Error(`Cửa sổ Cá nhân đang mở không phải của ${a.hoTen} (${a.cccd ? 'CCCD' : 'họ tên'} khác) – kiểm tra tay`);
        await saveCaNhan(cm, notices, log);
      } else if (!treeHas()) throw new Error(`Cửa sổ Cá nhân của ${a.hoTen} đã đóng mà đơn chưa có ${a.hoTen} (${idOf(a)}) (bấm Đóng?) – chạy lại bước Nhập đơn để thêm lại`);
      await waitFor(treeHas, 20000, 200, `${a.hoTen} (${idOf(a)}) hiện trong cây Chủ sử dụng`);
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      return { added: true };
    },
    // Đối chiếu cây Chủ sử dụng: đủ mọi CCCD của hồ sơ, không CCCD nào bị thêm 2 lần
    async B_checkChu(a) {
      const t = norm((panelTree('#btnThemChuSuDung') || {}).textContent || '');
      const problems = [];
      const nameWarn = [];
      const fold = (x) => norm(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
      const nodes = qa('li.jstree-node', panelTree('#btnThemChuSuDung') || document.createElement('div')).map((l) => norm((l.querySelector(':scope > a') || l).textContent));
      for (const p of a.people) {
        const n = personCount(t, p);
        if (!n) problems.push(`thiếu ${p.hoTen} (${idOf(p)})`);
        else if (n > 1) problems.push(`${p.hoTen} (${idOf(p)}) có ${n} lần`);
        else {
          // "Giấy tờ tùy thân đã tồn tại" → Đồng ý có thể lấy lại thông tin người cũ trên hệ thống: đối chiếu tên
          const node = nodes.find((x) => personCount(x, p) > 0);
          if (node && p.cccd && !fold(node).includes(fold(p.hoTen))) nameWarn.push(`CCCD ${p.cccd}: trong đơn là "${node.slice(0, 90)}", Excel ghi ${p.hoTen}`);
          // Phiếu đối chiếu: nút "Bà: Tên - Năm sinh:1957 - … - Số CCCD:…" – năm sinh trống / khác, giới tính chưa chọn (Ông/Bà) / khác
          if (node) {
            const ns = (node.match(/Năm sinh\s*:\s*(\d{0,4})/i) || [])[1];
            if (ns !== undefined && p.namSinh) { if (!ns) problems.push(`${p.hoTen}: Năm sinh trong đơn đang trống`); else if (ns !== String(p.namSinh)) problems.push(`${p.hoTen}: Năm sinh trong đơn ${ns}, Excel ${p.namSinh}`); }
            const g = (node.match(/^(Ông\/Bà|Ông|Bà)\s*:/) || [])[1];
            if (g === 'Ông/Bà') problems.push(`${p.hoTen}: giới tính trong đơn chưa chọn (Ông/Bà)`);
            else if (g && p.gioiTinhNam != null && (g === 'Ông') !== !!p.gioiTinhNam) problems.push(`${p.hoTen}: trong đơn là "${g}", Excel ghi ${p.gioiTinhNam ? 'Nam' : 'Nữ'}`);
          }
        }
      }
      return { ok: !problems.length, problems, nameWarn };
    },

    async B_addParcel(a, log) {
      if (taiSanNodes().some((n) => nodeHas(n, a.thua, a.to))) { log.push(`Thửa ${parcelKey(a.thua, a.to)} đã có – bỏ qua`); return { skipped: true }; }
      const btn = must(q('#btnThemTaiSan'), 'nút Thêm tài sản');
      click(btn);
      const item = await waitFor(() => { const x = btn.parentElement.querySelector('.dropdown-menu a[data-value="6"]'); return vis(x) ? x : null; }, 5000, 100, 'menu Thửa đất');
      click(item);
      const pm = await waitFor(() => topModal('mdlChiTietTaiSan-'), 20000, 200, 'popup Thông tin thửa đất');
      await sleep(700);
      const dt = String(a.dienTich);
      const dts = () => qa('input[name="dienTich"]', pm);
      await fill(q('input[name="soThuTuThua"]', pm), a.thua, { label: 'Số thửa' });
      await fill(q('input[name="soHieuToBanDo"]', pm), a.to, { label: 'Số tờ' });
      // Trang thật: hộp "THÔNG BÁO – Thửa đất đã tồn tại" (1 nút ĐỒNG Ý) có thể hiện ngay lúc điền Số thửa/Số tờ
      await sleep(600);
      { const j0 = openJc(); if (j0 && /đã tồn tại|trùng|đã được sử dụng/i.test(jcInfo(j0).title + ' ' + jcInfo(j0).text)) return await parcelDup({ j: j0 }); }
      await fill(dts()[0], dt, { numeric: true, label: 'Diện tích thửa' });
      // Diện tích pháp lý ĐỂ TRỐNG (tiện ích 1.22.3 clearPL, video «Nhập bước 2») – trang có thể tự chép diện tích sang → xoá
      const plEl = () => q('input[name="dienTichPhapLy"]', pm);
      const clearPL = async () => { const x = plEl(); if (x && norm(x.value)) { setVal(x, ''); await sleep(200); } };
      await clearPL();

      const md = must(q('select[name="loaiMucDichSuDungId"]', pm), 'MĐSD cấp giấy');
      let code = resolveMdsd(md, a.loaiDat);
      if (code && a.mdsdMap && a.mdsdMap[code]) { const to2 = resolveMdsd(md, a.mdsdMap[code]); if (!to2) throw new Error(`Ô MĐSD không có mã ${a.mdsdMap[code]}`); log.push(`MĐSD ${code} → ${to2} (theo cấu hình phường/xã)`); code = to2; }
      if (!code) throw new Error(`Không xác định được mã MĐSD cho "${a.loaiDat}"`);
      let rule = null;
      if (a.nhomDat.nongNghiep.includes(code)) rule = a.quyTac.nongNghiep;
      else if (a.nhomDat.datO.includes(code)) rule = a.quyTac.datO;
      if (!rule) throw new Error(`Mã ${code} không thuộc nhóm nông nghiệp/đất ở đã cấu hình`);
      await sel2(md, code);
      await sleep(400);
      if (dts()[1]) await fill(dts()[1], dt, { numeric: true, label: 'Diện tích MĐSD' });
      setVal(must(q('input[name="thoiHanSuDung"]', pm), 'Thời hạn SD'), rule.thoiHan);
      await sel2(must(q('select[name="loaiNguonGocSuDungDatId"]', pm), 'Nguồn gốc đất'), rule.nguonGoc);
      await sleep(400);
      if (dts()[2]) await fill(dts()[2], dt, { numeric: true, label: 'Diện tích nguồn gốc' });
      await sel2Search(q('select[name="toDanPhoId"]', pm), a.thon, log);
      await sleep(300);
      await clearPL();                  // xoá lại trước khi Lưu (như checkThua của tiện ích)
      // kiểm tra lại toàn bộ
      const errs = [];
      if (plEl() && norm(plEl().value)) errs.push(`Diện tích PL "${plEl().value}" (phải để trống)`);
      const vThua = q('input[name="soThuTuThua"]', pm).value, vTo = q('input[name="soHieuToBanDo"]', pm).value;
      if (!sameVal(q('input[name="soThuTuThua"]', pm), a.thua, false)) errs.push(`Số thửa "${vThua}" ≠ ${a.thua}`);
      if (!sameVal(q('input[name="soHieuToBanDo"]', pm), a.to, false)) errs.push(`Số tờ "${vTo}" ≠ ${a.to}`);
      dts().forEach((x, i) => { if (!sameVal(x, dt, true)) errs.push(`Diện tích #${i + 1} "${x.value}" ≠ ${dt}`); });
      if (md.value !== code) errs.push('MĐSD');
      if (!isOpt(q('select[name="loaiNguonGocSuDungDatId"]', pm), rule.nguonGoc)) errs.push('Nguồn gốc');
      if (norm(q('input[name="thoiHanSuDung"]', pm).value) !== rule.thoiHan) errs.push('Thời hạn');
      if (errs.length) throw new Error('Popup thửa sai giá trị: ' + errs.join(', '));

      const save = must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu thửa');
      click(save);
      const r = await waitFor(() => {
        const j = openJc(); if (j) return { j };
        const other = qa('.modal').filter(vis).find((x) => x !== pm && x.id !== 'mdlRemoteForm' && x.id !== 'modalQuyTrinhXuLy');
        if (other) return { other };
        if (!vis(pm)) return { closed: true };
        return null;
      }, 25000, 200, 'lưu thửa');
      if (r.closed) {
        await waitFor(() => taiSanNodes().some((n) => nodeHas(n, a.thua, a.to)), 15000, 200, 'thửa hiện trong cây');
        log.push(`Đã thêm thửa ${parcelKey(a.thua, a.to)} – ${dt} m² – ${code} – NG ${rule.nguonGoc} – ${rule.thoiHan}`);
        return { added: true, code };
      }
      return await parcelDup(r);
      async function parcelDup(r) {
      const info = r.j ? jcInfo(r.j) : { title: 'Popup', text: norm(r.other.textContent).slice(0, 300) };
      log.push(`Hệ thống báo ở thửa ${parcelKey(a.thua, a.to)}: ${info.title} – ${info.text}`);
      // đóng thông báo + cửa sổ thửa để quay về Nhập đơn đăng ký (thửa này bỏ qua)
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
        } catch (e) { log.push('Không tự đóng được cửa sổ thửa: ' + e.message); }
        log.push(dismissed ? `Đã đóng cửa sổ thửa ${parcelKey(a.thua, a.to)} – bỏ qua thửa này` : 'Cửa sổ thửa vẫn mở – cần xử lý tay');
      }
      return { duplicate: true, notice: info, dismissed };
      }
    },

    async B_treeState() {
      return { nodes: taiSanNodes(), parsed: taiSanNodes().map(parseNode) };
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
      // kiểm lại Mã đơn = Số biên nhận ngay trước Lưu (tiện ích 1.22.3 checkMa) – khác thì không lưu gì
      if (a.soBN) {
        const md = q('#mdlRemoteForm input[name="maDon"]');
        const v = md ? norm(md.value) : '';
        if (norm(v) !== norm(a.soBN)) throw new Error(`Mã đơn "${v}" khác số biên nhận "${a.soBN}" – không Lưu đơn`);
      }
      if (a.checkOnly) return { maDon: a.soBN };
      const notices = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKy'), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices, { timeout: 30000, quietMs: 5000 });
      log.push('Lưu thông tin đăng ký xong' + (notices.length ? ' – ' + notices.map((n) => n.title + ': ' + n.text).join(' | ') : ' (không có thông báo)'));
      const n2 = [];
      await actAndSettle(must(q('#btnLuuDangKyThongTinDangKyx'), 'nút Hoàn tất'), () => !vis(m) && vis(q(QT)), 'Hoàn tất', n2, { timeout: 40000 });
      log.push('Hoàn tất' + (n2.length ? ' – ' + n2.map((n) => n.title + ': ' + n.text).join(' | ') : ''));
      await sleep(600);
      const ticks = await ensureTicks(['NhapDangKy'], log);
      return { notices: notices.concat(n2), ticks };
    },

    // Bước 5 tác vụ – mở lại Nhập đơn đăng ký (như tiện ích 1.22.3): Điều kiện cấp giấy + Đăng ký lần đầu, Mã đơn = số biên nhận,
    // chọn thửa đầu của hồ sơ trên cây → Sửa → Lưu (không đổi gì) → Lưu thông tin đăng ký (chờ "… đơn đăng ký thành công") → Đóng.
    // KHÔNG bấm Hoàn tất.
    async C_donTask(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Nhập đơn');
      const notices = [];
      // 1. Điều kiện cấp giấy + Đăng ký lần đầu
      let changed = false;
      const want = a.dieuKienCapGiay || 'Chưa đủ điều kiện cấp giấy';
      const dk = must(q('select[name="dieuKienCapGiay"]', m), 'Điều kiện cấp giấy');
      if (!isOpt(dk, want)) { await sel2(dk, want); changed = true; log.push('Điều kiện cấp giấy = ' + want); }
      if (!isOpt(dk, want)) throw new Error(`Không chọn được Điều kiện cấp giấy "${want}"`);
      const cb = must(q('#chkdangKyLanDau', m), 'ô Đăng ký lần đầu');
      if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đăng ký lần đầu'); changed = true; log.push('Tích Đăng ký lần đầu'); }
      if (changed) await sleep(800); // trang có thể điền lại Mã đơn sau khi tích Đăng ký lần đầu
      // 2. Mã đơn phải đúng số biên nhận
      const maEl = () => q('input[name="maDon"]', m);
      await waitFor(() => maEl() && norm(maEl().value), 5000, 200, 'Mã đơn').catch(() => null);
      const ma = norm(maEl() && maEl().value);
      if (!ma) throw new Error('Không đọc được Mã đơn của cửa sổ đơn – tool không lưu đơn');
      if (ma !== norm(a.soBN)) throw new Error(`Mã đơn "${ma}" khác số biên nhận "${a.soBN}" – tool không lưu đơn`);
      // 3. thửa ĐẦU của hồ sơ trên cây "Thửa đất và tài sản" → Sửa
      const numRe = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? `0*${parseInt(t, 10)}` : t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
      const idN = (v) => { const t = String(v == null ? '' : v).trim(); return /^\d+$/.test(t) ? String(parseInt(t, 10)) : norm(t); };
      const ths = (a.parcels || []).filter((p) => p && norm(p.thua) && norm(p.to));
      if (!ths.length) throw new Error('Hồ sơ không có số thửa / số tờ – tool không sửa thửa');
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
      if (!fp) throw new Error('Cây "Thửa đất và tài sản" của đơn chưa có thửa của hồ sơ – tool không sửa thửa');
      for (let k = 0; k < 2 && !picked(fp.a); k++) { click(fp.a); await waitFor(() => picked(fp.a), 3000, 100, 'chọn thửa').catch(() => null); }
      let sua = qa('#btnSuaTaiSan', m).find(vis) || null;
      if (!sua) {
        const tree = treeOf();
        const box = (tree && tree.closest('fieldset, .panel, .box, .card')) || m;
        const bs = qa('button, a', box).filter((b) => vis(b) && /^sua$/.test(fold(b.textContent)));
        sua = bs.length === 1 ? bs[0] : null;
      }
      if (!sua) throw new Error('Không thấy (đúng một) nút "Sửa" của khối Thửa đất');
      if (openJc()) throw new Error('Trang đang hiện hộp – tool không bấm "Sửa"');
      click(sua);
      const thuaWin = () => {
        const x = topModal('mdlChiTietTaiSan-');
        if (x && x !== m) return x;
        return qa('.modal').filter((y) => vis(y) && y !== m && !y.matches(QT) && q('input[name="soThuTuThua"]', y)).pop() || null;
      };
      const r1 = await waitFor(() => { const j = openJc(); if (j) return { j }; const pm = thuaWin(); return pm ? { pm } : null; }, 15000, 200, 'cửa sổ thửa đất').catch(() => null);
      if (!r1) throw new Error('Bấm "Sửa" rồi mà chưa thấy cửa sổ thửa đất');
      if (r1.j) { const i = jcInfo(r1.j); throw new Error(`Bấm "Sửa" thửa, trang hiện hộp lạ "${i.title} – ${i.text}" – kiểm tra tay`); }
      const pm = r1.pm;
      const sv = (n) => norm((q(`input[name="${n}"]`, pm) || {}).value);
      await waitFor(() => sv('soThuTuThua') && sv('soHieuToBanDo'), 10000, 200, 'Số thửa / Số tờ').catch(() => null);
      const nThua = sv('soThuTuThua'), nTo = sv('soHieuToBanDo');
      if (!nThua || !nTo) throw new Error('Cửa sổ thửa đất chưa hiện Số thửa / Số tờ (cửa sổ thêm mới?) – tool không bấm Lưu');
      if (idN(nThua) !== idN(fp.t.thua) || idN(nTo) !== idN(fp.t.to))
        throw new Error(`Cửa sổ thửa đang mở là thửa ${nThua} tờ ${nTo}, không phải thửa ${fp.t.thua} tờ ${fp.t.to} vừa chọn – tool không bấm Lưu`);
      await clickSettle(must(byText(pm, 'button, a.btn', 'Lưu'), 'nút Lưu cửa sổ thửa'), () => !vis(pm) && vis(m), 'Lưu cửa sổ thửa', notices, { timeout: 30000, root: pm });
      log.push(`Sửa thửa ${nThua} tờ ${nTo} → Lưu (không đổi gì)`);
      // 4. Lưu thông tin đăng ký – phải thấy "Cập nhật đơn đăng ký thành công"
      await clickSettle(must(q('#btnLuuDangKyThongTinDangKy', m), 'nút Lưu thông tin đăng ký'), null, 'Lưu thông tin đăng ký', notices,
        { timeout: 90000, okRe: /(cap nhat|luu) (don|thong tin) dang ky thanh cong/, root: m });
      log.push('Lưu thông tin đăng ký: trang báo thành công');
      // 5. Đóng cửa sổ đơn (KHÔNG Hoàn tất) → về Quy trình xử lý
      await clickSettle(must(byText(m, 'button, a.btn', 'Đóng'), 'nút Đóng cửa sổ đơn'), () => !vis(m) && vis(q(QT)), 'Đóng cửa sổ đơn', notices, { timeout: 20000 });
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      await sleep(600);
      const ticks = await ensureTicks(['NhapDangKy'], log);
      return { notices, ticks, thua: parcelKey(fp.t.thua, fp.t.to) };
    },

    // ---------- Giấy tờ đính kèm ----------
    // Giấy tờ đính kèm (video «Bước 4», tiện ích 1.22.3): ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA tờ_thửa – mỗi tên đúng 1 dòng
    // (gõ «Tên tài liệu muốn thêm» → «+»), tải file đã ký số lên dòng chưa có tập tin, tích «Giấy tờ gửi về một cửa», chọn tất cả
    // (như Việt Yên) → bấm «Cập nhật» MỘT lần → chờ «Cập nhật thành công!» (ít nhất 2 phút, 12 giây mỗi dòng) → Đóng → tích «Đã xử lý».
    // Vừa mở từ Quy trình (a.fresh) mà đã đủ dòng + tập tin + một cửa → lần trước đã lưu, chỉ Đóng.
    // Trang báo tập tin chưa ký số → Đồng ý, đóng cửa sổ (trang không lưu) → lỗi «CHUA_LUU:» (không khoá TB).
    async B_giayTo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Giấy tờ');
      const grid = () => gridOf(m, /^ten (giay to|tai lieu)\b/);
      const rowsOf = () => { const g = grid(); return g ? g.rows : qa('table tbody tr', m).filter((r) => r.cells.length > 5); };
      const named = (n) => {
        const g = grid(); const iName = g ? g.col(/^ten (giay to|tai lieu)\b/) : -1;
        return rowsOf().filter((r) => (iName >= 0 ? [r.cells[iName]] : [...r.cells].slice(0, 4)).some((c) => c && sameName(cellVal(c), n)));
      };
      const rowByName = (n) => {
        const rs = named(n);
        if (rs.length > 1) throw new Error(`Bảng giấy tờ có ${rs.length} dòng «${n}» – app không đoán, bạn xoá bớt dòng thừa`);
        return rs[0] || null;
      };
      const fileOf = (r) => {
        if (!r) return false;
        const x = q('input[name="tepDinhKem"]', r);
        return !!(x && x.value) || qa('[id^="btnReviewFile"], [id^="btnDeleteFile"]', r).some(vis);
      };
      const motCol = () => { const g = grid(); return g ? g.col(/gui ve mot cua/) : -1; };
      const mcOf = (r) => {
        if (!r) return null;
        const i = motCol();
        if (i >= 0 && r.cells[i]) return q('input[type="checkbox"]', r.cells[i]);
        return q('input[name="dongBoLenMotCua"]', r);
      };
      const kyOf = (r) => {
        const g = grid(); const i = g ? g.col(/^da ky so\b/) : -1;
        const cb = i >= 0 && r && r.cells[i] ? q('input[type="checkbox"]', r.cells[i]) : null;
        return cb ? cb.checked : null;
      };
      const rowOk = (d) => {
        const rs = named(d.name);
        if (rs.length !== 1 || !fileOf(rs[0])) return false;
        if (!d.motCua) return true;
        const mc = mcOf(rs[0]);
        return mc ? mc.checked : motCol() < 0;
      };
      const complete = () => a.docs.every(rowOk);
      const finish = async () => {
        await closeWin(m, 'cửa sổ Giấy tờ đính kèm');
        await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
        await sleep(500);
        return await ensureTicks(['GiayToDinhKem'], log);
      };
      // tập tin chưa ký số: Đồng ý hộp 1 nút → đóng cửa sổ (trang không lưu) → lỗi không khoá TB
      const kySo = async (j, when) => {
        const one = jcSole(j);
        if (!one) throw new Error(`Giấy tờ đính kèm: trang báo tập tin chưa được ký số ${when} – hộp có câu hỏi / nhiều nút, app không tự bấm – kiểm tra tay`);
        click(one);
        await waitFor(() => !openJc(), 5000, 100, 'đóng hộp ký số').catch(() => null);
        const bad = [];
        for (const d of a.docs) { try { if (kyOf(rowByName(d.name)) === false) bad.push(d.name); } catch (e) { /* trùng dòng: bỏ qua khi liệt kê */ } }
        try { await closeWin(m, 'cửa sổ Giấy tờ đính kèm'); }
        catch (e) { throw new Error(`Giấy tờ đính kèm: trang báo tập tin chưa được ký số ${when}, app chưa đóng được cửa sổ (${e.message}) – kiểm tra tay`); }
        throw new Error(`CHUA_LUU: Tập tin ${bad.length ? 'dòng ' + bad.join(', ') + ' ' : ''}chưa được ký số (trang báo ${when}, không lưu) – app đã đóng cửa sổ Giấy tờ đính kèm; ký số file rồi chạy lại`);
      };
      await waitIdle(m, 'tải Giấy tờ đính kèm');
      // đọc bảng tới khi 2 lần liền giống nhau (bảng nạp chậm → tưởng thiếu dòng → thêm trùng)
      {
        const t0 = Date.now(); let prev = null;
        for (;;) {
          const rs = rowsOf();
          const sg = rs.length + '#' + rs.map((r) => norm(r.textContent).slice(0, 80) + ':' + (fileOf(r) ? 1 : 0)).join('|');
          if (sg === prev && !busy(m)) break;
          prev = sg;
          if (Date.now() - t0 > 20000) break;
          await sleep(700);
        }
      }
      for (const d of a.docs) rowByName(d.name);           // trùng tên → dừng trước khi đụng vào bảng
      // (dòng có «Đã ký số» bỏ trống → chưa coi là xong: làm tiếp, «Cập nhật» sẽ cho trang báo chưa ký số nếu đúng là chưa ký)
      if (a.fresh && complete() && a.docs.every((d) => kyOf(rowByName(d.name)) !== false)) {
        log.push('Mở ra đã đủ dòng, đủ tập tin, đã tích «gửi về một cửa» – đã lưu từ trước, chỉ Đóng');
        return { already: true, ticks: await finish() };
      }
      for (const d of a.docs) {
        // 1. thêm dòng còn thiếu: gõ tên → «+» (chưa thấy dòng thì không bấm lại, tránh thêm trùng)
        if (!rowByName(d.name)) {
          await waitIdle(m, 'trước khi thêm ' + d.name);
          setVal(must(q('#txtFileName', m), 'ô Tên tài liệu'), d.name, { blur: false });
          await sleep(400);
          click(must(q('#btnNewFile', m), 'nút + Thêm tài liệu'));
          const rr = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const x = rowByName(d.name); return x ? { x } : null; }, 15000, 200, 'dòng giấy tờ ' + d.name);
          if (rr.al) throw new Error(`Trang báo lỗi khi thêm dòng ${d.name}: ${rr.al}`);
          await waitIdle(m, 'sau khi thêm ' + d.name);
          await sleep(800);
          log.push('Thêm dòng giấy tờ ' + d.name);
        }
        // 2. tải file đã ký số lên dòng chưa có tập tin (dòng đã có tập tin: giữ nguyên, không xoá tệp)
        if (!fileOf(rowByName(d.name))) {
          let fi = q('input[type="file"]', rowByName(d.name));
          if (!fi) { const all = qa('input[type="file"]', m); if (all.length === 1) fi = all[0]; }
          must(fi, 'ô chọn file dòng ' + d.name);
          const dtf = new DataTransfer(); dtf.items.add(b64File(d)); fi.files = dtf.files;
          fi.dispatchEvent(new Event('change', { bubbles: true }));
          const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return fileOf(rowByName(d.name)) ? { ok: true } : null; }, 120000, 400, 'tải lên ' + d.fileName);
          if (up.al) throw new Error(`Trang báo lỗi khi tải ${d.fileName}: ${up.al}`);
          if (up.j) {
            const i = jcInfo(up.j);
            if (KY_SO.test(fold(i.title + ' ' + i.text))) await kySo(up.j, 'khi tải lên ' + d.name);
            if (isErrorNotice(i)) throw new Error(`Tải lên ${d.fileName}: ${i.title} – ${i.text}`);
            log.push(`Thông báo khi tải ${d.name}: ${i.title} – ${i.text}`);
            await jcClick(up.j, 'ok');
            await waitFor(() => fileOf(rowByName(d.name)), 60000, 400, 'tải lên ' + d.fileName);
          }
          log.push(`Đã tải lên ${d.name}: ${d.fileName}`);
          if (kyOf(rowByName(d.name)) === false) log.push(`⚠ Cột «Đã ký số» dòng ${d.name} chưa tích – xem file đã ký số chưa`);
        }
        // 3. tích «Giấy tờ gửi về một cửa»
        if (d.motCua) {
          const mc = mcOf(rowByName(d.name));
          if (!mc) { if (motCol() >= 0) throw new Error(`Dòng «${d.name}» không có ô «Giấy tờ gửi về một cửa»`); }
          else if (!mc.checked) {
            if (mc.disabled) throw new Error(`Ô «Giấy tờ gửi về một cửa» dòng «${d.name}» đang bị khoá`);
            click(mc);
            await waitFor(() => { const y = mcOf(rowByName(d.name)); return !!(y && y.checked); }, 3000, 100, '«Giấy tờ gửi về một cửa» ' + d.name);
            log.push('Tích «Giấy tờ gửi về một cửa»: ' + d.name);
          }
        }
      }
      // 4. kiểm đủ rồi mới Cập nhật
      await waitIdle(m, 'trước khi Cập nhật');
      await sleep(DELAY);
      const lack = a.docs.filter((d) => !rowOk(d)).map((d) => d.name);
      if (lack.length) throw new Error('Bảng giấy tờ chưa đủ dòng / tập tin / ô «gửi về một cửa»: ' + lack.join(', ') + ' – app không bấm «Cập nhật»');
      { const j0 = openJc(); if (j0) { const i = jcInfo(j0); throw new Error(`Giấy tờ đính kèm: trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm «Cập nhật»`); } }
      // chọn tất cả (như Việt Yên)
      const sa = q('thead input[name="selectAll"]', m);
      if (sa && vis(sa)) {
        const allSel = () => rowsOf().length > 0 && rowsOf().every((r) => r.classList.contains('selected'));
        if (!allSel()) {
          if (sa.checked) { click(sa); await sleep(400); }
          click(sa);
          await waitFor(allSel, 6000, 150, 'chọn tất cả giấy tờ').catch(() => log.push('⚠ Chưa thấy các dòng giấy tờ được chọn – vẫn bấm Cập nhật'));
        }
      }
      // 5. Cập nhật – MỘT lần
      const cap = must(qa('#btnUpdateAttactFile', m).find(vis) || btnOne(m, /^cap nhat$/), 'nút Cập nhật');
      const lim = Math.max(120000, 12000 * a.docs.length);
      const nhap = () => { const rs = rowsOf(); return rs.length > 0 && rs.every((r) => /Nhập thông tin/.test(r.textContent)); };
      const nhap0 = nhap();
      const notices = [];
      const seen = new Set(toastEls());
      click(cap);
      const t0 = Date.now(); let ok = '';
      while (!ok) {
        await sleep(500);
        const j = openJc();
        if (j) {
          const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
          if (KY_SO.test(f)) await kySo(j, 'khi Cập nhật');
          notices.push(i);
          const one = jcSole(j);
          if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); ok = 'hộp thành công'; break; }
          if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật Giấy tờ đính kèm: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} (app không bấm lại)`);
          throw new Error(`Cập nhật Giấy tờ đính kèm: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật Giấy tờ đính kèm: trang báo "${x.text}" (app không bấm lại)`);
          if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) ok = '«Cập nhật thành công!»';
        }
        if (ok) break;
        if (!nhap0 && vis(m) && !busy(m) && nhap()) { ok = 'các dòng đã có «Nhập thông tin»'; break; }   // dấu hiệu đã lưu kiểu Việt Yên
        if (!vis(m) && !busy(document)) throw new Error('Cửa sổ Giấy tờ đính kèm đã đóng mà chưa thấy «Cập nhật thành công!» – kiểm tra tay (app không bấm lại)');
        if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 60000)} phút chưa thấy «Cập nhật thành công!» Giấy tờ đính kèm – xem trên VBDLIS (app không bấm lại)`);
      }
      log.push(`Cập nhật giấy tờ – ${ok}` + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
      if (vis(m)) {
        await waitIdle(m, 'sau Cập nhật');
        const miss = a.docs.filter((d) => !fileOf(rowByName(d.name))).map((d) => d.name);
        if (miss.length) throw new Error('Sau Cập nhật giấy tờ chưa có tệp: ' + miss.join(', '));
      }
      return { notices, ticks: await finish() };
    },

    // ================= Giai đoạn 2: Chuyên viên hoàn tất hồ sơ (bước 4) =================
    // Ô «Đã xử lý» của 1 tác vụ trong Quy trình xử lý (để không bấm lại tác vụ đã làm, vd Kết ISO)
    async QT_ticked(a, log) {
      const m = await waitFor(() => { const x = q(QT); return vis(x) ? x : null; }, 15000, 200, 'popup Quy trình xử lý');
      const cb = q(`input[type="checkbox"][data-actioncode="${a.code}"]`, m);
      return { found: !!cb, checked: !!(cb && cb.checked) };
    },

    // CHỈ ĐỌC màn hình đang mở (chạy lẻ theo màn hình như tiện ích): Quy trình xử lý (mã + ô Đã xử lý, đọc 2 lần cách
    // 0,7 giây cho chắc đã tải xong), cửa sổ tác vụ đang mở trên Quy trình, dòng hồ sơ đang chọn trong danh sách.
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
        const tt = qa('.modal-title, .modal-header h4, .modal-header h3', r).find(vis);
        out.winTitle = norm(tt && tt.textContent).slice(0, 120);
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
      // trang Cập nhật hồ sơ (sau Lưu hồ sơ ở Tiếp nhận): số biên nhận nằm trong ô của trang
      { const sb = q('input[name="soBienNhan"]'); out.pageSBN = (/CapNhatHoSo/i.test(location.href) && sb) ? norm(sb.value).replace(/\D/g, '') : ''; }
      const j = openJc(); if (j) out.jc = jcInfo(j);
      return out;
    },

    // Đóng cửa sổ tác vụ đang mở (không lưu) – về lại Quy trình xử lý. Hiện hộp hỏi → để người dùng trả lời.
    async W_closeRemote(a, log) {
      const R = q('#mdlRemoteForm');
      if (!vis(R)) return { closed: false };
      const btn = byText(R, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', R).find(vis);
      click(must(btn, 'nút Đóng cửa sổ tác vụ'));
      await waitFor(() => !vis(q('#mdlRemoteForm')) || openJc(), 15000, 200, 'đóng cửa sổ tác vụ');
      const j = openJc();
      if (j) { const i = jcInfo(j); throw new Error(`Đóng cửa sổ tác vụ hiện hộp "${i.title} – ${i.text}" – trả lời tay rồi bấm lại`); }
      await sleep(DELAY);
      log.push('Đã đóng cửa sổ tác vụ');
      return { closed: true };
    },

    async HT_openTask(a, log) {
      const m = must(q(QT), 'popup Quy trình xử lý');
      // tiện ích 1.22.3 / video «Bước 4»: tác vụ pháp lý, lưu kho tích «Đã xử lý» TRƯỚC rồi mới «Xử lý tác vụ» (Kết ISO thì không)
      if (a.tickFirst) await ensureTicks([a.code], log);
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

    // Cập nhật dữ liệu pháp lý (như tiện ích 1.22.3): Thực hiện → Đồng ý câu hỏi → chờ tới 180 giây báo thành công / cửa sổ đóng.
    // Trang báo "Không thể cập nhật dữ liệu pháp lý" / "chưa đáp ứng nhóm N" / "không có … để cập nhật" bằng hộp 1 nút
    // → Đồng ý, đóng cửa sổ, tích Đã xử lý, ghi chú rồi làm tiếp (plNone của tiện ích)
    async HT_phapLy(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Cập nhật dữ liệu pháp lý');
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
      const stray = (where) => { const j = openJc(); if (!j) return; const i = jcInfo(j); throw new Error(`Cập nhật dữ liệu pháp lý: ${where} trang hiện hộp lạ "${i.title} – ${i.text}" – kiểm tra tay`); };
      const plNothing = async (j) => {
        const f = jcAll(j);
        const one = jcSole(j);
        if (!one) throw new Error('Cập nhật dữ liệu pháp lý: trang báo không cập nhật được nhưng hộp có câu hỏi / nhiều nút – kiểm tra tay');
        click(one);
        await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại');
        await sleep(DELAY);
        if (vis(m)) {
          const x = byText(m, 'button, a.btn', 'Đóng') || byText(m, 'button, a.btn', 'Thoát') ||
            qa('.close, [data-dismiss="modal"]', m).find(vis) || qa('button, a', m).find((b) => vis(b) && /^[×x]$/.test(norm(b.textContent)));
          let shut = false;
          if (x) { click(x); shut = await waitFor(() => !vis(m) || openJc(), 15000, 200, '').then(() => true, () => false); }
          stray('khi đóng cửa sổ,');
          if (!shut && vis(m)) throw new Error('Cập nhật dữ liệu pháp lý: trang báo không cập nhật được, đã Đồng ý nhưng chưa đóng được cửa sổ – '
            + 'bạn bấm «Đóng» giúp, tích «Đã xử lý» tác vụ này rồi chọn «Đã kiểm»');
        }
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
        stray('khi về Quy trình xử lý,');
        await sleep(600);
        const ticks = await ensureTicks(['CapNhatDuLieuPhapLy'], log);
        // không chép chữ của hộp (có thể có họ tên, số giấy tờ) – chỉ ghi lý do chung
        const note = `Cập nhật dữ liệu pháp lý: trang báo "Không thể cập nhật" (${why(f)}) – đã Đồng ý, đóng cửa sổ, tích Đã xử lý, làm tiếp`;
        log.push(note);
        return { notices: [], ticks, nothing: true, note };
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
          notices.push(info);
          if (bad || isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Cập nhật dữ liệu pháp lý: hệ thống báo "${info.title} – ${info.text}"${errHint(info)}`); }
          throw new Error(`Cập nhật dữ liệu pháp lý: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật dữ liệu pháp lý: trang báo "${x.text}"${errHint({ title: '', text: x.text })}`);
          if (toastOk(x) && /phap ly/.test(fold(x.text))) okToast = true;
        }
        if (okToast) { done = true; break; }
        if (!vis(m) && vis(q(QT)) && !busy(document) && Date.now() - t0 > 1500) { done = true; break; }
        await sleep(400);
      }
      if (!done) {
        const jx = openJc(); const ix = jx && jcInfo(jx);
        throw new Error('Hết thời gian chờ: Cập nhật dữ liệu pháp lý (180 giây chưa thấy báo thành công)'
          + (ix ? ` – trang đang hiện hộp "${ix.title} – ${String(ix.text || '').slice(0, 150)}"` : '') + ' – xem trên VBDLIS');
      }
      const back = await waitFor(() => !vis(m) && vis(q(QT)), 20000, 300, '').then(() => true, () => false);
      if (!back) {
        stray('sau khi cập nhật,');
        const x = vis(m) && (byText(m, 'button, a.btn', 'Đóng') || qa('.close, [data-dismiss="modal"]', m).find(vis));
        if (x) click(x);
        await waitFor(() => (!vis(m) && vis(q(QT))) || openJc(), 15000, 200, 'quay về Quy trình xử lý');
        stray('khi đóng cửa sổ,');
      }
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      await sleep(600);
      return { notices, ticks: await ensureTicks(['CapNhatDuLieuPhapLy'], log), ok: okToast };
    },

    // Lưu kho hồ sơ quét (video «Bước 4», tiện ích 1.22.3): chọn đơn đúng số biên nhận (như Việt Yên) → Lưu kho đã có hồ sơ quét thì:
    // ô «Đã xử lý» đã tích TỪ TRƯỚC lần mở này (a.wasTicked) → coi là xong, chỉ Đóng; chưa tích → dừng (không thêm hồ sơ quét thứ hai).
    // Chưa có: «+» → «Chọn tập tin» → tích đúng các dòng ĐƠN ĐĂNG KÝ / GIẤY TỜ / THÔNG BÁO THỬA còn thiếu → «Chọn» → «Chỉnh sửa» từng
    // dòng đặt Loại giấy tờ (không ghi đè Mô tả / Tên giấy tờ) → Lưu → «Cập nhật» MỘT lần → chờ hồ sơ quét mới / «Cập nhật thành công!»
    // → đóng các cửa sổ (con trước) → tích «Đã xử lý».
    async HT_luuKho(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Lưu kho hồ sơ quét');
      const modalOf = (sel) => { const x = qa(sel).find(vis); const w = x && x.closest('.modal'); return w && w !== m && vis(w) ? w : null; };
      const hsqWin = () => topModal('mdlAddHoSoQuet-') || modalOf('#btnCapNhatHoSoQuet');
      const chonWin = () => topModal('mdlChonFileHoSoQuet-') || modalOf('#btnChonFileHoSoQuet');
      const ttWin = () => topModal('mdlChiTietHoSoQuet-') || modalOf('#btnLuuHoSoQuet');
      const recs = () => qa('#lstHoSoQuet .hosoquet-item', m).length;
      const reEsc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      // dòng của giấy tờ: ô ghi đúng tên dòng (ĐƠN ĐĂNG KÝ …) hoặc tên tập tin đã tải lên (DDK.pdf, DDK_signed.pdf …)
      const stemRe = a.docs.map((d) => { const s = fold(d.stem || ''); return s.length >= 2 ? new RegExp('^' + reEsc(s) + '([_. -]|$)') : null; });
      const wordIn = (t, n) => new RegExp('(^|[^a-z0-9_])' + reEsc(fold(n)) + '($|[^a-z0-9_])').test(t);
      // bảng «Danh sách tập tin» của cửa sổ Hồ sơ quét: { tr, vals (chữ các ô trừ Loại / Chức năng), loai (null: không có cột), edit }
      const hsqRows = () => {
        const w = hsqWin();
        if (!w) return null;
        const g = gridOf(w, /^loai ho so quet\b/) || gridOf(w, /^(mo ta|ten giay to)\b/);
        const trs = g ? g.rows : qa('#tbDanhSachFile tbody tr', w).filter((r) => vis(r) && r.cells.length > 3);
        const iLoai = g ? g.col(/^loai ho so quet\b/) : -1;
        const iFn = g ? g.col(/^chuc nang\b/) : -1;
        return trs.map((tr) => {
          const cs = [...tr.cells];
          const vals = cs.filter((_, i) => i !== iLoai && i !== iFn).map(cellVal).filter(Boolean);
          const lc = iLoai >= 0 ? cs[iLoai] : null;
          const sl = lc && q('select', lc);
          const loai = !lc ? null : sl ? norm((sl.options[sl.selectedIndex] || {}).text || '') : cellVal(lc);
          return { tr, vals, txt: fold(vals.join(' | ')), loai, edit: btnOne(tr, /^chinh sua$/) };
        });
      };
      const docsOfRow = (r) => {
        let ds = a.docs.filter((d, k) => r.vals.some((v) => sameName(v, d.name) || (stemRe[k] && stemRe[k].test(fold(v)))));
        if (!ds.length) ds = a.docs.filter((d) => wordIn(r.txt, d.name));
        return ds;
      };
      const rowsFor = (d) => (hsqRows() || []).filter((r) => docsOfRow(r).includes(d));
      const loaiOk = (r, d) => r.loai === null || sameName(r.loai, d.loai);
      // cửa sổ «Chọn file hồ sơ quét»: { tr, name (Tên giấy tờ), chk (ô chọn của dòng) }
      const chonRows = () => {
        const w = chonWin();
        if (!w) return null;
        const g = gridOf(w, /^ten (giay to|tai lieu)\b/);
        if (!g) return qa('tbody tr', w).filter((x) => vis(x) && x.cells.length > 2 && q('input[type="checkbox"]', x)).map((tr) => ({ tr, name: cellVal(tr.cells[1]), chk: q('input[type="checkbox"]', tr) }));
        const iName = g.col(/^ten (giay to|tai lieu)\b/);
        const iKy = g.col(/^da ky so\b/);
        const iSel = g.hc.findIndex((h) => !!q('input[type="checkbox"]', h));
        return g.rows.map((tr) => {
          const cs = [...tr.cells];
          let chk = iSel >= 0 && cs[iSel] ? q('input[type="checkbox"]', cs[iSel]) : null;
          if (!chk) chk = cs.map((td, i) => (i !== iKy && i !== iName ? q('input[type="checkbox"]', td) : null)).find(Boolean) || null;
          return { tr, name: cellVal(cs[iName]), chk };
        });
      };
      const noDlg = (what) => { const j = openJc(); if (j) { const i = jcInfo(j); throw new Error(`Lưu kho hồ sơ quét: trang đang hiện hộp "${i.title} – ${i.text}" – app không bấm ${what}`); } };
      const finish = async () => {
        for (const [fn, what] of [[ttWin, 'cửa sổ Thông tin hồ sơ quét'], [chonWin, 'cửa sổ Chọn file hồ sơ quét'], [hsqWin, 'cửa sổ Hồ sơ quét'], [() => m, 'cửa sổ Lưu kho hồ sơ quét']]) {
          const w = fn();
          if (w && vis(w)) await closeWin(w, what);
        }
        await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
        await sleep(500);
        return await ensureTicks(['LuuKhoHoSoQuet'], log);
      };
      await waitIdle(m, 'tải Lưu kho hồ sơ quét');
      let recs0 = recs();
      if (hsqWin()) {
        log.push('Cửa sổ Hồ sơ quét đang mở sẵn – làm tiếp trên cửa sổ đó');
      } else {
        // 1. chọn đơn đăng ký đúng số biên nhận (như Việt Yên)
        const items = () => qa('#lstDonDangKy .dondangky-item', m).filter(vis);
        await waitFor(() => items().length > 0, 15000, 300, '').catch(() => null);
        const mine = items().filter((x) => hasSoBN(norm(x.textContent), a.soBN));
        if (items().length && !mine.length) throw new Error(`Danh sách đơn đăng ký của Lưu kho (${items().length} đơn) không có đơn số ${a.soBN} – kiểm tra tay`);
        if (mine.length > 1) throw new Error(`Danh sách đơn đăng ký của Lưu kho có ${mine.length} đơn số ${a.soBN} – app không đoán`);
        if (mine.length === 1 && !mine[0].classList.contains('selected')) {
          click(mine[0]);
          await waitFor(() => mine[0].classList.contains('selected'), 8000, 150, 'chọn đơn đăng ký');
          await waitIdle(m, 'tải thông tin đăng ký');
          await sleep(DELAY);
        }
        // 2. hồ sơ quét đã có (đọc tới khi 2 lần liền giống nhau)
        {
          const t0 = Date.now(); let prev = '';
          for (;;) {
            const list = q('#lstHoSoQuet', m); const tree = q('#treeThongTinDangKy', m);
            const ready = !!list && !!q('.empty, .hosoquet-item', list) && !(tree && q('.jstree-loading', tree)) && !busy(m);
            const sg = ready ? recs() + '#' + norm(list.textContent).length : '';
            if (sg && sg === prev) break;
            prev = sg;
            if (Date.now() - t0 > 30000) throw new Error('Hết thời gian chờ: cửa sổ Lưu kho hồ sơ quét chưa tải xong danh sách hồ sơ quét – chờ trang tải xong rồi chạy lại');
            await sleep(500);
          }
        }
        recs0 = recs();
        if (recs0 > 0) {
          const cb = q('input[type="checkbox"][data-actioncode="LuuKhoHoSoQuet"]', q(QT));
          const was = a.wasTicked != null ? !!a.wasTicked : !!(cb && cb.checked);
          if (was) {
            log.push(`Lưu kho đã có ${recs0} hồ sơ quét, ô «Đã xử lý» đã tích từ trước – coi là xong, chỉ Đóng`);
            return { already: true, ticks: await finish() };
          }
          throw new Error(`Lưu kho đã có ${recs0} hồ sơ quét mà ô «Đã xử lý» chưa tích trước khi app mở tác vụ – app không thêm hồ sơ quét thứ hai; `
            + 'bạn xem: đúng hồ sơ quét của TB thì để ô «Đã xử lý» đang tích (app vừa tích theo thứ tự video) rồi chạy lại; sai thì xoá tay hồ sơ quét đó, bỏ tích rồi chạy lại');
        }
        // 3. phải có thửa đất (như Việt Yên)
        const thua = () => qa('#treeThongTinDangKy li.jstree-node', m).map((l) => norm((l.querySelector(':scope > a') || l).textContent)).filter((t) => /^Thửa đất\s/.test(t));
        try { await waitFor(() => thua().length > 0, 15000, 300, 'thửa đất trong Thông tin đăng ký'); }
        catch (e) { return { noParcel: true }; }
        log.push('Thửa đất: ' + thua().map((t) => t.slice(0, 60)).join(' | '));
        // 4. «+» thêm hồ sơ quét (Lưu kho còn tải thông tin đăng ký → chờ nút hiện, tối đa 60 giây)
        const donList = () => { const it = items(); return `Danh sách đơn đăng ký: ${it.length} đơn, ${it.filter((x) => x.classList.contains('selected')).length} đang chọn`; };
        const plus = await waitFor(() => { const b = qa('#btnAddHoSoQuet', m).find(vis) || qa('#btnAddHoSoQuet').find(vis); return b || null; }, 60000, 300, '')
          .catch(() => { throw new Error(`Không thấy nút «+» của khung Thông tin hồ sơ quét sau 60 giây (${donList()}${q('#btnAddHoSoQuet') ? '; nút có mà đang ẩn' : ''})`); });
        noDlg('«+»');
        click(plus);
        await waitFor(() => hsqWin(), 40000, 200, 'cửa sổ Hồ sơ quét sau khi bấm «+» (' + donList() + ')');
        await waitIdle(hsqWin(), 'tải cửa sổ Hồ sơ quét');
        await sleep(DELAY);
        log.push('Bấm «+» – mở cửa sổ Hồ sơ quét');
      }
      // 5. cửa sổ «Thông tin hồ sơ quét» còn mở từ lần trước → đóng (không lưu), làm theo bảng
      if (ttWin()) { await closeWin(ttWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
      // 6. «Chọn tập tin» → tích ĐÚNG các dòng còn thiếu (bỏ tích dòng khác) → «Chọn»
      for (const d of a.docs) { const n = rowsFor(d).length; if (n > 1) throw new Error(`Danh sách tập tin có ${n} dòng «${d.name}» – app không đoán, bạn xem`); }
      const miss = a.docs.filter((d) => !rowsFor(d).length);
      if (!miss.length) {
        if (chonWin()) await closeWin(chonWin(), 'cửa sổ Chọn file hồ sơ quét');
      } else {
        if (!chonWin()) {
          const w = hsqWin();
          const b = (w && qa('#btnOpenFormChonFileHoSoQuet', w).find(vis)) || btnOne(w, /^chon tap tin$/);
          noDlg('«Chọn tập tin»');
          click(must(b, 'nút «Chọn tập tin» của cửa sổ Hồ sơ quét'));
          await waitFor(() => chonWin(), 20000, 200, 'cửa sổ Chọn file hồ sơ quét');
        }
        await waitIdle(chonWin(), 'tải danh sách file');
        let rows = null;
        {
          const t0 = Date.now(); let prev = null;
          for (;;) {
            const rs = chonRows() || [];
            const sg = rs.length + '#' + rs.map((r) => fold(r.name) + ':' + (r.chk ? (r.chk.checked ? 1 : 0) : '-')).join('|');
            if (rs.length && sg === prev) { rows = rs; break; }
            prev = sg;
            if (Date.now() - t0 > 15000) { rows = rs; break; }
            await sleep(500);
          }
        }
        for (const d of miss) {
          const n = rows.filter((r) => sameName(r.name, d.name)).length;
          if (n !== 1) throw new Error(n ? `Cửa sổ Chọn file hồ sơ quét có ${n} dòng «${d.name}» – app không đoán, bạn xem`
            : `Cửa sổ Chọn file hồ sơ quét không có dòng «${d.name}» (Giấy tờ đính kèm chưa có dòng này?) – bạn xem`);
        }
        const on = (r) => miss.some((d) => sameName(r.name, d.name));
        for (const r of rows) {
          if (!r.chk) { if (on(r)) throw new Error(`Dòng «${r.name}» của cửa sổ Chọn file hồ sơ quét không có ô chọn`); continue; }
          if (r.chk.checked === on(r)) continue;
          if (r.chk.disabled) { if (on(r)) throw new Error(`Ô chọn của dòng «${r.name}» đang bị khoá`); continue; }
          click(r.chk);
        }
        await sleep(400);
        const wrong = (chonRows() || []).filter((r) => r.chk && !r.chk.disabled && r.chk.checked !== on(r));
        if (wrong.length) throw new Error('Chưa tích / bỏ tích được đúng các dòng ở cửa sổ Chọn file hồ sơ quét');
        const go = qa('#btnChonFileHoSoQuet', chonWin()).find(vis) || btnOne(chonWin(), /^chon$/);
        noDlg('«Chọn»');
        click(must(go, 'nút «Chọn» của cửa sổ Chọn file hồ sơ quét'));
        const rr = await waitFor(() => {
          const al = takeAlert(); if (al) return { al };
          const j = openJc(); if (j) return { j };
          return !chonWin() && miss.every((d) => rowsFor(d).length === 1) ? { ok: true } : null;
        }, 15000, 200, 'Danh sách tập tin có đủ dòng sau khi bấm «Chọn»');
        if (rr.al) throw new Error(`Bấm «Chọn», trang báo: ${rr.al}`);
        if (rr.j) { const i = jcInfo(rr.j); throw new Error(`Bấm «Chọn» (Chọn file hồ sơ quét), trang báo "${i.title} – ${i.text}" – kiểm tra tay`); }
        await waitIdle(hsqWin(), 'sau khi chọn tập tin');
        log.push('Chọn tập tin: ' + miss.map((d) => d.name).join(', '));
      }
      // 7. mỗi dòng: «Chỉnh sửa» → Loại giấy tờ (đúng rồi thì bỏ qua) → Lưu
      for (const d of a.docs) {
        const rs = rowsFor(d);
        if (rs.length !== 1) throw new Error(rs.length ? `Danh sách tập tin có ${rs.length} dòng «${d.name}» – app không đoán, bạn xem` : `Danh sách tập tin chưa có dòng «${d.name}»`);
        if (loaiOk(rs[0], d)) continue;
        noDlg('«Chỉnh sửa»');
        click(must(rs[0].edit, `nút «Chỉnh sửa» dòng «${d.name}»`));
        const w = await waitFor(() => ttWin(), 15000, 200, 'cửa sổ Thông tin hồ sơ quét');
        await waitIdle(w, 'tải Thông tin hồ sơ quét');
        await sleep(400);
        const sl = qa('select[name="loaiHoSoQuet"]', w).find((x) => vis(x) || (x.nextElementSibling && vis(x.nextElementSibling)))
          || qa('select', w).find((s) => [...s.options].some((o) => sameName(o.text, d.loai)));
        must(sl, 'ô Loại giấy tờ của cửa sổ Thông tin hồ sơ quét');
        if (!isOpt(sl, d.loai)) await sel2(sl, d.loai);
        await sleep(300);
        if (!isOpt(sl, d.loai)) throw new Error(`Chưa chọn được Loại giấy tờ «${d.loai}» cho dòng «${d.name}»`);
        const save = qa('#btnLuuHoSoQuet', w).find(vis) || btnOne(w, /^luu$/);
        click(must(save, 'nút Lưu của cửa sổ Thông tin hồ sơ quét'));
        const sv = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return !ttWin() ? { ok: true } : null; }, 15000, 200, 'đóng cửa sổ Thông tin hồ sơ quét sau Lưu');
        if (sv.al) throw new Error(`Lưu Thông tin hồ sơ quét (${d.name}), trang báo: ${sv.al}`);
        if (sv.j) { const i = jcInfo(sv.j); throw new Error(`Lưu Thông tin hồ sơ quét (${d.name}), trang báo "${i.title} – ${i.text}" – kiểm tra tay`); }
        await waitFor(() => { const x = rowsFor(d); return x.length === 1 && loaiOk(x[0], d); }, 10000, 200, `Loại giấy tờ «${d.loai}» ở dòng «${d.name}»`);
        log.push(`Loại giấy tờ: ${d.name} → ${d.loai}`);
      }
      // 8. kiểm bảng rồi «Cập nhật» MỘT lần
      await waitIdle(hsqWin(), 'trước khi Cập nhật hồ sơ quét');
      await sleep(DELAY);
      const rows = hsqRows() || [];
      const lack = a.docs.filter((d) => rowsFor(d).length !== 1).map((d) => d.name);
      if (lack.length) throw new Error(`Danh sách tập tin chưa đúng (${lack.join(', ')}) – app không bấm «Cập nhật»`);
      const odd = rows.filter((r) => docsOfRow(r).length !== 1);
      if (odd.length) throw new Error(`Danh sách tập tin có ${odd.length} dòng không phải giấy tờ bước 4 của TB – app không bấm «Cập nhật», bạn xem`);
      if (a.docs.some((d) => !loaiOk(rowsFor(d)[0], d))) throw new Error('Còn dòng chưa đúng Loại giấy tờ – app không bấm «Cập nhật»');
      // dòng còn hiện «Chọn tập tin» / «Tải lên» (chưa có file) → Giấy tờ đính kèm chưa có file của dòng đó
      const empty = a.docs.filter((d) => qa('[id="btnSelectFile"], [id="btnUploadFile"]', rowsFor(d)[0].tr).some(vis)).map((d) => d.name);
      if (empty.length) throw new Error(`Dòng ${empty.join(', ')} của Danh sách tập tin chưa có tập tin – app không bấm «Cập nhật», bạn xem Giấy tờ đính kèm`);
      noDlg('«Cập nhật»');
      const h = hsqWin();
      const cap = must(h && (qa('#btnCapNhatHoSoQuet', h).find(vis) || btnOne(h, /^cap nhat$/)), 'nút «Cập nhật» của cửa sổ Hồ sơ quét');
      const lim = Math.max(150000, 12000 * a.docs.length);
      const notices = [];
      const seen = new Set(toastEls());
      click(cap);
      const t0 = Date.now(); let okAt = 0, goneAt = 0;
      for (;;) {
        await sleep(500);
        const j = openJc();
        if (j) {
          const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
          notices.push(i);
          if (KY_SO.test(f)) throw new Error('Trang báo tập tin chưa được ký số khi Cập nhật hồ sơ quét – bạn xem (app không bấm lại)');
          const one = jcSole(j);
          if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { click(one); okAt = okAt || Date.now(); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
          if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật hồ sơ quét: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} (app không bấm lại)`);
          throw new Error(`Cập nhật hồ sơ quét: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, kiểm tra tay`);
        }
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Cập nhật hồ sơ quét: trang báo "${x.text}" (app không bấm lại)`);
          if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) okAt = okAt || Date.now();
        }
        const open = !!hsqWin();
        if (!open && (recs() > recs0 || okAt)) break;
        if (open && okAt && Date.now() - okAt > 5000) { await closeWin(hsqWin(), 'cửa sổ Hồ sơ quét'); continue; }   // báo thành công mà chưa tự đóng
        if (!open && !busy(document)) {
          if (!goneAt) goneAt = Date.now();
          if (Date.now() - goneAt > 10000) throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa thấy hồ sơ quét mới trong Lưu kho – kiểm tra tay (app không bấm lại)');
        } else goneAt = 0;
        if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 60000)} phút chưa thấy hồ sơ quét được lưu – xem trên VBDLIS (app không bấm lại)`);
      }
      await waitIdle(m, 'sau Cập nhật hồ sơ quét').catch(() => null);
      log.push(`Cập nhật hồ sơ quét – ${okAt ? '«Cập nhật thành công!»' : 'Lưu kho có hồ sơ quét mới'}`
        + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
      return { notices, ticks: await finish() };
    },

    // ---------- Lưu kho hồ sơ quét – luồng Việt Yên mới (v44, thay HT_luuKho) ----------
    // Python: HT_openTask LuuKhoHoSoQuet → HT_lkOpen → HT_lkFile từng giấy tờ (Đơn, các Thông báo …) → HT_lkSave.
    // Lỗi trước khi bấm «Cập nhật» → «CHUA_LUU: …» (chưa lưu gì; đã đóng cửa sổ con nếu đóng được);
    // captcha → «CAPTCHA: …» (không đóng gì – người dùng giải trên trang rồi app làm tiếp).

    // Mở Lưu kho: chọn đơn (mục duy nhất / mục đúng số biên nhận) → có thửa đất → Lưu kho chưa có hồ sơ quét thì «+» mở
    // cửa sổ Hồ sơ quét → {opened, rows}. Đã có hồ sơ quét đủ tên giấy tờ → đóng, tích «Đã xử lý» → {already}; có mà không
    // đủ → dừng (không thêm hồ sơ quét thứ hai). Cửa sổ Hồ sơ quét đang mở sẵn (sau captcha / chạy lại) → làm tiếp trên đó.
    async HT_lkOpen(a, log) {
      try {
        const names = (a.names || []).map(norm).filter(Boolean);
        if (!names.length) throw new Error('Không có tên giấy tờ nào để lưu kho – kiểm tra hồ sơ quét của TB rồi chạy lại');
        const rowsNow = () => (lkRows() || []).map(lkBrief);
        if (lkHsqWin()) {
          await waitIdle(lkHsqWin(), 'tải cửa sổ Hồ sơ quét');
          const rows = rowsNow();
          log.push(`Cửa sổ Hồ sơ quét đang mở sẵn (${rows.length} dòng) – làm tiếp trên cửa sổ đó, không bấm «+»`);
          return { opened: true, resumed: true, rows };
        }
        const m = lkWin();
        if (!m || !vis(m) || !(q('#lstDonDangKy', m) || q('#btnAddHoSoQuet', m))) {
          throw new Error('Không thấy cửa sổ Lưu kho hồ sơ quét – mở lại tác vụ Lưu kho rồi chạy lại');
        }
        await waitIdle(m, 'tải Lưu kho hồ sơ quét');
        // 1. chọn đơn đăng ký: mục duy nhất, hoặc mục có đúng số biên nhận
        const items = () => qa('#lstDonDangKy .dondangky-item', m).filter(vis);
        await waitFor(() => items().length > 0, 15000, 300, '').catch(() => null);
        const its = items();
        let pick = null;
        if (its.length === 1) {
          pick = its[0];
          if (a.soBN && !hasSoBN(norm(pick.textContent), a.soBN)) log.push(`Lưu kho chỉ có 1 đơn đăng ký (chữ của mục không ghi số ${a.soBN}) – chọn đơn đó`);
        } else if (its.length > 1) {
          const mine = a.soBN ? its.filter((x) => hasSoBN(norm(x.textContent), a.soBN)) : [];
          if (mine.length !== 1) {
            throw new Error(mine.length
              ? `Lưu kho có ${mine.length} đơn đăng ký số ${a.soBN} – app không đoán; kiểm tra tay rồi chạy lại`
              : `Lưu kho có ${its.length} đơn đăng ký mà không đơn nào ghi số ${a.soBN || '(trống)'} – kiểm tra tay rồi chạy lại`);
          }
          pick = mine[0];
        }
        if (pick && !pick.classList.contains('selected')) {
          click(pick);
          await waitFor(() => pick.classList.contains('selected'), 8000, 150, 'chọn đơn đăng ký trong Lưu kho');
          await waitIdle(m, 'tải thông tin đăng ký');
          await sleep(DELAY);
        }
        await lkSettled(m);
        // 2. phải có thửa đất (như Việt Yên)
        const thua = () => qa('#treeThongTinDangKy li.jstree-node', m).map((l) => norm((l.querySelector(':scope > a') || l).textContent)).filter((t) => /^Thửa đất\s/.test(t));
        const hasThua = await waitFor(() => thua().length > 0, 15000, 300, '').then(() => true, () => false);
        if (!hasThua) { log.push('Lưu kho: Thông tin đăng ký chưa có thửa đất'); return { noParcel: true }; }
        log.push('Thửa đất: ' + thua().map((t) => t.slice(0, 60)).join(' | '));
        // 3. hồ sơ quét đã lưu: có đủ mọi tên giấy tờ → đã xong; có mà không đủ → dừng
        const recs = lkRecs(m);
        if (recs.length) {
          const txt = fold(recs.map(txtSp).join(' | '));
          const miss = names.filter((n) => !lkWordIn(txt, n));
          if (!miss.length) {
            log.push(`Lưu kho đã có ${recs.length} hồ sơ quét đủ ${names.length} giấy tờ – chỉ đóng và tích «Đã xử lý»`);
            await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét');
            await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
            await sleep(500);
            return { already: true, ticks: await ensureTicks(['LuuKhoHoSoQuet'], log) };
          }
          await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét').catch(() => null);
          throw new Error(`Lưu kho đã có ${recs.length} hồ sơ quét nhưng không nhận ra đủ giấy tờ (thiếu: ${miss.join(', ')}) – `
            + 'app không thêm hồ sơ quét thứ hai; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
        }
        // 4. «+» thêm hồ sơ quét (Lưu kho còn tải thông tin đăng ký → chờ nút hiện, tối đa 60 giây)
        const donList = () => { const it = items(); return `danh sách đơn đăng ký: ${it.length} đơn, ${it.filter((x) => x.classList.contains('selected')).length} đang chọn`; };
        const plus = await waitFor(() => qa('#btnAddHoSoQuet', m).find(vis) || qa('#btnAddHoSoQuet').find(vis) || null, 60000, 300, '')
          .catch(() => { throw new Error(`Không thấy nút «+» của khung Thông tin hồ sơ quét sau 60 giây (${donList()}${q('#btnAddHoSoQuet') ? '; nút có mà đang ẩn' : ''}) – chờ trang tải xong rồi chạy lại`); });
        lkNoDlg('«+»');
        window.__vbdBlLkSaveAt = 0; window.__vbdBlLkPre = null;   // cửa sổ Hồ sơ quét mới: chưa bấm «Cập nhật» lần nào
        click(plus);
        const r = await waitFor(() => {
          const al = takeAlert(); if (al) return { al };
          const j = openJc(); if (j) return { j };
          const w = lkHsqWin();
          return w && (qa('#btnAddFileHoSoQuet', w).some(vis) || qa('#tbDanhSachFile', w).some(vis)) ? { w } : null;
        }, 20000, 200, '').catch(() => { throw new Error(`Bấm «+» mà 20 giây chưa thấy cửa sổ Hồ sơ quét (${donList()}) – chạy lại TB này`); });
        if (r.al) throw new Error(`Bấm «+», trang báo: ${r.al}`);
        if (r.j) { const i = jcInfo(r.j); const err = lkDlgErr(i, 'Bấm «+» (thêm hồ sơ quét)'); if (!/^CAPTCHA:/.test(err.message) && isErrorNotice(i)) await lkAck(r.j); throw err; }
        await waitIdle(r.w, 'tải cửa sổ Hồ sơ quét');
        await sleep(DELAY);
        const rows = rowsNow();
        log.push(`Bấm «+» – mở cửa sổ Hồ sơ quét (${rows.length} dòng sẵn có)`);
        return { opened: true, rows };
      } catch (e) { throw await lkFail(e, log); }
    },

    // Một giấy tờ (1 tập tin / lần gọi): chưa có dòng «Tên giấy tờ» = a.ten → «Thêm tập tin» → Loại / Mô tả / Tên giấy tờ →
    // «Lưu»; dòng chưa có tập tin → «Tải lên» tập tin đó; dòng đã có tập tin → {skipped} (chạy lại sau captcha / lỗi).
    async HT_lkFile(a, log) {
      try {
        const ten = norm(a.ten);
        if (!ten) throw new Error('Thiếu tên giấy tờ của tập tin – kiểm tra hồ sơ quét của TB rồi chạy lại');
        if (!lkHsqWin()) throw new Error('Cửa sổ Hồ sơ quét chưa mở – chạy lại TB này');
        if (capVis()) throw new Error('CAPTCHA: trang đang hiện ô «Tôi không phải là người máy» – bạn giải rồi bấm Tiếp tục');
        lkNoDlg(`«Thêm tập tin» / «Tải lên» (${ten})`);
        if (lkTtWin()) { await closeWin(lkTtWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
        await waitIdle(lkHsqWin(), 'tải cửa sổ Hồ sơ quét');
        const mine = () => (lkRows() || []).filter((x) => sameName(x.ten, ten));
        let rs = mine();
        if (rs.length > 1) throw new Error(`Danh sách tập tin có ${rs.length} dòng «${ten}» – app không tự xoá dòng, không lưu gì; chạy lại TB này`);
        if (!rs.length) {
          await lkAddRow(a, ten, log);
          rs = mine();
          if (rs.length !== 1) throw new Error(`Sau khi Lưu, Danh sách tập tin có ${rs.length} dòng «${ten}» – app không lưu gì; chạy lại TB này`);
        }
        if (rs[0].uploaded) { log.push(`Dòng «${ten}» đã có tập tin – bỏ qua`); return { skipped: true, ten }; }
        await lkUpload(rs[0], a, ten, log);
        return { uploaded: true, ten };
      } catch (e) { throw await lkFail(e, log); }
    },

    // Kiểm Danh sách tập tin (đủ đúng tên, không thừa / trùng, đã tải tập tin, đúng loại) → captcha đang hiện thì {captcha}
    // (không bấm) → «Cập nhật» MỘT lần → chờ báo thành công / cửa sổ đóng → Lưu kho có đủ giấy tờ → đóng, tích «Đã xử lý».
    // Gọi lại (sau captcha) mà Lưu kho đã có đủ giấy tờ → coi là đã lưu → {saved, late} (không bấm lại).
    async HT_lkSave(a, log) {
      let clicked = false, hard = false;
      try {
        const names = (a.names || []).map(norm).filter(Boolean);
        if (!names.length) throw new Error('Không có tên giấy tờ nào để lưu kho – kiểm tra hồ sơ quét của TB rồi chạy lại');
        const loaiOf = a.loaiOf || {};
        const m = lkWin();
        const listHasAll = () => { const t = fold(lkRecs(m).map(txtSp).join(' | ')); return names.every((n) => lkWordIn(t, n)); };
        const done = async (late, extra = {}) => {
          if (m && vis(m)) await closeWin(m, 'cửa sổ Lưu kho hồ sơ quét');
          await waitFor(() => !vis(m) && vis(q(QT)), 15000, 200, 'quay về Quy trình xử lý');
          await sleep(500);
          return { saved: true, count: names.length, ...(late ? { late: true } : {}), ...extra, ticks: await ensureTicks(['LuuKhoHoSoQuet'], log) };
        };
        // lần bấm «Cập nhật» trước (lúc có captcha) đã được trang báo «… thành công» (hộp đã đóng – window.__vbdBlOk;
        // không tính hộp / thông báo của chính captcha «Xác thực thành công», cũng không tính «Tải tập tin / Tải lên thành công»)
        const okAfterSave = () => { const at = Number(window.__vbdBlLkSaveAt) || 0; return at > 0 && (window.__vbdBlOk || []).some((x) => x.t >= at && !/xac thuc|captcha|nguoi may|tai (tap tin|len)|upload/.test(fold(x.title + ' ' + x.text))); };
        // cửa sổ Hồ sơ quét đã đóng: lần gọi trước (hoặc người dùng) đã «Cập nhật» → kiểm Lưu kho
        if (!lkHsqWin()) {
          hard = true;
          if (!m || !vis(m)) throw new Error('Không thấy cửa sổ Hồ sơ quét lẫn cửa sổ Lưu kho – app không biết hồ sơ quét đã lưu chưa; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
          await lkSettled(m, 15000);
          if (!lkRecs(m).length && a.again && okAfterSave()) await waitFor(() => lkRecs(m).length > 0, 20000, 500, '').catch(() => null);
          if (listHasAll()) { log.push(`Cửa sổ Hồ sơ quét đã đóng, Lưu kho đã có đủ ${names.length} giấy tờ – coi là đã lưu, không bấm lại`); return await done(true); }
          if (!lkRecs(m).length && okAfterSave()) throw new Error('Trang đã báo thành công cho lần bấm «Cập nhật» trước, cửa sổ Hồ sơ quét đã đóng mà Lưu kho chưa hiện hồ sơ quét – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
          if (!lkRecs(m).length) { hard = false; throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa lưu (Lưu kho chưa có hồ sơ quét) – chạy lại TB này'); }
          throw new Error(`Cửa sổ Hồ sơ quét đã đóng, Lưu kho có ${lkRecs(m).length} hồ sơ quét nhưng không nhận ra đủ giấy tờ – kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
        }
        // gọi lại sau captcha (a.again): lần bấm «Cập nhật» trước (lúc có captcha) mà sau đó trang báo «… thành công» → trang
        // đã lưu: KHÔNG bấm lại; đóng cửa sổ Hồ sơ quét, chờ Lưu kho hiện hồ sơ quét
        if (a.again && m && vis(m)) {
          await lkSettled(m, 15000).catch(() => null);
          if (okAfterSave() && !lkRecs(m).length) {
            hard = true;
            if (lkHsqWin()) { await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét'); log.push('Sau captcha trang đã báo thành công cho lần bấm «Cập nhật» trước – đóng cửa sổ Hồ sơ quét, không bấm lại'); }
            await waitIdle(m, 'tải lại Lưu kho').catch(() => null);
            await lkSettled(m, 20000).catch(() => null);
            const got = await waitFor(() => lkRecs(m).length > 0, 20000, 500, '').then(() => true, () => false);
            if (!got) throw new Error('Sau captcha trang đã báo thành công cho lần bấm «Cập nhật» trước mà Lưu kho chưa hiện hồ sơ quét – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»');
            if (listHasAll()) { log.push(`Lưu kho đã có đủ ${names.length} giấy tờ – coi là đã lưu (lần bấm trước), không bấm lại`); return await done(true); }
            throw new Error(`Sau captcha Lưu kho có ${lkRecs(m).length} hồ sơ quét nhưng không nhận ra đủ giấy tờ – app không bấm lại; kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
          }
        }
        // cửa sổ Hồ sơ quét còn mở mà Lưu kho đã có hồ sơ quét (HT_lkOpen chỉ bấm «+» khi Lưu kho chưa có) → lần gọi trước
        // đã «Cập nhật» xong mà trang chưa đóng cửa sổ → không bấm lại
        const recsNow = lkRecs(m).length;
        if (recsNow > 0) {
          hard = true;
          if (listHasAll()) {
            await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét');
            log.push(`Lưu kho đã có đủ ${names.length} giấy tờ – đóng cửa sổ Hồ sơ quét, không bấm «Cập nhật» lại`);
            return await done(true);
          }
          throw new Error(`Lưu kho đã có ${recsNow} hồ sơ quét trong khi cửa sổ Hồ sơ quét còn mở – app không bấm «Cập nhật» thêm lần nữa; kiểm tay trên VBDLIS rồi tích «Đã xử lý»`);
        }
        if (lkTtWin()) { await closeWin(lkTtWin(), 'cửa sổ Thông tin hồ sơ quét'); log.push('Đóng cửa sổ Thông tin hồ sơ quét còn mở (không lưu)'); }
        await waitIdle(lkHsqWin(), 'trước khi Cập nhật hồ sơ quét');
        // 1. kiểm bảng
        const rows = lkRows() || [];
        const isMine = (r) => names.some((n) => sameName(r.ten, n));
        const bad = [];
        const lack = names.filter((n) => !rows.some((r) => sameName(r.ten, n)));
        if (lack.length) bad.push('thiếu ' + lack.map((n) => `«${n}»`).join(', '));
        const dup = names.filter((n) => rows.filter((r) => sameName(r.ten, n)).length > 1);
        if (dup.length) bad.push('trùng ' + dup.map((n) => `«${n}»`).join(', '));
        const extra = rows.filter((r) => !isMine(r));
        if (extra.length) bad.push('dòng lạ ' + extra.map((r) => `«${r.ten || '(trống)'}»`).join(', '));
        const noFile = rows.filter((r) => isMine(r) && !r.uploaded);
        if (noFile.length) bad.push('chưa tải tập tin ' + noFile.map((r) => `«${r.ten}»`).join(', '));
        const loaiWant = (ten) => { const k = Object.keys(loaiOf).find((x) => sameName(x, ten)); return k ? norm(loaiOf[k]) : ''; };
        const wrong = rows.filter((r) => { const w = loaiWant(r.ten); return !!w && r.loai !== null && !sameName(r.loai, w) && !fold(r.loai).startsWith(fold(w)); });
        if (wrong.length) bad.push('sai loại ' + wrong.map((r) => `«${r.ten}» (${r.loai || 'trống'})`).join(', '));
        if (bad.length) throw new Error(`Danh sách tập tin chưa đúng (${bad.join('; ')}) – app không bấm «Cập nhật»; chạy lại TB này`);
        // 2. captcha đang hiện → không bấm, Python chờ người dùng rồi gọi lại
        if (capVis()) { log.push('Trang đang hiện ô «Tôi không phải là người máy» – chưa bấm «Cập nhật», chờ bạn giải'); return { captcha: true }; }
        // 3. «Cập nhật» MỘT lần
        lkNoDlg('«Cập nhật»');
        const h = lkHsqWin();
        const cap = must(qa('#btnCapNhatHoSoQuet', h).find(vis) || btnOne(h, /^cap nhat$/), 'nút «Cập nhật» của cửa sổ Hồ sơ quét');
        const recs0 = lkRecs(m).length;
        const lim = Math.min(240000, Math.max(150000, 12000 * names.length));
        const notices = [];
        const seen = new Set(toastEls());
        window.__vbdBlLkPre = new Set(seen);     // thông báo nổi đã có TRƯỚC khi bấm: CAP_after không tính là «đã lưu»
        window.__vbdBlLkSaveAt = Date.now();
        click(cap); clicked = true;
        log.push(`Bấm «Cập nhật» – ${names.length} giấy tờ: ${names.join(', ')}`);
        const t0 = Date.now(); let okAt = 0, goneAt = 0;
        for (;;) {
          await sleep(500);
          const al = takeAlert(); if (al) throw new Error(`Cập nhật hồ sơ quét, trang báo: ${al} – xem trên VBDLIS (app không bấm lại)`);
          const j = openJc();
          if (j) {
            const i = jcInfo(j); const f = fold(i.title + ' ' + i.text);
            notices.push(i);
            if (capDlg(i)) throw new Error(`CAPTCHA: sau khi bấm «Cập nhật» trang hỏi "${i.title} – ${i.text}" – bạn xác nhận rồi bấm Tiếp tục (app sẽ kiểm / bấm lại)`);
            if (KY_SO.test(f)) throw new Error('Trang báo tập tin chưa được ký số khi Cập nhật hồ sơ quét – xem trên VBDLIS (app không bấm lại)');
            const one = jcSole(j);
            if (one && /thanh cong/.test(f) && !ERR_W.test(f)) { okNote(i); click(one); okAt = okAt || Date.now(); await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thành công').catch(() => null); continue; }
            if (isErrorNotice(i) || ERR_W.test(f)) throw new Error(`Cập nhật hồ sơ quét: hệ thống báo "${i.title} – ${i.text}"${errHint(i)} – xem trên VBDLIS (app không bấm lại)`);
            throw new Error(`Cập nhật hồ sơ quét: trang hiện hộp lạ "${i.title} – ${i.text}" – app không bấm, xem trên VBDLIS`);
          }
          if (capVis()) throw new Error('CAPTCHA: sau khi bấm «Cập nhật» trang hiện ô «Tôi không phải là người máy» – bạn giải rồi bấm Tiếp tục (app sẽ kiểm / bấm lại)');
          for (const x of newToasts(seen)) {
            notices.push(x);
            if (toastBad(x)) throw new Error(`Cập nhật hồ sơ quét: trang báo "${x.text}" – xem trên VBDLIS (app không bấm lại)`);
            if (toastOk(x) && /cap nhat thanh cong/.test(fold(x.text))) { okNote(x); okAt = okAt || Date.now(); }
          }
          const open = !!lkHsqWin();
          if (!open && (okAt || lkRecs(m).length > recs0)) break;
          if (open && okAt && Date.now() - okAt > 5000) { await closeWin(lkHsqWin(), 'cửa sổ Hồ sơ quét'); continue; }   // báo thành công mà chưa tự đóng
          if (!open && !busy(document)) {
            if (!goneAt) goneAt = Date.now();
            if (Date.now() - goneAt > 10000) throw new Error('Cửa sổ Hồ sơ quét đã đóng mà chưa thấy báo thành công / hồ sơ quét mới trong Lưu kho – xem trên VBDLIS (app không bấm lại)');
          } else goneAt = 0;
          if (Date.now() - t0 > lim) throw new Error(`Hết thời gian chờ: ${Math.round(lim / 1000)} giây chưa thấy hồ sơ quét được lưu – xem trên VBDLIS (app không bấm lại)`);
        }
        // 4. Lưu kho phải có đủ giấy tờ
        await waitIdle(m, 'sau Cập nhật hồ sơ quét').catch(() => null);
        await lkSettled(m, 20000).catch(() => null);
        let ok = listHasAll();
        if (!ok) { await sleep(2000); ok = listHasAll(); }
        const recs1 = lkRecs(m).length;
        if (!ok && recs1 <= recs0) {
          throw new Error(`Đã bấm «Cập nhật»${okAt ? ' (trang báo thành công)' : ''} nhưng Lưu kho chưa có hồ sơ quét mới – xem trên VBDLIS rồi tích «Đã xử lý» (app không bấm lại)`);
        }
        if (!ok) log.push(`Lưu kho có thêm ${recs1 - recs0} hồ sơ quét nhưng chữ của mục không ghi đủ tên giấy tờ – app coi là đã lưu, bạn xem lại trên VBDLIS`);
        log.push(`Cập nhật hồ sơ quét – ${okAt ? '«Cập nhật thành công!»' : 'Lưu kho có hồ sơ quét mới'}`
          + (notices.length ? ' – ' + notices.map((n) => (n.title ? n.title + ': ' : '') + String(n.text || '').slice(0, 120)).join(' | ') : ''));
        return await done(false, ok ? { notices } : { notices, unverified: true });
      } catch (e) {
        const msg = String((e && e.message) || e);
        // đã bấm «Cập nhật» mà lỗi lúc captcha đang hiện (hộp lạ / hết giờ chờ…) → coi là captcha: Python chờ giải rồi gọi lại
        if ((clicked || hard) && !/^CAPTCHA:/.test(msg) && capNow()) {
          throw new Error(`CAPTCHA: sau khi bấm «Cập nhật» trang hiện captcha (${msg.slice(0, 160)}) – bạn giải rồi bấm Tiếp tục (app sẽ kiểm, không bấm lại khi trang đã lưu)`);
        }
        if (clicked || hard) throw e;
        throw await lkFail(e, log);
      }
    },

    // Kết ISO (như tiện ích 1.22.3): Trạng thái 0 (Đã kết ISO thành công), không tick "Bỏ qua kiểm tra" → Thực hiện →
    // Đồng ý "Xác nhận Kết ISO" và cảnh báo "liên kết 3 khối … tiếp tục" (mỗi hộp 1 lần) → báo thành công / cửa sổ đóng.
    // Trang TỰ tích "Đã xử lý" của Kết ISO – tool không tự tích; chưa tự tích thì ghi chú (bước Chuyển tiếp sẽ dừng)
    async HT_ketISO(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Kết ISO');
      const r0 = must(q('input[type="radio"][name="trangThai"][value="0"]', m), 'Trạng thái Đã kết ISO thành công');
      if (!r0.checked) { click(r0); await waitFor(() => r0.checked, 3000, 100, 'chọn Đã kết ISO thành công'); }
      const skip = qa('input[type="checkbox"]', m).find((x) => /Bỏ qua kiểm tra/i.test(norm((x.closest('label, div') || {}).textContent)));
      if (skip && skip.checked) { click(skip); await sleep(200); }
      const ISO_Q = /^(?!.*(vui long|khong the|khong duoc|that bai|khong thanh cong|(co|bi|gap|xay ra) loi|chua nhap|chua chon|bat buoc|khong co quyen|xoa)).*(xac nhan|ban co|co chac|chac chan|that su|co muon).*(ket iso|thuc hien)/;
      const notices = [];
      if (openJc()) { const i = jcInfo(openJc()); throw new Error(`Kết ISO: trang đang hiện hộp "${i.title} – ${i.text}" – tool không bấm Thực hiện`); }
      const seen = new Set(toastEls());
      click(must(q('#btnLuuKetISO', m), 'nút Thực hiện Kết ISO'));
      const t0 = Date.now();
      let lk3 = false, confirmed = false, good = false, closedAt = 0, done = false;
      while (Date.now() - t0 < 90000) {
        for (const x of newToasts(seen)) {
          notices.push(x);
          if (toastBad(x)) throw new Error(`Kết ISO: trang báo "${x.text}" (tool không bấm lại)`);
          if (toastOk(x)) good = true;
        }
        const j = openJc();
        if (j) {
          const info = jcInfo(j); const f = fold(info.title + ' ' + info.text);
          notices.push(info);
          if (!lk3 && /lien ket 3 khoi/.test(f) && /tiep tuc/.test(f) && await jcYes(j)) { lk3 = true; log.push('Cảnh báo "chưa đáp ứng liên kết 3 khối" – Đồng ý, làm tiếp'); continue; }
          if (!confirmed && ISO_Q.test(f) && await jcYes(j, /^(dong y|co|ok|xac nhan)$/)) { confirmed = true; log.push('Xác nhận Kết ISO – Đồng ý'); continue; }
          const one = jcSole(j);
          if (one && /thanh cong|da ket iso/.test(f) && !ERR_W.test(f)) {
            click(one);
            await waitFor(() => !openJc(), 8000, 100, 'đóng hộp thoại').catch(() => null);
            good = true; continue;
          }
          if (isErrorNotice(info)) { await jcClick(j, 'ok').catch(() => {}); throw new Error(`Kết ISO: hệ thống báo "${info.title} – ${info.text}"${errHint(info)} (tool không bấm lại)`); }
          throw new Error(`Kết ISO: trang hiện hộp lạ "${info.title} – ${info.text}" – tool không bấm, kiểm tra tay`);
        }
        if (!vis(m)) {
          if (!closedAt) closedAt = Date.now();
          if (good || Date.now() - closedAt > 2500) { done = true; break; }
        }
        await sleep(300);
      }
      if (!done) throw new Error('Hết thời gian chờ: 90 giây cửa sổ Kết ISO chưa đóng – xem trên VBDLIS (tool không bấm lại)');
      await waitFor(() => vis(q(QT)), 20000, 300, 'quay về Quy trình xử lý');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + String(n.text || '').slice(0, 150)));
      const autoTick = await waitFor(() => { const cb = q('input[type="checkbox"][data-actioncode="KetISO"]', q(QT)); return !!(cb && cb.checked); }, 20000, 300, '')
        .then(() => true, () => false);
      const note = autoTick ? '' : '⚠ Kết ISO xong mà ô «Đã xử lý» của Kết ISO chưa tự tích – xem trên VBDLIS';
      if (note) log.push(note);
      return { notices, autoTick, good, note };
    },

    // Trả hồ sơ (bước 5): Thực hiện → ĐỒNG Ý → mọi popup tự đóng, hồ sơ rời danh sách
    async HT_traHoSo(a, log) {
      const m = must(q('#mdlRemoteForm'), 'popup Trả hồ sơ');
      const notices = [];
      // Trang thật: sau Đồng ý trang hiện "Đang xử lý..." có khi vài phút → chờ tới 5 phút
      const working = () => !!qa('.blockUI, .blockOverlay, .loading, .dataTables_processing, div, span').find((x) =>
        vis(x) && /^(Đang xử lý|Đang tải|Loading)/i.test(norm(x.textContent)) && norm(x.textContent).length < 40 && ['fixed', 'absolute'].includes(getComputedStyle(x).position));
      click(must(q('#btnLuuTraHoSo', m), 'nút Thực hiện Trả hồ sơ'));
      const t0 = Date.now(); let quietAt = 0;
      while (Date.now() - t0 < 300000) {
        const j = openJc();
        if (j) {
          const info = jcInfo(j); notices.push(info);
          if (isErrorNotice(info)) throw new Error(`Trả hồ sơ: hệ thống báo "${info.title} – ${info.text}"`);
          // chỉ Đồng ý đúng hộp hỏi trả hồ sơ, hoặc Đóng hộp báo thành công; hộp lạ (vd. "Hồ sơ chưa được ký số") → dừng
          if (!/trả hồ sơ|thành công/i.test(info.title + ' ' + info.text)) throw new Error(`Trả hồ sơ: hộp lạ "${info.title} – ${info.text}" – kiểm tra tay`);
          await jcClick(j, 'ok'); quietAt = 0; continue;
        }
        if (!vis(m) && !working()) { if (!quietAt) quietAt = Date.now(); else if (Date.now() - quietAt > 2000) break; }
        else quietAt = 0;
        await sleep(300);
      }
      if (vis(m) || working()) throw new Error('Trả hồ sơ: quá 5 phút trang vẫn đang xử lý – kiểm tra trên VBDLIS');
      notices.forEach((n) => log.push('Thông báo: ' + n.title + ' – ' + n.text));
      await sleep(DELAY);
      if (vis(q(QT))) {
        const cb = q('input[type="checkbox"][data-actioncode="TraHoSo"]', q(QT));
        log.push('Quy trình xử lý vẫn mở – Trả hồ sơ ' + (cb && cb.checked ? 'đã tick' : 'CHƯA tick'));
      }
      return {};
    },

    async HT_ticks() {
      const m = must(q(QT), 'popup Quy trình xử lý');
      return Object.fromEntries(qa('input[type="checkbox"][data-actioncode]', m).map((x) => [x.getAttribute('data-actioncode'), x.checked]));
    },

    async B_ensureTicks(a, log) { return { ticks: await ensureTicks(a.codes, log) }; },

    // ================= Xã Bắc Lũng – Tiếp nhận theo video «Nhập bước 1» (app Python) =================
    // Phường/Xã + Quy trình (không điền Số biên nhận – hệ thống tự cấp khi Lưu hồ sơ)
    async A_quyTrinhBL(a, log) {
      await waitFor(() => q('select[name="xaId"]') && q('select[name="quytrinh"]') && q('#hoTenNguoiNopHoSo'), 30000, 200, 'form Tiếp nhận hồ sơ');
      await sleep(500);
      const xa = q('select[name="xaId"]');
      if (!isOpt(xa, a.xaId)) { await sel2(xa, a.xaId); log.push('Chọn phường/xã ' + a.xaId); await sleep(800); }
      if (!isOpt(xa, a.xaId)) throw new Error('Không chọn được Phường/Xã ' + a.xaId);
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
      log.push('Người nộp: ' + a.hoTen);
      return {};
    },

    // Giấy tờ: gõ «Tên tài liệu muốn thêm» → nút + → dòng mới → Tải lên PDF → tick «Đã ký số»
    async A_giayToBL(a, log) {
      const nameInp = q('#txtFileName') ||
        qa('input[type="text"], input:not([type])').filter(vis).find((x) => /tên tài liệu/i.test(x.placeholder || '')) ||
        inputByLabel(document, /tên tài liệu/i);
      must(nameInp, 'ô «Tên tài liệu muốn thêm»');
      const tables = () => qa('table').filter((t) => /Đã ký số/i.test(norm((t.tHead || t).textContent)) && /Tên giấy tờ/i.test(norm((t.tHead || t).textContent)));
      const tbl = () => tables().find(vis) || tables()[0] || null;
      const rowsOf = () => qa('tbody tr', tbl()).filter((r) => r.cells.length > 4);
      const cellTxt = (c) => norm(c.textContent) || qa('input[type="text"], textarea', c).map((x) => norm(x.value)).join(' ');
      const rowByName = (nm) => rowsOf().find((r) => [...r.cells].slice(0, 4).some((c) => low(cellTxt(c)) === low(nm)));
      must(tbl(), 'bảng Giấy tờ (cột «Đã ký số»)');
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
        log.push('Thêm giấy tờ ' + a.name);
      }
      const stem = norm(a.fileName).replace(/\.pdf$/i, '');
      const hasFile = () => {
        const x = rowByName(a.name); if (!x) return false;
        const hid = q('input[name="tepDinhKem"]', x);
        if (hid && hid.value) return true;
        const t = norm(x.textContent);
        return !!stem && t.includes(stem);
      };
      if (!hasFile()) {
        const row = rowByName(a.name);
        const btn = qa('button, a.btn, label', row).filter(vis).find((x) => /tải lên/i.test(norm(x.textContent)));
        const how = await pickFileVia(btn || null, b64File(a), () => q('input[type="file"]', rowByName(a.name)));
        const up = await waitFor(() => { const al = takeAlert(); if (al) return { al }; const j = openJc(); if (j) return { j }; return hasFile() ? { ok: true } : null; }, 120000, 400, 'tải lên ' + a.fileName);
        if (up.al) throw new Error(`Trang báo lỗi khi tải ${a.fileName}: ${up.al}`);
        if (up.j) {
          const i = jcInfo(up.j);
          if (isErrorNotice(i)) throw new Error(`Tải lên ${a.fileName}: ${i.title} – ${i.text}`);
          log.push(`Thông báo khi tải ${a.name}: ${i.title} – ${i.text}`);
          await jcClick(up.j, 'ok');
          await waitFor(hasFile, 60000, 400, 'tải lên ' + a.fileName);
        }
        log.push(`Đã tải lên ${a.fileName} (${how === 'button' ? 'nút Tải lên' : 'ô file'})`);
        await sleep(500);
      }
      if (a.daKySo) {
        const heads = qa('thead th, thead td', tbl());
        const idx = heads.findIndex((h) => /Đã ký số/i.test(norm(h.textContent)));
        const row = rowByName(a.name);
        let cb = idx >= 0 && row.cells[idx] ? q('input[type="checkbox"]', row.cells[idx]) : null;
        if (!cb) cb = qa('input[type="checkbox"]', row).find((x) => /ky ?so|kyso|daky/i.test((x.name || '') + ' ' + (x.id || '')));
        must(cb, 'ô «Đã ký số» của ' + a.name);
        if (!cb.checked) { click(cb); await waitFor(() => cb.checked, 3000, 100, 'tick Đã ký số'); }
        log.push('Đã tick «Đã ký số»');
      }
      // «Giấy tờ gửi về một cửa» (tiện ích 1.22.3 bước 6, video «Nhập bước 1»): tích đúng dòng giấy tờ này, đọc lại
      if (a.motCua) {
        const heads = qa('thead th, thead td', tbl());
        const idx = heads.findIndex((h) => /gửi về một cửa|một cửa/i.test(norm(h.textContent)));
        const cbOf = () => {
          const row = rowByName(a.name); if (!row) return null;
          let x = idx >= 0 && row.cells[idx] ? q('input[type="checkbox"]', row.cells[idx]) : null;
          return x || q('input[name="dongBoLenMotCua"]', row) ||
            qa('input[type="checkbox"]', row).find((y) => /motcua|mot_cua/i.test((y.name || '') + ' ' + (y.id || ''))) || null;
        };
        must(cbOf(), 'ô «Giấy tờ gửi về một cửa» của ' + a.name);
        if (!cbOf().checked) {
          click(cbOf());
          await waitFor(() => { const x = cbOf(); return x && x.checked; }, 3000, 100, 'tick Giấy tờ gửi về một cửa');
        }
        log.push('Đã tick «Giấy tờ gửi về một cửa»');
      }
      return { file: hasFile() };
    },

    // Sau «Lưu hồ sơ → ĐỒNG Ý»: trang chuyển sang CapNhatHoSo?id=…, ô Số biên nhận có số do hệ thống cấp
    async A_readSBN(a, log) {
      const r = await waitFor(() => {
        const j = openJc();
        if (j) { const i = jcInfo(j); if (isErrorNotice(i)) return { err: i }; }
        const s = q('input[name="soBienNhan"]');
        const v = s ? norm(s.value).replace(/\D/g, '') : '';
        if (/CapNhatHoSo/i.test(location.href) && v.length >= 10) return { v };
        return null;
      }, 60000, 300, 'Số biên nhận sau khi Lưu hồ sơ');
      if (r.err) throw new Error(`Lưu hồ sơ: hệ thống báo "${r.err.title} – ${r.err.text}"`);
      const j = openJc();
      if (j && /thành công/i.test(jcInfo(j).title + ' ' + jcInfo(j).text)) await jcClick(j, 'ok').catch(() => {});
      log.push('Số biên nhận: ' + r.v);
      return { soBN: r.v, url: location.href };
    },

    async notices() { return collectNotices(); },

    // Sau khi captcha được giải (AI kéo / người dùng): chờ captcha tắt hẳn (tới a.capMs, mặc định 15 giây) → chờ trang yên
    // (không bận, không hộp, 1,5 giây liền; tối đa a.maxMs, mặc định 20 giây). Hộp chỉ báo «… thành công» (vd. trang tự
    // lưu / tải lên sau captcha) → bấm đóng, ghi lại; hộp khác (hỏi / báo lỗi) → để nguyên, KHÔNG bấm (bước sau tự báo).
    // Không bấm nút nào khác. Trả về trang đang ở đâu để app ghi nhật ký rồi chạy tiếp đúng bước.
    async CAP_after(a, log) {
      const closed = [];
      const capMs = Math.max(0, Number(a.capMs) || 15000), maxMs = Math.max(2000, Number(a.maxMs) || 20000), quiet = 1500;
      const t0 = Date.now();
      while (capNow() && Date.now() - t0 < capMs) await sleep(300);
      if (capNow()) return { captcha: true, closed, here: pageWhere() };
      const seenT = new Set(); let dlg = null;
      // thông báo nổi còn sót từ TRƯỚC lần bấm «Cập nhật» (vd. «Tải tập tin thành công» chưa tắt) → không ghi là «đã lưu»
      const pre = window.__vbdBlLkPre instanceof Set ? window.__vbdBlLkPre : null;
      const t1 = Date.now(); let calm = Date.now();
      while (Date.now() - t1 < maxMs) {
        if (capNow()) return { captcha: true, closed, here: pageWhere() };
        for (const t of toastEls()) {
          if (seenT.has(t)) continue;
          seenT.add(t);
          const x = toastInfo(t);
          if (toastOk(x) && /thanh cong/.test(fold(x.text)) && !(pre && pre.has(t))) { okNote(x); log.push('Trang báo: ' + x.text.slice(0, 120)); }
        }
        const j = openJc();
        if (j) {
          const c = await jcOkClose(j, log);
          if (c) { closed.push(c); calm = Date.now(); continue; }
          const i = jcInfo(j); dlg = { title: i.title, text: i.text.slice(0, 200) };
          break;
        }
        if (busy(document)) calm = Date.now();
        else if (Date.now() - calm >= quiet) break;
        await sleep(250);
      }
      return { captcha: false, closed, dlg, here: pageWhere() };
    },
  };

  window.__vbdBl = {
    version: VERSION,
    async run(step, args) {
      const log = [];
      // đọc màn hình / sau captcha: tuyệt đối không bấm hộp «đã được sử dụng» (bước chạy lại sau đó tự bắt)
      const NODUP = step === 'SCR_detect' || step === 'CAP_after';
      // chỉ đọc, hoặc CAP_after (tự lo hộp / captcha): không chờ người dùng, không xét hộp / captcha mở sẵn
      const READONLY = new Set(['ping', 'whoAmI', 'SCR_detect', 'HT_ticks', 'notices', 'LD_list', 'L_rows', 'B_treeState', 'B_checkChu', 'B_checkTree', 'A_checkThua', 'CAP_after']);
      if (args && args.__delay != null) DELAY = Number(args.__delay) || 0;
      takeAlert(); hookAlert(true);
      try {
        if (!STEPS[step]) throw new Error('Bước không tồn tại: ' + step);
        if (!NODUP) { const d = await dupSoBN(0); if (d) throw new Error(d); }
        if (!READONLY.has(step)) {
          // người dùng vừa bấm / gõ trên trang → chờ họ ngừng 3 giây (tối đa 2 phút) rồi mới làm
          const t0 = Date.now(); let said = false;
          while (Date.now() - (window.__vbdBlUserAt || 0) < 3000 && Date.now() - t0 < 120000) { if (!said) { log.push('Bạn đang thao tác trên trang – chờ bạn ngừng 3 giây'); said = true; } await sleep(300); }
          // captcha đang hiện (hộp captcha / ô captcha trên trang) → bước này chưa làm gì: Python chờ giải rồi gọi lại
          if (capNow()) throw new Error('CHUA_LUU: CAPTCHA: trang đang hiện captcha – app chưa làm gì ở bước này; bạn giải rồi bấm Tiếp tục');
          // hộp thông báo lạ đang mở từ trước (không phải bước này tạo ra) → không làm gì trên trang;
          // hộp chỉ báo «… thành công» còn mở (vd. trang tự lưu sau khi giải captcha) → đóng rồi làm tiếp
          if (!['A_addThua', 'A_save', 'A_fill', 'A_readSBN', 'B_soThuTu'].includes(step)) {
            let j = openJc();
            if (j && await jcOkClose(j, log)) j = openJc();
            if (j) { const i = jcInfo(j); throw lkPreDlg(step, i, new Error(`Trang đang hiện hộp "${i.title} – ${i.text}" – trả lời / đóng hộp đó trước`)); }
          }
        }
        const data = await STEPS[step](args || {}, log);
        if (!NODUP) { const d = await dupSoBN(/^A_/.test(step) && step !== 'A_save' ? 800 : 0); if (d) throw new Error(d); }
        const al = takeAlert(); if (al) log.push('CẢNH BÁO – trang hiện alert: ' + al);
        return { ok: true, data, log };
      } catch (e) {
        if (!NODUP && !/^TRÙNG:/.test(String((e && e.message) || e))) {
          try { const d = await dupSoBN(0); if (d) e = new Error(d); } catch (x) {}
        }
        // lỗi lúc captcha đang hiện (hộp captcha không nói gì tới captcha → «hộp lạ», hết giờ chờ…) → «CAPTCHA: …»: Python
        // chờ giải rồi chạy lại bước; giữ «CHUA_LUU:» (an toàn – trang chưa lưu gì)
        if (!READONLY.has(step)) {
          try {
            const m0 = String((e && e.message) || e); const core = m0.replace(/^CHUA_LUU:\s*/, '');
            if (!/^(CAPTCHA:|TRÙNG)/.test(core) && capNow()) e = new Error((core !== m0 ? 'CHUA_LUU: ' : '') + 'CAPTCHA: ' + core);
          } catch (x) {}
        }
        let notices = [];
        try { notices = collectNotices(); } catch (x) {}
        const al = takeAlert(); if (al) notices.push({ title: 'alert', text: al });
        return { ok: false, error: String((e && e.message) || e), log, notices };
      } finally { hookAlert(false); }
    },
  };
})();
'''
