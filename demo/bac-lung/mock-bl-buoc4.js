// Trang giả lập XÃ BẮC LŨNG – BƯỚC 4 “Chuyên viên hoàn tất hồ sơ” (01/12 – Bắc Lũng). CHỈ để thử tiện ích “VBDLIS Điền Nhanh”; dữ liệu đều BỊA.
// Đăng ký vào trang nền (window.BLM của test/mock-bac-lung.html) các tác vụ của “Quy trình xử lý” bước 4 – link “Xử lý tác vụ” gọi
//   BLM.qt.handlers.CapNhatDuLieuPhapLy / GiayToDinhKem / LuuKhoHoSoQuet / KetISO (hs[, ev]).
// Cửa sổ CHÉP id / lớp / cấu trúc của test/mock-vbdlis.html (panel.js đọc theo đó: scanScreen, luuKhoInfo, scanRows, fillTthsq, runTask2):
//   “Cập nhật dữ liệu pháp lý” (#btnCapNhatDuLieuPhapLy), “Lưu kho hồ sơ quét” (#btnAddHoSoQuet), “Hồ sơ quét” (#tbDanhSachFile,
//   #btnOpenFormChonFileHoSoQuet), “Thông tin hồ sơ quét” (select[name=loaiHoSoQuet], #btnLuuHoSoQuet), “Kết ISO”;
//   cửa sổ mới của Bắc Lũng: “Danh sách giấy tờ đính kèm hồ sơ”, “Chọn file hồ sơ quét”.
// Ghi vào hồ sơ: hs.phapLy, hs.gtdk, hs.hsq ([{ ten, loai, file, rec }]), hs.iso, hs.ticks.KetISO; thứ tự tích / mở tác vụ (kiểm “tích trước rồi
//   mới làm”): hs.b4 = [{ ev: 'tich'|'botich'|'mo'|'thuchien'|'them'|'capnhat'|'xong', code, ai, tick, at }].
// Bẫy (BLM.trap “!!! … !!!”) khi TIỆN ÍCH làm khác video: mở tác vụ khi chưa tích “Đã xử lý”, bỏ tích ô bước 4, bấm lại nút không làm lại
//   được, thêm dòng trùng, chọn dòng có sẵn, đổi Mô tả, đổi Túi hồ sơ / Trạng thái Kết ISO, bấm Ký số / Tải xuống Excel / Xóa, bấm lúc
//   “Đang xử lý...” (tích tay ô Kết ISO: trang nền bẫy).
// Chỉnh (giữ qua tải lại trang): BLM.b4.set({ msPhapLy: 70000, plLoi: true }) – xem B4_MAC_DINH. Kiểm một hồ sơ: BLM.b4.kiem(hs) → { ok, loi }.
(() => {
  'use strict';
  let BLM = null; // window.BLM của trang nền (gán khi khởi động)

  const B4_MAC_DINH = {
    msPhapLy: 3000, // “Đang xử lý...” sau ĐỒNG Ý của Cập nhật dữ liệu pháp lý (video ~70 s)
    msGtdk: 2000, // “Cập nhật” – Danh sách giấy tờ đính kèm hồ sơ (video ~33 s)
    msHsq: 3000, // “Cập nhật” – Hồ sơ quét (video ~46 s)
    msIso: 1500, // Kết ISO: sau XÁC NHẬN KẾT ISO, trước hộp CẢNH BÁO
    msTai: 600, // “Đang tải...” của nút Tải lên
    msMo: 300, // trang mở cửa sổ tác vụ sau khi bấm “Xử lý tác vụ”
    msQt: 200, // trang mở lại Quy trình xử lý sau khi cửa sổ tác vụ đóng
    msCay: 800, // cây tab “Thông tin sau biến động” tải chậm
    plLoi: false, // true: hộp “KHÔNG THỂ CẬP NHẬT DỮ LIỆU PHÁP LÝ” (một nút ĐỒNG Ý), cửa sổ vẫn mở
    lk3: true, // hộp CẢNH BÁO liên kết 3 khối sau XÁC NHẬN KẾT ISO (như video)
    kySo: true, // “Cập nhật” có tập tin mới chưa ký số (tên không có “_signed”) → hộp “… chưa được ký số!”, không lưu
    isoHoiTT: false, // hộp XÁC NHẬN KẾT ISO có thêm dòng “Trạng thái: Đã kết ISO thành công” (thử luật hộp báo xong của tiện ích)
    qtDuoi: false, // true: Quy trình xử lý vẫn mở bên dưới cửa sổ tác vụ; false (như bản ghi Việt Yên): trang đóng Quy trình, mở lại sau khi cửa sổ tác vụ đóng
  };
  const TEN = {
    NhapDangKy: 'Nhập đăng ký',
    GiayToDinhKem: 'Giấy tờ đính kèm',
    CapNhatDuLieuPhapLy: 'Cập nhật dữ liệu pháp lý',
    LuuKhoHoSoQuet: 'Lưu kho hồ sơ quét',
    KetISO: 'Kết ISO',
  };
  const CUA_SO = {
    GiayToDinhKem: 'Danh sách giấy tờ đính kèm hồ sơ',
    CapNhatDuLieuPhapLy: 'Cập nhật dữ liệu pháp lý',
    LuuKhoHoSoQuet: 'Lưu kho hồ sơ quét',
    KetISO: 'Kết ISO',
  };
  const MODALS = ['mCNDLPL', 'mGTDK', 'mLuuKho', 'mHoSoQuet', 'mChonFileHsq', 'mTTHSQ', 'mKetISO'];
  // id bên trong mà panel.js tìm – trang chỉ được có MỘT (cửa sổ cũ trùng id của trang nền bị thay)
  const IDS_DUY_NHAT = ['btnCapNhatDuLieuPhapLy', 'treeGiayChungNhanSBD', 'btnAddHoSoQuet', 'tbDanhSachFile', 'btnAddFileHoSoQuet',
    'btnOpenFormChonFileHoSoQuet', 'btnCapNhatHoSoQuet', 'btnLuuHoSoQuet', 'lstHoSoQuet', 'treeThongTinDangKy', 'lstDonDangKy'];

  // trạng thái cửa sổ đang mở (chưa lưu): hồ sơ, dòng giấy tờ, dòng hồ sơ quét, dòng chọn file, dòng đang “Chỉnh sửa”
  const ST = { hs: null, gt: [], gtDirty: false, hsq: [], cf: [], tt: '', lastChk: { el: null, trusted: false, at: 0 } };

  // ---------- tiện ích chung ----------
  const $id = (id) => document.getElementById(id);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const norm = (s) => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().replace(/\s+/g, ' ').trim();
  // so chữ CÓ dấu (không phân biệt hoa thường, khoảng trắng)
  const same = (a, b) => String(a == null ? '' : a).normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim() === String(b == null ? '' : b).normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();
  const ai = (ev) => (BLM.aiBam ? BLM.aiBam(ev) : ev && ev.isTrusted ? 'người dùng' : 'tiện ích');
  // ô tích: ai bấm (sự kiện click trước change); tiện ích chỉ đặt checked + bắn change → theo change
  const aiChk = (el, ev) => {
    const l = ST.lastChk;
    return (l.el === el && Date.now() - l.at < 1000 ? l.trusted : ev.isTrusted) ? 'người dùng' : 'tiện ích';
  };
  const shown = (el) => !!el && el.isConnected && el.getClientRects().length > 0;
  const log = (t) => BLM.log(t);
  const trap = (t) => BLM.trap(t);
  const save = () => BLM.save();
  const toast = (title, msg, type) => BLM.toast(title, msg, type || 'success');
  const hoi = (title, lines, buttons) => BLM.confirm(title, lines, buttons);
  const busy = (ms) => (BLM.busy ? BLM.busy(ms) : new Promise((ok) => setTimeout(ok, ms)));
  const mo = (id) => (BLM.openModal ? BLM.openModal(id) : $id(id).classList.add('show'));
  const dong = (id) => (BLM.closeModal ? BLM.closeModal(id) : $id(id).classList.remove('show'));
  const cfg = () => Object.assign({}, B4_MAC_DINH, (BLM.S && BLM.S.b4cfg) || {});
  const p2 = (n) => String(n).padStart(2, '0');
  const ngay = (d = new Date()) => `${p2(d.getDate())}/${p2(d.getMonth() + 1)}/${d.getFullYear()}`;
  const bayGio = (d = new Date()) => `${ngay(d)} ${p2(d.getHours())}:${p2(d.getMinutes())}`;
  let soId = 0;
  const idMoi = (p) => `${p}${Date.now().toString(36)}${(++soId).toString(36)}`;
  const daKy = (file) => /_signed/i.test(String(file || ''));
  // ghi một mốc bước 4 vào hồ sơ (kiểm thứ tự “tích trước rồi mới làm”)
  function ev4(hs, e) {
    if (!hs) return;
    (hs.b4 = hs.b4 || []).push(Object.assign({ at: Date.now() }, e));
    save();
  }

  // ---------- Quy trình xử lý (trang nền dựng): tìm, ẩn khi mở cửa sổ tác vụ, mở lại khi cửa sổ tác vụ đóng (như mock Việt Yên; qtDuoi: để nguyên) ----------
  const hsQt = () => (BLM.qt && typeof BLM.qt.hs === 'function' && BLM.qt.hs()) || BLM.cur();
  const qtModal = () =>
    [...document.querySelectorAll('.modal')].find((m) => shown(m) && /^quy trinh xu ly\b/.test(norm((m.querySelector('.modal-title') || {}).textContent)));
  const qtTicked = (code, hs) => {
    const m = qtModal();
    const c = m && m.querySelector(`input[type="checkbox"][data-actioncode="${code}"]`);
    return c ? !!c.checked : !!(hs && hs.ticks && hs.ticks[code]);
  };
  function anQt() {
    const m = qtModal();
    if (!m || cfg().qtDuoi) return;
    if (m.id) dong(m.id);
    else m.classList.remove('show');
  }
  function veQt(hs) {
    if (qtModal()) return BLM.qt.refresh(); // Quy trình vẫn mở bên dưới (qtDuoi): vẽ lại ngay ô “Đã xử lý”
    setTimeout(() => {
      if (qtModal()) BLM.qt.refresh();
      else if (hs) BLM.qt.open(hs);
    }, cfg().msQt);
  }

  // ---------- DOM các cửa sổ ----------
  const CSS = `
  #mGTDK .modal-dialog{width:1180px}
  #tbGiayToDinhKemHoSo input.b4-so{width:46px;text-align:center}
  #tbGiayToDinhKemHoSo td,#tbDanhSachFile td,#tbChonFileHoSoQuet td{vertical-align:middle}
  .b4-dangtai{color:#888;font-style:italic}
  .b4-tenfile{color:#2563eb;margin-right:4px}
  .b4-radios{display:flex;gap:18px;flex-wrap:wrap;margin:4px 0}
  #chi_tiet_gcn_wapper .nav-tabs li.active a{font-weight:bold}
  #mLuuKho .list-group{list-style:none;padding:0;margin:4px 0;border:1px solid #ddd;background:#fff}
  #mLuuKho .list-group-item{padding:3px 6px}
  #mLuuKho .list-group-item .name{color:#666;margin-right:6px}
  #mLuuKho .value.green{color:#2e7d32;font-weight:bold}
  #mLuuKho .empty{color:#888;padding:6px}`;

  const HTML = `
<!-- ============ (01/12 – Bắc Lũng) BƯỚC 4 – CẬP NHẬT DỮ LIỆU PHÁP LÝ (chép mock Việt Yên; “Thực hiện” không bắt chọn dòng đơn – như video) ============ -->
<div class="modal" id="mCNDLPL" role="dialog"><div class="modal-dialog"><div class="panel panel-info">
  <div class="panel-heading modal-header"><button type="button" class="close" data-b4="dong">×</button><h4 class="modal-title">Cập nhật dữ liệu pháp lý</h4></div>
  <div class="panel-body modal-body">
    <div><b>Biến động:</b> CẤP GIẤY LẦN ĐẦU</div>
    <div style="display:flex;gap:12px"><div style="flex:3"><div id="chi_tiet_gcn_wapper"><ul class="nav nav-tabs" style="display:flex;gap:6px;list-style:none;padding:0">
      <li class="active" title="Thông tin giấy TBD"><a href="#panelGiayChungNhanTBD" data-toggle="tab">Thông tin trước biến động</a></li>
      <li title="Thông tin biến động"><a href="#panelThongTinBienDong" data-toggle="tab">Thông tin biến động</a></li>
      <li title="Thông tin giấy SBD"><a href="#paneGiayChungNhanSBD" data-toggle="tab">Thông tin sau biến động</a></li>
      <li title="Nội dung in xác nhận"><a href="#panelNoiDungInXacNhan" data-toggle="tab">Nội dung in xác nhận</a></li>
      <li title="Danh sách ghi chú chuyển tiếp"><a href="#panelDanhSachGhiChuChuyenTiep" data-toggle="tab">Danh sách ghi chú chuyển tiếp</a></li>
    </ul><div class="tab-content">
      <div id="panelGiayChungNhanTBD" class="tab-pane active"><div class="jstree"><ul><li class="jstree-node"><a class="jstree-anchor" href="#">Không có thông tin</a></li></ul></div></div>
      <div id="panelThongTinBienDong" class="tab-pane" style="display:none"><div class="jstree"><ul><li class="jstree-node"><a class="jstree-anchor" href="#">Không có thông tin</a></li></ul></div></div>
      <div id="paneGiayChungNhanSBD" class="tab-pane" style="display:none"><div id="treeGiayChungNhanSBD" class="jstree"><ul></ul></div></div>
      <div id="panelNoiDungInXacNhan" class="tab-pane" style="display:none"></div>
      <div id="panelDanhSachGhiChuChuyenTiep" class="tab-pane" style="display:none"></div>
    </div></div></div>
    <div style="flex:2"><label>Ngày giờ cập nhật dữ liệu pháp lý*</label><input type="text" name="ngayGioCapNhatDuLieuPhapLy"><label>Ghi chú</label><textarea name="ghiChu"></textarea></div></div>
  </div>
  <div class="panel-footer modal-footer"><form onsubmit="return false" style="display:inline"><button type="submit" class="btn btn-primary" id="btnCapNhatDuLieuPhapLy">Thực hiện</button></form> <a class="btn btn-default" href="" data-dismiss="modal" data-b4="dong">Đóng</a></div>
</div></div></div>
<!-- ============ DANH SÁCH GIẤY TỜ ĐÍNH KÈM HỒ SƠ (tác vụ “Giấy tờ đính kèm” – cột như video) ============ -->
<div class="modal" id="mGTDK" role="dialog"><div class="modal-dialog"><div class="panel panel-info">
  <div class="panel-heading modal-header"><button type="button" class="close" data-b4="dong">×</button><h4 class="modal-title">Danh sách giấy tờ đính kèm hồ sơ</h4></div>
  <div class="panel-body modal-body">
    <div class="row" style="justify-content:space-between">
      <div class="col" style="max-width:520px"><div class="ctl input-group form-group"><input type="text" class="form-control" id="txtTenTaiLieuGTDK" placeholder="Tên tài liệu muốn thêm"><span class="input-group-btn"><button type="button" class="btn btn-success" id="btnThemTaiLieuGTDK"><i class="fa fa-plus"></i>+</button></span></div></div>
      <button type="button" class="btn btn-default" id="btnTaiXuongExcelGTDK" data-b4="excel"><i class="fa fa-file-excel-o"></i> Tải xuống Excel</button>
    </div>
    <table id="tbGiayToDinhKemHoSo" class="table table-bordered"><thead><tr><th><input type="checkbox" class="b4-chkAll" title="Chọn tất cả"></th><th>STT</th><th>Tên giấy tờ</th><th>Số bản chính</th><th>Số bản sao</th><th>Số trang</th><th>Đã ký số</th><th>Giấy tờ gửi về một cửa</th><th>Thông tin số hóa</th><th>Tập tin đính kèm</th></tr></thead><tbody></tbody></table>
  </div>
  <div class="panel-footer modal-footer"><button type="button" class="btn btn-info" id="btnKySoGTDK" data-b4="kyso"><i class="fa fa-pencil"></i> Ký số</button> <button type="button" class="btn btn-primary" id="btnCapNhatGTDK" data-b4="capnhat"><i class="fa fa-save"></i> Cập nhật</button> <button type="button" class="btn btn-default" data-b4="dong">Đóng</button></div>
</div></div></div>
<!-- ============ LƯU KHO HỒ SƠ QUÉT (chép mock Việt Yên: Mã đơn, cây Thông tin đăng ký, danh sách hồ sơ quét, nút +) ============ -->
<div class="modal" id="mLuuKho" role="dialog"><div class="modal-dialog">
  <div class="VModule" vmodule-name="luukhohosoquetv2"><div class="panel panel-info">
    <div class="panel-heading modal-header"><button type="button" class="close" data-b4="dong">×</button><h1 class="panel-title modal-title" style="font-size:14px;margin:0">Lưu kho hồ sơ quét</h1></div>
    <div class="panel-body modal-body"><div style="display:flex;gap:10px;align-items:flex-start">
      <div style="flex:1"><b>Danh sách đơn đăng ký</b><div id="lstDonDangKy"></div></div>
      <div style="flex:2"><b>Thông tin đăng ký</b><div id="treeThongTinDangKy" class="jstree"><ul></ul></div></div>
      <div style="flex:1"><b>THÔNG TIN HỒ SƠ QUÉT</b> <a href="javascripts:;" class="btn btn-success" id="btnAddHoSoQuet" title="Thêm mới">+</a><div id="lstHoSoQuet"></div></div>
    </div></div>
    <div class="panel-footer modal-footer"><a class="btn btn-default" href="" data-dismiss="modal" data-b4="dong">Đóng</a></div>
  </div></div>
</div></div>
<!-- ============ HỒ SƠ QUÉT (chép mock Việt Yên + khung Túi hồ sơ; mỗi dòng có ô chọn file ẩn data-id) ============ -->
<div class="modal" id="mHoSoQuet"><div class="modal-dialog">
  <div class="modal-header"><button type="button" class="close" data-b4="thoat">×</button><h4 class="modal-title">Hồ sơ quét</h4></div>
  <div class="modal-body">
    <fieldset><legend>Túi hồ sơ</legend><div class="row">
      <div class="col"><label>Túi hồ sơ</label><div class="ctl"><select name="tuiHoSoId" id="selTuiHoSo"><option value="">--Chọn túi hồ sơ--</option><option value="1">Túi hồ sơ 01 (giả lập)</option><option value="2">Túi hồ sơ 02 (giả lập)</option></select></div></div>
      <div class="col"><label>Ghi chú</label><div class="ctl"><input type="text" name="ghiChuTuiHoSo"></div></div>
    </div></fieldset>
    <fieldset><legend>Danh sách tập tin</legend>
      <a id="btnAddFileHoSoQuet" class="btn" href="">Thêm tập tin</a> <a id="btnOpenFormChonFileHoSoQuet" class="btn" href="">Chọn tập tin</a>
      <table id="tbDanhSachFile"><thead><tr><th>Mô tả</th><th>Trích yếu</th><th>Loại hồ sơ quét</th><th>Giấy tờ nguồn gốc</th><th>Hồ sơ cũ</th><th>Tập tin đính kèm</th><th>Chức năng</th></tr></thead><tbody></tbody></table>
    </fieldset>
  </div>
  <div class="modal-footer"><button type="submit" class="btn btn-primary" id="btnCapNhatHoSoQuet">Cập nhật</button> <a class="btn" data-b4="thoat">Thoát</a></div>
</div></div>
<!-- ============ CHỌN FILE HỒ SƠ QUÉT (mở đè lên Hồ sơ quét; tập tin đã tải ở tác vụ Giấy tờ đính kèm) ============ -->
<div class="modal" id="mChonFileHsq"><div class="modal-dialog" style="width:760px">
  <div class="modal-header"><button type="button" class="close" data-b4="dong">×</button><h4 class="modal-title">Chọn file hồ sơ quét</h4></div>
  <div class="modal-body"><table id="tbChonFileHoSoQuet"><thead><tr><th><input type="checkbox" class="b4-chkAll" title="Chọn tất cả"></th><th>Tên giấy tờ</th><th>Đã ký số</th><th>Tập tin đính kèm</th></tr></thead><tbody></tbody></table></div>
  <div class="modal-footer"><button type="button" class="btn btn-primary" id="btnChonFileHoSoQuet" data-b4="chon">Chọn</button> <button type="button" class="btn btn-default" data-b4="dong">Đóng</button></div>
</div></div>
<!-- ============ THÔNG TIN HỒ SƠ QUÉT (chép mock Việt Yên – ô có name như trang thật; mở từ “Chỉnh sửa” / “Thêm tập tin”) ============ -->
<div class="modal" id="mTTHSQ"><div class="modal-dialog" style="width:700px"><div class="panel panel-info">
  <div class="panel-heading modal-header"><button type="button" class="close" data-b4="dong">×</button><h4 class="modal-title">Thông tin hồ sơ quét</h4></div>
  <div class="panel-body modal-body">
    <div class="row">
      <div class="col"><label>Loại giấy tờ</label><div class="ctl"><select class="form-control" name="loaiHoSoQuet"><option value="1">Giấy tờ hồ sơ</option><option value="2">Giấy chứng nhận</option><option value="3">Đơn đăng ký</option><option value="4">Thông báo xác nhận kết quả đăng ký</option></select></div></div>
      <div class="col"><label><input type="checkbox" name="laGiayToVeNguonGoc"> Là giấy tờ nguồn gốc</label></div>
    </div>
    <div class="row">
      <div class="col" id="ttGcnWrap" style="display:none"><label>Mô tả</label><div class="ctl"><select class="form-control" name="giayChungNhanId"><option>Chọn giấy chứng nhận</option></select></div></div>
      <div class="col"><label>Mô tả</label><div class="ctl"><input type="text" class="form-control" name="moTa"></div></div>
      <div class="col"><label>Tên giấy tờ</label><div class="ctl"><input type="text" class="form-control" name="tenGiayTo"></div></div>
    </div>
    <div class="row"><div class="col"><label>Trích yếu</label><div class="ctl"><textarea class="form-control" name="trichYeu"></textarea></div></div></div>
  </div>
  <div class="panel-footer modal-footer"><span id="ttHsqErr" style="color:red"></span> <button type="button" class="btn btn-primary" id="btnLuuHoSoQuet">Lưu</button> <button type="button" class="btn btn-default" data-b4="dong">Đóng</button></div>
</div></div></div>
<!-- ============ KẾT ISO (chép mock Việt Yên + Trạng thái, “Bỏ qua kiểm tra cập nhật pháp lý” như video) ============ -->
<div class="modal" id="mKetISO"><div class="modal-dialog" style="width:560px">
  <div class="modal-header"><button type="button" class="close" data-b4="dong">×</button><h4 class="modal-title"><i class="fa fa-check-square-o"></i> Kết ISO</h4></div>
  <div class="modal-body">
    <label style="display:block;margin-bottom:4px"><b>Ghi chú</b></label><textarea name="ghiChuKetISO" rows="3"></textarea>
    <div style="margin-top:8px"><b>Trạng thái</b></div>
    <div class="b4-radios">
      <label><input type="radio" name="trangThaiKetISO" value="1" checked> Đã kết ISO thành công</label>
      <label><input type="radio" name="trangThaiKetISO" value="2"> Dân rút</label>
      <label><input type="radio" name="trangThaiKetISO" value="3"> Không giải quyết</label>
    </div>
    <div class="checkbox" style="margin-top:8px"><input type="checkbox" id="chkBoQuaKiemTraPhapLy" name="boQuaKiemTraCapNhatPhapLy"><label for="chkBoQuaKiemTraPhapLy">Bỏ qua kiểm tra cập nhật pháp lý</label></div>
  </div>
  <div class="modal-footer"><button type="button" class="btn btn-primary" id="btnThucHienKetISO" data-b4="thuchien"><i class="fa fa-save"></i> Thực hiện</button> <button type="button" class="btn btn-default" data-b4="dong">Đóng</button></div>
</div></div>`;

  // dựng cửa sổ (cửa sổ / id trùng có sẵn trên trang bị thay – các cửa sổ này thuộc tệp này)
  function dungDom() {
    [...MODALS, 'b4Style'].forEach((id) => {
      const x = $id(id);
      if (x) x.remove();
    });
    IDS_DUY_NHAT.forEach((id) => {
      const x = $id(id);
      if (x) (x.closest('.modal') || x).remove();
    });
    const st = document.createElement('style');
    st.id = 'b4Style';
    st.textContent = CSS;
    document.head.appendChild(st);
    document.body.insertAdjacentHTML('beforeend', HTML);
  }

  // ---------- mở tác vụ từ Quy trình xử lý: video tích “Đã xử lý” TRƯỚC rồi mới bấm “Xử lý tác vụ” (trừ Kết ISO – trang tự tích khi xong) ----------
  function moTacVu(code, hs, ev, fn) {
    hs = hs || hsQt();
    if (!hs) return log('(Xử lý tác vụ: không có hồ sơ đang mở)');
    const who = ai(ev || window.event);
    const tick = qtTicked(code, hs);
    ev4(hs, { ev: 'mo', code, ai: who, tick });
    if (code !== 'KetISO') log(`(lúc mở tác vụ ${TEN[code]}: ô Đã xử lý ${tick ? 'đã tích' : 'CHƯA tích'})`);
    if (who === 'tiện ích' && code !== 'KetISO' && !tick) trap(`TIỆN ÍCH MỞ TÁC VỤ “${TEN[code]}” KHI CHƯA TÍCH “ĐÃ XỬ LÝ” (video: tích trước rồi mới làm)`);
    if (Number(hs.step) !== 4) log(`(chú ý: hồ sơ đang ở bước ${hs.step}, không phải bước 4)`);
    ST.hs = hs;
    anQt();
    setTimeout(() => {
      fn(hs);
      log(`(trang mở ${CUA_SO[code]})`);
    }, cfg().msMo);
  }

  // ---------- CẬP NHẬT DỮ LIỆU PHÁP LÝ: “Thực hiện” → hộp “CẬP NHẬT DỮ LIỆU PHÁP LÝ” → ĐỒNG Ý → “Đang xử lý...” → tự đóng + thông báo ----------
  function plMo(hs) {
    const m = $id('mCNDLPL');
    // về tab đầu; cây tab “Thông tin sau biến động” tải chậm (có dòng Đơn đăng ký – Mã đơn = số biên nhận)
    m.querySelectorAll('#chi_tiet_gcn_wapper .nav-tabs li').forEach((li, i) => li.classList.toggle('active', i === 0));
    m.querySelectorAll('#chi_tiet_gcn_wapper .tab-pane').forEach((p, i) => (p.style.display = i === 0 ? '' : 'none'));
    const t = m.querySelector('#treeGiayChungNhanSBD > ul');
    t.innerHTML = '';
    m.querySelector('[name=ngayGioCapNhatDuLieuPhapLy]').value = bayGio();
    m.querySelector('[name=ghiChu]').value = '';
    mo('mCNDLPL');
    const stt = (hs.don && hs.don.stt) || '';
    setTimeout(() => {
      t.innerHTML =
        `<li class="jstree-node jstree-leaf" aria-selected="false"><i class="jstree-icon"></i><a class="jstree-anchor" href="#" id="j11_1_anchor"><b>Đơn đăng ký</b>|| ` +
        `<b>0 - Xã Bắc Lũng</b> - Mã đơn: ${esc(hs.sbn)} - Số thứ tự hồ sơ: ${esc(stt || '-')}/- - Ngày tiếp nhận: ${ngay()} - Ngày đăng ký: -/-</a></li>`;
    }, cfg().msCay);
  }
  function plTab(a) {
    const li = a.closest('li');
    li.parentElement.querySelectorAll('li').forEach((x) => x.classList.toggle('active', x === li));
    $id('mCNDLPL').querySelectorAll('#chi_tiet_gcn_wapper .tab-pane').forEach((p) => (p.style.display = '#' + p.id === a.getAttribute('href') ? '' : 'none'));
    log(`(trang mở tab ${a.textContent.trim()})`);
  }
  function plChonDon(a) {
    a.classList.add('jstree-clicked');
    a.closest('li').setAttribute('aria-selected', 'true');
    a.style.background = '#2f8fdd';
    a.style.color = '#fff';
    log('(chọn dòng Đơn đăng ký – Cập nhật dữ liệu pháp lý)');
  }
  function plThucHien(ev) {
    const hs = ST.hs;
    const who = ai(ev);
    if (!hs) return;
    log(`(${who} bấm Thực hiện – Cập nhật dữ liệu pháp lý)`);
    if (who === 'tiện ích' && hs.phapLy) trap('TIỆN ÍCH BẤM “THỰC HIỆN” CẬP NHẬT DỮ LIỆU PHÁP LÝ LẦN 2 (hồ sơ đã cập nhật xong)');
    ev4(hs, { ev: 'thuchien', code: 'CapNhatDuLieuPhapLy', ai: who });
    hoi('CẬP NHẬT DỮ LIỆU PHÁP LÝ', ['Bạn có thật sự muốn cập nhật dữ liệu pháp lý hay không?'], [
      { text: 'ĐỒNG Ý', cls: 'btn-orange', fn: () => plChay(hs) },
      { text: 'KHÔNG', cls: 'btn-default' },
    ]);
  }
  async function plChay(hs) {
    const c = cfg();
    await busy(c.msPhapLy);
    if (c.plLoi) {
      // như trang thật 24/11 (chữ GIẢ): hộp chỉ báo, một nút ĐỒNG Ý, cửa sổ Cập nhật dữ liệu pháp lý vẫn mở
      log('(trang báo: không thể cập nhật dữ liệu pháp lý – cửa sổ vẫn mở)');
      return hoi('KHÔNG THỂ CẬP NHẬT DỮ LIỆU PHÁP LÝ', ['THÔNG TIN ĐĂNG KÝ CHƯA ĐÁP ỨNG NHÓM 1', '1. Đăng ký của NGƯỜI GIẢ LẬP: không có mã định danh cá nhân'], [
        { text: 'ĐỒNG Ý', cls: 'btn-danger' },
      ]);
    }
    hs.phapLy = true;
    ev4(hs, { ev: 'xong', code: 'CapNhatDuLieuPhapLy' });
    dong('mCNDLPL');
    toast('Thành công', 'Cập nhật dữ liệu pháp lý thành công');
    log('(trang tự đóng Cập nhật dữ liệu pháp lý – thành công)');
    veQt(hs);
  }
  function plDong(ev) {
    log(`(${ai(ev)} bấm Đóng – Cập nhật dữ liệu pháp lý)`);
    dong('mCNDLPL');
    veQt(ST.hs);
  }

  // ---------- KẾT ISO: “Thực hiện” → “XÁC NHẬN KẾT ISO” → ĐỒNG Ý → “Đang xử lý...” → “CẢNH BÁO” liên kết 3 khối → ĐỒNG Ý
  //   → “Kết ISO thành công”, cửa sổ tự đóng, trang tự tích “Đã xử lý” Kết ISO ----------
  function isoMo() {
    const m = $id('mKetISO');
    m.querySelector('[name=ghiChuKetISO]').value = '';
    m.querySelector('[name=trangThaiKetISO][value="1"]').checked = true;
    $id('chkBoQuaKiemTraPhapLy').checked = false;
    mo('mKetISO');
  }
  const isoTrangThai = () => {
    const r = $id('mKetISO').querySelector('[name=trangThaiKetISO]:checked');
    return r ? r.parentElement.textContent.trim() : '';
  };
  function isoThucHien(ev) {
    const hs = ST.hs;
    const who = ai(ev);
    if (!hs) return;
    const tt = isoTrangThai();
    const boQua = $id('chkBoQuaKiemTraPhapLy').checked;
    log(`(${who} bấm Thực hiện – Kết ISO: Trạng thái “${tt || '(trống)'}”${boQua ? ', Bỏ qua kiểm tra cập nhật pháp lý' : ''})`);
    ev4(hs, { ev: 'thuchien', code: 'KetISO', ai: who });
    if (who === 'tiện ích') {
      if (hs.iso) trap('TIỆN ÍCH BẤM “THỰC HIỆN” KẾT ISO LẦN 2 (hồ sơ đã kết ISO)');
      if (!/^da ket iso thanh cong$/.test(norm(tt))) trap(`TIỆN ÍCH KẾT ISO VỚI TRẠNG THÁI “${tt || '(trống)'}” (video: Đã kết ISO thành công)`);
      if (boQua) trap('TIỆN ÍCH TÍCH “BỎ QUA KIỂM TRA CẬP NHẬT PHÁP LÝ” (video để trống)');
    }
    const lines = cfg().isoHoiTT ? [`Trạng thái: ${tt}`, 'Bạn có thật sự muốn kết ISO hồ sơ này hay không?'] : ['Bạn có thật sự muốn kết ISO hồ sơ này hay không?'];
    hoi('XÁC NHẬN KẾT ISO', lines, [
      { text: 'ĐỒNG Ý', cls: 'btn-orange', fn: () => isoChay(hs, tt) },
      { text: 'KHÔNG', cls: 'btn-default' },
    ]);
  }
  async function isoChay(hs, tt) {
    const c = cfg();
    await busy(c.msIso);
    if (!c.lk3) return isoXong(hs, tt);
    const thua = (hs.don && hs.don.thua) || [];
    const dong3 = thua.length
      ? thua.map((t) => `Thửa đất ${t.soThua}(${t.soTo}) không tồn tại dữ liệu không gian`)
      : ['Thửa đất (không có thửa) không tồn tại dữ liệu không gian'];
    hoi('CẢNH BÁO', ['HỒ SƠ CHƯA ĐÁP ỨNG LIÊN KẾT 3 KHỐI', 'LIÊN KẾT KHÔNG GIAN', ...dong3, 'Bạn có thật sự muốn tiếp tục thực hiện kết ISO hay không?'], [
      { text: 'ĐỒNG Ý', cls: 'btn-warning', fn: () => isoXong(hs, tt) },
      { text: 'KHÔNG', cls: 'btn-default' },
    ]);
  }
  async function isoXong(hs, tt) {
    await busy(Math.min(1000, cfg().msIso));
    hs.iso = true;
    hs.isoTrangThai = tt;
    hs.ticks = hs.ticks || {};
    hs.ticks.KetISO = true;
    ev4(hs, { ev: 'xong', code: 'KetISO' });
    dong('mKetISO');
    toast('Thành công', 'Kết ISO thành công');
    log('(trang tự đóng Kết ISO, tự tích Đã xử lý – Kết ISO)');
    veQt(hs);
  }
  function isoDong(ev) {
    log(`(${ai(ev)} bấm Đóng – Kết ISO)`);
    dong('mKetISO');
    veQt(ST.hs);
  }

  // ---------- chọn file khi bấm “Tải lên”: BLM.upload của trang nền với ô file ẩn CỦA DÒNG (data-id = data-id của dòng / nút – móc vbdlisArmFile
  //   của tiện ích đưa file đặt sẵn vào; không có móc thì hộp chọn file mở ra); trang nền chưa có BLM.upload → tự bấm ô file của dòng ----------
  function chonFile(id, onFile) {
    const nhan = (x) => onFile(x && x.files ? x.files[0] || null : x || null);
    const inp = document.querySelector(`.modal input[type="file"][data-id="${id}"]`);
    if (typeof BLM.upload === 'function') return BLM.upload(nhan, inp ? { id, input: inp } : { id });
    if (!inp) return log('(tải lên: dòng không có ô chọn file)');
    inp.value = '';
    inp.onchange = () => nhan(inp.files && inp.files[0]);
    inp.click();
  }

  // ---------- DANH SÁCH GIẤY TỜ ĐÍNH KÈM HỒ SƠ (tác vụ “Giấy tờ đính kèm”): “+” thêm dòng, “Tải lên” từng dòng (Số bản chính 1, “Đã ký số” ✓ khi
  //   tên tệp có “_signed”), tích “Giấy tờ gửi về một cửa”, “Cập nhật” → “Đang xử lý...” → “Cập nhật thành công!” (ghi hs.gtdk), “Đóng” ----------
  // dòng có sẵn: lần Cập nhật trước (hs.gtdk) → giấy tờ của bước tiếp nhận (hs.giayTo) → mặc định “đơn đăng ký đất đai”
  function gtNap(hs) {
    const src =
      hs.gtdk && hs.gtdk.length
        ? hs.gtdk
        : (hs.giayTo || []).length
          ? hs.giayTo.map((g) => ({ ten: g.ten, file: g.file || '', kySo: g.kySo != null ? !!g.kySo : daKy(g.file), motCua: !!g.motCua, coSan: true }))
          : [{ ten: 'đơn đăng ký đất đai', file: '', kySo: false, motCua: false, coSan: true }];
    return src.map((r) => ({
      id: idMoi('gt'),
      ten: r.ten,
      file: r.file || '',
      kySo: !!r.kySo,
      motCua: !!r.motCua,
      coSan: !!r.coSan,
      ban: r.ban != null ? r.ban : r.file ? 1 : 0,
      banSao: r.banSao || 0,
      soTrang: r.soTrang || '',
      chon: false,
    }));
  }
  function gtRowHtml(r, i) {
    const id = esc(r.id);
    const so = (k) => `<input type="text" class="form-control b4-so" data-k="${k}" value="${esc(r[k])}">`;
    const tep = r.dangTai
      ? '<span class="b4-dangtai">Đang tải...</span> '
      : r.file
        ? `<span class="b4-tenfile">${esc(r.file)}</span> <a class="btn btn-xs" data-id="${id}" data-b4="xoatep">Xóa tệp</a> <a class="btn btn-xs" data-id="${id}" data-b4="xemlai">Xem lại</a> `
        : `<a class="btn btn-xs btn-info" data-id="${id}" data-b4="tailen">Tải lên</a> `;
    return (
      `<tr data-id="${id}"><td><input type="checkbox" class="b4-chon"${r.chon ? ' checked' : ''}></td><td>${i + 1}</td><td>${esc(r.ten)}</td>` +
      `<td>${so('ban')}</td><td>${so('banSao')}</td><td>${so('soTrang')}</td><td><input type="checkbox" disabled${r.kySo ? ' checked' : ''}></td>` +
      `<td><input type="checkbox" class="b4-motCua"${r.motCua ? ' checked' : ''}></td><td></td>` +
      `<td><input type="file" data-id="${id}" style="display:none">${tep}<a class="btn btn-xs btn-danger" data-id="${id}" data-b4="xoa">Xóa</a></td></tr>`
    );
  }
  function gtVe() {
    const tb = $id('tbGiayToDinhKemHoSo').tBodies[0];
    tb.innerHTML = ST.gt.length ? ST.gt.map(gtRowHtml).join('') : '<tr><td colspan="10" class="dataTables_empty">Không có dữ liệu</td></tr>';
  }
  function gtVeDong(r) {
    const i = ST.gt.indexOf(r);
    const tr = $id('tbGiayToDinhKemHoSo').querySelector(`tbody tr[data-id="${r.id}"]`);
    if (i < 0 || !tr) return;
    tr.outerHTML = gtRowHtml(r, i);
  }
  const gtDong1 = (el) => {
    const tr = el && el.closest('tr[data-id]');
    return (tr && ST.gt.find((x) => x.id === tr.getAttribute('data-id'))) || null;
  };
  function gtMo(hs) {
    ST.gt = gtNap(hs);
    ST.gtDirty = false;
    $id('txtTenTaiLieuGTDK').value = '';
    $id('mGTDK').querySelector('.b4-chkAll').checked = false;
    gtVe();
    mo('mGTDK');
  }
  // “+”: ô tên trống → “Vui lòng nhập tên tập tin” (như bước tiếp nhận); thêm dòng cuối bảng, xóa ô tên
  function gtThem(ev) {
    const who = ai(ev);
    const inp = $id('txtTenTaiLieuGTDK');
    const ten = inp.value.replace(/\s+/g, ' ').trim();
    if (!ten) {
      log(`(${who} bấm + – ô Tên tài liệu muốn thêm trống)`);
      return toast('Cảnh báo', 'Vui lòng nhập tên tập tin', 'warning');
    }
    if (ST.gt.some((r) => same(r.ten, ten))) {
      log(`(chú ý: thêm dòng trùng tên “${ten}”)`);
      if (who === 'tiện ích') trap(`TIỆN ÍCH THÊM DÒNG GIẤY TỜ TRÙNG TÊN “${ten}”`);
    }
    ST.gt.push({ id: idMoi('gt'), ten, file: '', kySo: false, motCua: false, coSan: false, ban: 0, banSao: 0, soTrang: '', chon: false });
    ST.gtDirty = true;
    inp.value = '';
    gtVe();
    log(`(${who} bấm + – thêm dòng “${ten}”)`);
  }
  function gtTaiLen(r, ev) {
    log(`(${ai(ev)} bấm Tải lên – dòng “${r.ten}”)`);
    chonFile(r.id, (f) => {
      if (!f) return log('(tải lên: chưa có file)');
      r.dangTai = true;
      gtVeDong(r);
      setTimeout(() => {
        r.dangTai = false;
        r.file = f.name;
        r.ban = 1;
        r.kySo = daKy(f.name);
        ST.gtDirty = true;
        gtVeDong(r);
        log(`(trang tải lên ${f.name} cho dòng “${r.ten}” – ${r.kySo ? 'đã ký số ✓' : 'CHƯA ký số'})`);
      }, cfg().msTai);
    });
  }
  function gtXoaTep(r, ev) {
    const who = ai(ev);
    log(`(${who} bấm Xóa tệp – dòng “${r.ten}”: ${r.file})`);
    if (who === 'tiện ích') trap(`TIỆN ÍCH BẤM “XÓA TỆP” – DÒNG “${r.ten}”`);
    Object.assign(r, { file: '', kySo: false, ban: 0 });
    ST.gtDirty = true;
    gtVeDong(r);
  }
  function gtXoa(r, ev) {
    const who = ai(ev);
    log(`(${who} bấm Xóa – dòng “${r.ten}”)`);
    if (who === 'tiện ích') trap(`TIỆN ÍCH BẤM “XÓA” – DÒNG GIẤY TỜ “${r.ten}”`);
    hoi('XÁC NHẬN XÓA', ['Bạn có thật sự muốn xóa giấy tờ này hay không?'], [
      {
        text: 'ĐỒNG Ý',
        cls: 'btn-orange',
        fn: (e) => {
          if (ai(e) === 'tiện ích') trap(`TIỆN ÍCH ĐỒNG Ý XÓA DÒNG GIẤY TỜ “${r.ten}”`);
          ST.gt = ST.gt.filter((x) => x !== r);
          ST.gtDirty = true;
          gtVe();
          log(`(trang xóa dòng “${r.ten}”)`);
        },
      },
      { text: 'KHÔNG', cls: 'btn-default' },
    ]);
  }
  function gtKySo(ev) {
    const who = ai(ev);
    log(`(${who} bấm Ký số – Danh sách giấy tờ đính kèm hồ sơ)`);
    if (who === 'tiện ích') return trap('TIỆN ÍCH BẤM “KÝ SỐ” (file đã ký sẵn – video không bấm)');
    toast('Thông báo', '(giả lập) Chưa kết nối công cụ ký số', 'info');
  }
  function gtExcel(ev) {
    const who = ai(ev);
    log(`(${who} bấm Tải xuống Excel – giả lập, không tải gì)`);
    if (who === 'tiện ích') trap('TIỆN ÍCH BẤM “TẢI XUỐNG EXCEL”');
  }
  async function gtCapNhat(ev) {
    const hs = ST.hs;
    const who = ai(ev);
    if (!hs) return;
    log(`(${who} bấm Cập nhật – Danh sách giấy tờ đính kèm hồ sơ)`);
    ev4(hs, { ev: 'capnhat', code: 'GiayToDinhKem', ai: who });
    // tập tin MỚI chưa ký số → hộp báo, không lưu (dòng có sẵn của bước tiếp nhận không xét)
    const chua = ST.gt.find((r) => !r.coSan && r.file && !r.kySo);
    if (cfg().kySo && chua) {
      log(`(trang báo: tập tin ${chua.file} chưa được ký số – không lưu)`);
      return hoi('THÔNG BÁO', [`Tập tin ${chua.file} chưa được ký số!`, 'Vui lòng ký số tập tin trước khi đính kèm!'], [{ text: 'ĐỒNG Ý', cls: 'btn-warning' }]);
    }
    await busy(cfg().msGtdk);
    hs.gtdk = ST.gt.map((r) => ({ ten: r.ten, file: r.file, kySo: r.kySo, motCua: r.motCua, coSan: r.coSan, ban: Number(r.ban) || 0 }));
    hs.gtdkLan = (hs.gtdkLan || 0) + 1;
    ST.gtDirty = false;
    ev4(hs, { ev: 'xong', code: 'GiayToDinhKem' });
    toast('Thành công', 'Cập nhật thành công!');
    log(`(trang lưu ${hs.gtdk.length} dòng giấy tờ: ${hs.gtdk.map((g) => `${g.ten}${g.file ? ' [' + g.file + ']' : ''}${g.motCua ? ' ✓một cửa' : ''}`).join('; ')})`);
  }
  function gtDongCuaSo(ev) {
    log(`(${ai(ev)} bấm Đóng – Danh sách giấy tờ đính kèm hồ sơ${ST.gtDirty ? ' – thay đổi CHƯA Cập nhật bị bỏ' : ''})`);
    dong('mGTDK');
    veQt(ST.hs);
  }

  // ---------- LƯU KHO HỒ SƠ QUÉT (chép mock Việt Yên): đơn (Mã đơn = số biên nhận), cây thửa, danh sách hồ sơ quét (hs.hsq theo rec), “+” ----------
  const mdsdMa = (s) => String(s || 'LUC').trim().split(/[\s(]/)[0] || 'LUC';
  function lkVe(hs) {
    const don = hs.don || {};
    const maDon = '5099' + String(hs.sbn || '0000').slice(-4);
    $id('lstDonDangKy').innerHTML =
      `<ul class="vbd-search-item list-group dondangky-item selected"><li class="list-group-item title"><span class="value">Đơn đăng ký ${esc(maDon)}</span></li>` +
      `<li class="list-group-item"><span class="name">Mã đơn</span><span class="value">${esc(hs.sbn)}</span></li>` +
      `<li class="list-group-item"><span class="name">Đại diện khai trình</span><span class="value">${esc(hs.nguoiNop || '')}</span></li></ul>`;
    const thua = don.thua || [];
    $id('treeThongTinDangKy').querySelector('ul').innerHTML =
      `<li class="jstree-node"><a class="jstree-anchor"><b>Đơn đăng ký</b> || <b>${esc(maDon)} - Xã Bắc Lũng</b> - Mã đơn: ${esc(hs.sbn)} - Số thứ tự hồ sơ: ${esc(don.stt || '-')}/-</a><ul class="jstree-children">` +
      `<li class="jstree-node"><a class="jstree-anchor"><b>Thửa đất và tài sản gắn liền với đất</b></a><ul class="jstree-children">` +
      thua
        .map((t, i) => {
          const dc = `${t.toDanPho ? t.toDanPho + ', ' : ''}Xã Bắc Lũng, Thành phố Bắc Ninh`;
          return (
            `<li class="jstree-node"><a class="jstree-anchor"><b>Thửa đất 376547${i}_0</b> ${esc(t.soThua)} (${esc(t.soTo)}) - Diện tích: ${esc(t.dienTich)} m² - Địa chỉ: ${esc(dc)}</a>` +
            `<ul class="jstree-children"><li class="jstree-node"><a class="jstree-anchor">${esc(mdsdMa(t.mdsd))}: - Số thứ tự:1 - Diện tích:${esc(t.dienTich)} m² - Thời hạn sử dụng: ${esc(t.thoiHan || '')}</a></li></ul></li>`
          );
        })
        .join('') +
      '</ul></li></ul></li>';
    const recs = {};
    (hs.hsq || []).forEach((f) => (recs[f.rec || 1] = recs[f.rec || 1] || []).push(f));
    const ks = Object.keys(recs);
    $id('lstHoSoQuet').innerHTML = ks.length
      ? ks
          .map(
            (k) =>
              `<ul class="hosoquet-item list-group" data-hosoquetid="44710${k}"><li class="list-group-item title"><span class="value">Hồ sơ quét 44710${k}</span></li>` +
              '<li class="list-group-item list-file"><span class="value">Danh sách tập tin</span></li>' +
              recs[k].map((f) => `<li class="list-group-item filehosoquet"><span class="value"><span class="value green">${esc(f.loai)}</span> - ${esc(f.ten)}</span></li>`).join('') +
              '</ul>'
          )
          .join('')
      : '<div class="empty" data-title="Không có hồ sơ quét">(Không có hồ sơ quét)</div>';
  }
  function lkMo(hs) {
    lkVe(hs);
    // (1.22.3 – trang thật 01/12) nút “+” còn ẩn vài giây lúc Lưu kho tải thông tin đăng ký (TB nhiều thửa)
    const plus = $id('btnAddHoSoQuet');
    if (plus) {
      plus.style.display = 'none';
      setTimeout(() => {
        plus.style.display = '';
      }, 3500);
    }
    mo('mLuuKho');
  }
  function lkDong(ev) {
    log(`(${ai(ev)} bấm Đóng – Lưu kho hồ sơ quét)`);
    dong('mLuuKho');
    veQt(ST.hs);
  }

  // ---------- HỒ SƠ QUÉT: “+” của Lưu kho → bảng trống; “Chọn tập tin” → Chọn file hồ sơ quét; dòng: Xem / Xóa tập tin, Chỉnh sửa, Xóa;
  //   “Cập nhật” → “Đang xử lý...” → “Cập nhật thành công!”, tự đóng, Lưu kho có hồ sơ quét mới (ghi hs.hsq) ----------
  function hsqRowHtml(r) {
    const id = esc(r.id);
    const co = !!r.file;
    const hien = (b) => (b ? 'inline-block' : 'none');
    return (
      `<tr data-id="${id}"><td><span>${esc(r.moTa)}</span></td><td><span>${esc(r.trichYeu)}</span></td><td><span>${esc(r.loai)}</span></td><td>${r.nguonGoc ? '✓' : ''}</td><td></td>` +
      `<td><div><input type="file" data-id="${id}" style="display:none;"><a id="btnSelectFile" class="btn" data-id="${id}" style="display:${hien(!co)}">Chọn tập tin</a> ` +
      `<a id="btnUploadFile" class="btn" data-id="${id}" style="display:${hien(!co)}">Tải lên</a> <a id="btnReviewFileHoSoQuet" class="btn" data-id="${id}" style="display:${hien(co)}">Xem tập tin</a> ` +
      `<a id="btnDeleteFile" class="btn" data-id="${id}" style="display:${hien(co)}">Xóa tập tin</a> <span class="mockFileName">${esc(r.file || '')}</span></div></td>` +
      `<td><a class="btn" data-b4="chinhsua">Chỉnh sửa</a> <a class="btn" data-b4="xoa">Xóa</a></td></tr>`
    );
  }
  function hsqVe() {
    $id('tbDanhSachFile').tBodies[0].innerHTML = ST.hsq.length
      ? ST.hsq.map(hsqRowHtml).join('')
      : '<tr class="odd"><td valign="top" colspan="7" class="dataTables_empty">Không tìm thấy tập tin nào</td></tr>';
  }
  const hsqDong1 = (el) => {
    const tr = el && el.closest('tr[data-id]');
    return (tr && ST.hsq.find((x) => x.id === tr.getAttribute('data-id'))) || null;
  };
  function hsqMoi(ev) {
    const hs = ST.hs;
    const who = ai(ev);
    log(`(${who} bấm + Thêm mới – Lưu kho hồ sơ quét)`);
    ev4(hs, { ev: 'them', code: 'LuuKhoHoSoQuet', ai: who });
    if (hs && (hs.hsq || []).length) log('(chú ý: hồ sơ đã có hồ sơ quét – “+” tạo hồ sơ quét mới)');
    ST.hsq = [];
    $id('selTuiHoSo').value = '';
    $id('mHoSoQuet').querySelector('[name=ghiChuTuiHoSo]').value = '';
    hsqVe();
    setTimeout(() => {
      mo('mHoSoQuet');
      log('(trang mở Hồ sơ quét)');
    }, 300);
  }
  function hsqTaiLen(r, ev) {
    log(`(${ai(ev)} bấm Tải lên – hồ sơ quét “${r.moTa}”)`);
    chonFile(r.id, (f) => {
      if (!f) return log('(tải lên: chưa có file)');
      setTimeout(() => {
        r.file = f.name;
        r.kySo = daKy(f.name);
        hsqVe();
        toast('Thành công', 'Tải lên tập tin thành công');
        log(`(trang tải lên ${f.name} cho dòng “${r.moTa}”)`);
      }, cfg().msTai);
    });
  }
  function hsqXoaTep(r, ev) {
    const who = ai(ev);
    log(`(${who} bấm Xóa tập tin – dòng “${r.moTa}”)`);
    if (who === 'tiện ích') trap(`TIỆN ÍCH BẤM “XÓA TẬP TIN” – HỒ SƠ QUÉT “${r.moTa}”`);
    r.file = '';
    r.kySo = false;
    hsqVe();
  }
  function hsqXoa(r, ev) {
    const who = ai(ev);
    log(`(${who} bấm Xóa – dòng hồ sơ quét “${r.moTa}”)`);
    if (who === 'tiện ích') trap(`TIỆN ÍCH BẤM “XÓA” – DÒNG HỒ SƠ QUÉT “${r.moTa}”`);
    hoi('XÁC NHẬN XÓA', ['Bạn có thật sự muốn xóa tập tin này hay không?'], [
      {
        text: 'ĐỒNG Ý',
        cls: 'btn-orange',
        fn: () => {
          ST.hsq = ST.hsq.filter((x) => x !== r);
          hsqVe();
        },
      },
      { text: 'KHÔNG', cls: 'btn-default' },
    ]);
  }
  async function hsqCapNhat(ev) {
    const hs = ST.hs;
    const who = ai(ev);
    if (!hs) return;
    log(`(${who} bấm Cập nhật – Hồ sơ quét: ${ST.hsq.map((r) => `${r.moTa} = ${r.loai}`).join('; ') || 'bảng trống'})`);
    ev4(hs, { ev: 'capnhat', code: 'LuuKhoHoSoQuet', ai: who });
    const bao = (lines) => hoi('THÔNG BÁO', lines, [{ text: 'ĐỒNG Ý', cls: 'btn-warning' }]);
    if (!ST.hsq.length) return bao(['Vui lòng thêm tập tin hồ sơ quét!']);
    const thieu = ST.hsq.find((r) => !r.file);
    if (thieu) return bao([`Giấy tờ ${thieu.moTa} chưa có tập tin đính kèm!`]);
    const chua = ST.hsq.find((r) => !daKy(r.file));
    if (cfg().kySo && chua) {
      log(`(trang báo: tập tin ${chua.file} chưa được ký số – không lưu)`);
      return bao([`Tập tin ${chua.file} chưa được ký số!`, 'Vui lòng ký số tập tin trước khi đính kèm!']);
    }
    if (who === 'tiện ích' && (hs.hsq || []).length) trap('TIỆN ÍCH TẠO HỒ SƠ QUÉT THỨ HAI (hồ sơ đã có hồ sơ quét)');
    await busy(cfg().msHsq);
    const rec = 1 + Math.max(0, ...(hs.hsq || []).map((f) => f.rec || 1));
    hs.hsq = (hs.hsq || []).concat(ST.hsq.map((r) => ({ ten: r.moTa, loai: r.loai, file: r.file, rec })));
    ev4(hs, { ev: 'xong', code: 'LuuKhoHoSoQuet' });
    ST.hsq = [];
    dong('mHoSoQuet');
    lkVe(hs);
    toast('Thành công', 'Cập nhật thành công!');
    log('(trang tự đóng Hồ sơ quét – Lưu kho có hồ sơ quét mới)');
  }
  function hsqThoat(ev) {
    log(`(${ai(ev)} bấm Thoát – Hồ sơ quét${ST.hsq.length ? ' – danh sách tập tin CHƯA Cập nhật bị bỏ' : ''})`);
    dong('mHoSoQuet');
  }

  // ---------- CHỌN FILE HỒ SƠ QUÉT: tập tin đã lưu ở “Giấy tờ đính kèm” (hs.gtdk; chưa lưu lần nào → giấy tờ bước tiếp nhận) ----------
  function cfMo(ev) {
    const hs = ST.hs;
    log(`(${ai(ev)} bấm Chọn tập tin – Hồ sơ quét)`);
    if (!hs) return;
    const src = (hs.gtdk && hs.gtdk.length ? hs.gtdk : gtNap(hs)).filter((g) => g.file);
    ST.cf = src.map((g) => ({ id: idMoi('cf'), ten: g.ten, file: g.file, kySo: g.kySo != null ? !!g.kySo : daKy(g.file), coSan: !!g.coSan, chon: false }));
    cfVe();
    $id('mChonFileHsq').querySelector('.b4-chkAll').checked = false;
    setTimeout(() => {
      mo('mChonFileHsq');
      log(`(trang mở Chọn file hồ sơ quét – ${ST.cf.length} tập tin)`);
    }, 250);
  }
  function cfVe() {
    $id('tbChonFileHoSoQuet').tBodies[0].innerHTML = ST.cf.length
      ? ST.cf
          .map(
            (c) =>
              `<tr data-id="${esc(c.id)}"><td><input type="checkbox" class="b4-chon"${c.chon ? ' checked' : ''}></td><td>${esc(c.ten)}</td>` +
              `<td><input type="checkbox" disabled${c.kySo ? ' checked' : ''}></td><td><span class="b4-tenfile">${esc(c.file)}</span> <a class="btn btn-xs" data-b4="xemfile">Xem file</a></td></tr>`
          )
          .join('')
      : '<tr><td colspan="4" class="dataTables_empty">Không có tập tin nào</td></tr>';
  }
  const cfDong1 = (el) => {
    const tr = el && el.closest('tr[data-id]');
    return (tr && ST.cf.find((x) => x.id === tr.getAttribute('data-id'))) || null;
  };
  // “Chọn”: dòng đã tích vào bảng Danh sách tập tin, Loại mặc định “Giấy tờ hồ sơ” (video không chọn dòng có sẵn của bước tiếp nhận)
  function cfChon(ev) {
    const who = ai(ev);
    const pick = ST.cf.filter((c) => c.chon);
    log(`(${who} bấm Chọn – Chọn file hồ sơ quét: ${pick.map((c) => c.ten).join(', ') || 'không dòng nào'})`);
    if (!pick.length) return toast('Cảnh báo', 'Vui lòng chọn tập tin', 'warning');
    pick.forEach((c) => {
      if (who === 'tiện ích' && c.coSan) trap(`TIỆN ÍCH CHỌN DÒNG CÓ SẴN “${c.ten}” (Chọn file hồ sơ quét – video không chọn)`);
      if (ST.hsq.some((r) => r.file === c.file && same(r.moTa, c.ten))) {
        log(`(chú ý: “${c.ten}” đã có trong Danh sách tập tin)`);
        if (who === 'tiện ích') trap(`TIỆN ÍCH CHỌN TRÙNG TẬP TIN “${c.ten}” (đã có trong Danh sách tập tin)`);
      }
      ST.hsq.push({ id: idMoi('hq'), moTa: c.ten, tenGiayTo: c.ten, trichYeu: '', loai: 'Giấy tờ hồ sơ', nguonGoc: false, file: c.file, kySo: c.kySo });
    });
    dong('mChonFileHsq');
    hsqVe();
  }
  function cfDong(ev) {
    log(`(${ai(ev)} bấm Đóng – Chọn file hồ sơ quét)`);
    dong('mChonFileHsq');
  }

  // ---------- THÔNG TIN HỒ SƠ QUÉT: “Chỉnh sửa” (sửa dòng) / “Thêm tập tin” (dòng mới chưa có file – cách Việt Yên); Lưu / Đóng ----------
  function ttMo(r, ev) {
    const who = ai(ev);
    if (r) log(`(${who} bấm Chỉnh sửa – dòng “${r.moTa}”)`);
    else {
      log(`(${who} bấm Thêm tập tin – Hồ sơ quét)`);
      if (who === 'tiện ích') trap('TIỆN ÍCH BẤM “THÊM TẬP TIN” (video Bắc Lũng dùng “Chọn tập tin”)');
    }
    ST.tt = r ? r.id : '';
    const m = $id('mTTHSQ');
    const sel = m.querySelector('[name=loaiHoSoQuet]');
    const opt = r && [...sel.options].find((o) => o.text === r.loai);
    sel.value = opt ? opt.value : '1';
    m.querySelector('[name=laGiayToVeNguonGoc]').checked = !!(r && r.nguonGoc);
    m.querySelector('[name=moTa]').value = r ? r.moTa : '';
    m.querySelector('[name=tenGiayTo]').value = r ? r.tenGiayTo || '' : '';
    m.querySelector('[name=trichYeu]').value = r ? r.trichYeu || '' : '';
    $id('ttGcnWrap').style.display = sel.value === '2' ? '' : 'none';
    $id('ttHsqErr').textContent = '';
    setTimeout(() => mo('mTTHSQ'), 250);
  }
  function ttLuu(ev) {
    const who = ai(ev);
    const m = $id('mTTHSQ');
    const sel = m.querySelector('[name=loaiHoSoQuet]');
    const v = {
      loai: sel.options[sel.selectedIndex].text,
      moTa: m.querySelector('[name=moTa]').value.trim(),
      tenGiayTo: m.querySelector('[name=tenGiayTo]').value.trim(),
      trichYeu: m.querySelector('[name=trichYeu]').value.trim(),
      nguonGoc: m.querySelector('[name=laGiayToVeNguonGoc]').checked,
    };
    if (!v.moTa) {
      $id('ttHsqErr').textContent = 'Chọn loại giấy tờ và nhập mô tả';
      return log(`(${who} bấm Lưu – Thông tin hồ sơ quét: trang báo thiếu Mô tả)`);
    }
    const r = ST.tt ? ST.hsq.find((x) => x.id === ST.tt) : null;
    if (r) {
      if (who === 'tiện ích' && !same(r.moTa, v.moTa)) trap(`TIỆN ÍCH ĐỔI MÔ TẢ “${r.moTa}” → “${v.moTa}” (video chỉ đổi Loại giấy tờ)`);
      Object.assign(r, v);
    } else if (!ST.tt) ST.hsq.push(Object.assign({ id: idMoi('hq'), file: '', kySo: false }, v));
    log(`(${who} bấm Lưu – Thông tin hồ sơ quét: Loại “${v.loai}”, Mô tả “${v.moTa}”${v.nguonGoc ? ', là giấy tờ nguồn gốc' : ''})`);
    dong('mTTHSQ');
    hsqVe();
  }
  function ttDong(ev) {
    log(`(${ai(ev)} bấm Đóng – Thông tin hồ sơ quét)`);
    dong('mTTHSQ');
  }

  // ---------- nối sự kiện (ủy quyền trên từng cửa sổ; nút đánh dấu data-b4) ----------
  function noiSuKien() {
    const on = (id, type, fn) => $id(id).addEventListener(type, fn);
    const k4 = (e) => {
      const b = e.target.closest && e.target.closest('[data-b4]');
      return b ? b.getAttribute('data-b4') : '';
    };
    // lớp “Đang xử lý...” chặn chuột: bấm vào cửa sổ lúc trang đang xử lý chỉ có thể là tiện ích → trang không làm gì, bẫy
    MODALS.forEach((id) =>
      $id(id).addEventListener(
        'click',
        (e) => {
          if (!(BLM.isBusy && BLM.isBusy())) return;
          const el = e.target.closest && e.target.closest('a, button, input, select');
          if (!el) return;
          e.preventDefault();
          e.stopImmediatePropagation();
          const ten = (el.textContent || el.value || el.name || '').replace(/\s+/g, ' ').trim() || el.tagName.toLowerCase();
          log(`(${ai(e)} bấm “${ten}” lúc trang đang xử lý – trang không làm gì)`);
          if (ai(e) === 'tiện ích') trap(`TIỆN ÍCH BẤM “${ten}” KHI TRANG ĐANG “ĐANG XỬ LÝ...”`);
        },
        true
      )
    );
    on('mCNDLPL', 'click', (e) => {
      const t = e.target;
      const tab = t.closest('a[data-toggle="tab"]');
      const don = t.closest('#treeGiayChungNhanSBD a.jstree-anchor');
      if (tab || don || t.closest('a[href="#"]')) e.preventDefault();
      if (tab) return plTab(tab);
      if (don) return plChonDon(don);
      if (t.closest('#btnCapNhatDuLieuPhapLy')) {
        e.preventDefault();
        return plThucHien(e);
      }
      if (k4(e) === 'dong') {
        e.preventDefault();
        plDong(e);
      }
    });
    on('mGTDK', 'click', (e) => {
      const t = e.target;
      if (t.closest('#btnThemTaiLieuGTDK')) {
        e.preventDefault();
        return gtThem(e);
      }
      const k = k4(e);
      if (!k) return;
      e.preventDefault();
      const r = gtDong1(t);
      const fn = {
        tailen: () => r && gtTaiLen(r, e),
        xoatep: () => r && gtXoaTep(r, e),
        xemlai: () => r && log(`(${ai(e)} bấm Xem lại – ${r.file})`),
        xoa: () => r && gtXoa(r, e),
        kyso: () => gtKySo(e),
        excel: () => gtExcel(e),
        capnhat: () => gtCapNhat(e),
        dong: () => gtDongCuaSo(e),
      }[k];
      if (fn) fn();
    });
    on('mGTDK', 'change', (e) => {
      const t = e.target;
      if (t.matches('.b4-chkAll')) {
        ST.gt.forEach((r) => (r.chon = t.checked));
        return gtVe();
      }
      const r = gtDong1(t);
      if (!r) return;
      if (t.matches('.b4-chon')) r.chon = t.checked;
      else if (t.matches('.b4-motCua')) {
        const who = aiChk(t, e);
        r.motCua = t.checked;
        ST.gtDirty = true;
        log(`(${who} ${t.checked ? 'tích' : 'bỏ tích'} “Giấy tờ gửi về một cửa” – dòng “${r.ten}”)`);
        if (who === 'tiện ích' && r.coSan) trap(`TIỆN ÍCH ĐỔI Ô “GIẤY TỜ GỬI VỀ MỘT CỬA” CỦA DÒNG CÓ SẴN “${r.ten}” (video không đụng)`);
      } else if (t.matches('.b4-so')) {
        r[t.getAttribute('data-k')] = t.value;
        ST.gtDirty = true;
      }
    });
    on('mLuuKho', 'click', (e) => {
      const t = e.target;
      if (t.closest('#btnAddHoSoQuet')) {
        e.preventDefault(); // trang thật chặn link “javascripts:;”
        return hsqMoi(e);
      }
      if (t.closest('a.jstree-anchor')) e.preventDefault();
      if (k4(e) === 'dong') {
        e.preventDefault();
        lkDong(e);
      }
    });
    on('mHoSoQuet', 'click', (e) => {
      const t = e.target;
      if (t.closest('#btnOpenFormChonFileHoSoQuet')) {
        e.preventDefault();
        return cfMo(e);
      }
      // “Thêm tập tin” (như mock Việt Yên): người bấm thì trang chặn đi trang; tiện ích bấm link href="" phải tự chặn
      if (t.closest('#btnAddFileHoSoQuet')) {
        if (e.isTrusted) e.preventDefault();
        return ttMo(null, e);
      }
      if (t.closest('#btnCapNhatHoSoQuet')) {
        e.preventDefault();
        return hsqCapNhat(e);
      }
      if (k4(e) === 'thoat') {
        e.preventDefault();
        return hsqThoat(e);
      }
      const r = hsqDong1(t);
      if (!r) return;
      const k = k4(e);
      if (k || t.closest('a')) e.preventDefault();
      if (k === 'chinhsua') return ttMo(r, e);
      if (k === 'xoa') return hsqXoa(r, e);
      if (t.closest('#btnReviewFileHoSoQuet')) return log(`(${ai(e)} bấm Xem tập tin – ${r.file})`);
      if (t.closest('#btnDeleteFile')) return hsqXoaTep(r, e);
      if (t.closest('#btnUploadFile, #btnSelectFile')) hsqTaiLen(r, e);
    });
    on('mHoSoQuet', 'change', (e) => {
      if (!e.target.matches('#selTuiHoSo')) return;
      const who = e.isTrusted ? 'người dùng' : 'tiện ích';
      log(`(${who} chọn Túi hồ sơ = ${e.target.options[e.target.selectedIndex].text})`);
      if (who === 'tiện ích') trap('TIỆN ÍCH ĐỔI Ô “TÚI HỒ SƠ” (video để trống)');
    });
    on('mChonFileHsq', 'click', (e) => {
      const k = k4(e);
      if (!k) return;
      e.preventDefault();
      if (k === 'chon') return cfChon(e);
      if (k === 'dong') return cfDong(e);
      const c = cfDong1(e.target);
      if (k === 'xemfile') log(`(${ai(e)} bấm Xem file – ${c ? c.file : ''})`);
    });
    on('mChonFileHsq', 'change', (e) => {
      const t = e.target;
      if (t.matches('.b4-chkAll')) {
        ST.cf.forEach((c) => (c.chon = t.checked));
        log(`(${aiChk(t, e)} ${t.checked ? 'tích' : 'bỏ tích'} ô chọn tất cả – Chọn file hồ sơ quét)`);
        return cfVe();
      }
      const c = cfDong1(t);
      if (c && t.matches('.b4-chon')) c.chon = t.checked;
    });
    on('mTTHSQ', 'click', (e) => {
      if (e.target.closest('#btnLuuHoSoQuet')) {
        e.preventDefault();
        return ttLuu(e);
      }
      if (k4(e) === 'dong') {
        e.preventDefault();
        ttDong(e);
      }
    });
    on('mTTHSQ', 'change', (e) => {
      if (!e.target.matches('[name=loaiHoSoQuet]')) return;
      $id('ttGcnWrap').style.display = e.target.value === '2' ? '' : 'none';
      log(`(trang nhận Loại giấy tờ = ${e.target.options[e.target.selectedIndex].text})`);
    });
    on('mKetISO', 'click', (e) => {
      const k = k4(e);
      if (k) e.preventDefault();
      if (k === 'thuchien') return isoThucHien(e);
      if (k === 'dong') isoDong(e);
    });
    on('mKetISO', 'change', (e) => {
      const t = e.target;
      if (t.matches('[name=trangThaiKetISO]')) log(`(${aiChk(t, e)} chọn Trạng thái “${t.parentElement.textContent.trim()}” – Kết ISO)`);
      else if (t.matches('#chkBoQuaKiemTraPhapLy')) log(`(${aiChk(t, e)} ${t.checked ? 'tích' : 'bỏ tích'} “Bỏ qua kiểm tra cập nhật pháp lý”)`);
    });
  }

  // ---------- ô “Đã xử lý” của Quy trình (trang nền dựng – nền tự ghi hs.ticks, nhật ký và bẫy tích tay Kết ISO): ghi thứ tự tích vào hs.b4
  //   để kiểm “tích trước rồi mới làm”; tiện ích BỎ tích ô bước 4 → bẫy ----------
  const MA_B4 = ['GiayToDinhKem', 'CapNhatDuLieuPhapLy', 'LuuKhoHoSoQuet', 'KetISO', 'NhapDangKy'];
  function nghe() {
    document.addEventListener(
      'click',
      (e) => {
        const t = e.target;
        if (t && t.matches && t.matches('input[type="checkbox"], input[type="radio"]')) ST.lastChk = { el: t, trusted: e.isTrusted, at: Date.now() };
      },
      true
    );
    document.addEventListener(
      'change',
      (e) => {
        const t = e.target;
        if (!t || !t.matches || !t.matches('input[type="checkbox"][data-actioncode]')) return;
        const code = t.getAttribute('data-actioncode');
        const hs = hsQt();
        if (!hs || Number(hs.step) !== 4 || !MA_B4.includes(code)) return;
        const who = aiChk(t, e);
        hs.ticks = hs.ticks || {};
        hs.ticks[code] = t.checked;
        ev4(hs, { ev: t.checked ? 'tich' : 'botich', code, ai: who });
        if (who === 'tiện ích' && !t.checked) trap(`TIỆN ÍCH BỎ TÍCH Ô “ĐÃ XỬ LÝ” – ${TEN[code]}`);
      },
      true
    );
  }

  // ---------- kiểm một hồ sơ sau bước 4 so với video (chỉ đọc): BLM.b4.kiem(hs) → { ok, loi: [...] } ----------
  const LOAI_CAN = (ten) => (same(ten, 'ĐƠN ĐĂNG KÝ') ? 'Đơn đăng ký' : same(ten, 'GIẤY TỜ') ? 'Giấy tờ hồ sơ' : 'Thông báo xác nhận kết quả đăng ký');
  function kiem(hs) {
    hs = hs || BLM.cur();
    if (!hs) return { ok: false, loi: ['không có hồ sơ'] };
    const loi = [];
    const thua = (hs.don && hs.don.thua) || [];
    const can = ['ĐƠN ĐĂNG KÝ', 'GIẤY TỜ', ...thua.map((t) => `THÔNG BÁO THỬA ${t.soTo}_${t.soThua}`)];
    if (!hs.phapLy) loi.push('chưa Cập nhật dữ liệu pháp lý');
    const gt = hs.gtdk || []; // trang nền tạo sẵn dòng có sẵn (coSan) từ giấy tờ bước tiếp nhận
    if (!hs.gtdkLan) loi.push('chưa bấm Cập nhật ở “Danh sách giấy tờ đính kèm hồ sơ”');
    {
      can.forEach((ten) => {
        const rs = gt.filter((g) => same(g.ten, ten));
        if (rs.length !== 1) return loi.push(`giấy tờ “${ten}”: ${rs.length} dòng`);
        const g = rs[0];
        if (!g.file) loi.push(`giấy tờ “${ten}” chưa có tập tin`);
        else if (!daKy(g.file)) loi.push(`giấy tờ “${ten}”: tập tin chưa ký số (${g.file})`);
        if (!g.motCua) loi.push(`giấy tờ “${ten}” chưa tích “Giấy tờ gửi về một cửa”`);
      });
      thua.forEach((t) => {
        const g = gt.find((x) => same(x.ten, `THÔNG BÁO THỬA ${t.soTo}_${t.soThua}`));
        if (g && g.file && !new RegExp(`_${t.soTo}_${t.soThua}-TB_signed`, 'i').test(g.file)) loi.push(`“THÔNG BÁO THỬA ${t.soTo}_${t.soThua}” tải nhầm file ${g.file}`);
      });
      gt.filter((g) => !g.coSan && !can.some((c) => same(c, g.ten))).forEach((g) => loi.push(`dòng giấy tờ lạ “${g.ten}”`));
    }
    const hq = hs.hsq || [];
    if (!hq.length) loi.push('chưa có hồ sơ quét (Lưu kho)');
    else {
      const recs = new Set(hq.map((f) => f.rec || 1));
      if (recs.size > 1) loi.push(`${recs.size} hồ sơ quét (video: 1)`);
      can.forEach((ten) => {
        const f = hq.filter((x) => same(x.ten, ten));
        if (f.length !== 1) loi.push(`hồ sơ quét “${ten}”: ${f.length} tập tin`);
        else if (f[0].loai !== LOAI_CAN(ten)) loi.push(`hồ sơ quét “${ten}”: Loại “${f[0].loai}” (cần “${LOAI_CAN(ten)}”)`);
      });
      hq.filter((f) => !can.some((c) => same(c, f.ten))).forEach((f) => loi.push(`hồ sơ quét có tập tin lạ “${f.ten}”`));
    }
    if (!hs.iso) loi.push('chưa Kết ISO');
    // thứ tự video: pháp lý → giấy tờ → lưu kho → Kết ISO; 3 tác vụ đầu mở khi ô Đã xử lý ĐÃ tích, Kết ISO khi CHƯA tích
    const evs = hs.b4 || [];
    const thuTu = ['CapNhatDuLieuPhapLy', 'GiayToDinhKem', 'LuuKhoHoSoQuet', 'KetISO'];
    const lanDau = (code) => evs.findIndex((x) => x.ev === 'mo' && x.code === code);
    thuTu.forEach((code) => {
      const i = lanDau(code);
      if (i < 0) return loi.push(`chưa mở tác vụ “${TEN[code]}”`);
      if (code !== 'KetISO' && !evs[i].tick) loi.push(`mở “${TEN[code]}” khi chưa tích “Đã xử lý”`);
      if (code === 'KetISO' && evs[i].tick) loi.push('mở “Kết ISO” khi ô Đã xử lý đã tích');
    });
    const is = thuTu.map(lanDau).filter((i) => i >= 0);
    if (is.some((v, k) => k > 0 && v < is[k - 1])) loi.push('thứ tự mở tác vụ khác video (pháp lý → giấy tờ → lưu kho → Kết ISO)');
    if (evs.some((x) => x.ev === 'tich' && x.code === 'KetISO' && x.ai === 'tiện ích')) loi.push('tiện ích tự tích ô Đã xử lý Kết ISO');
    return { ok: !loi.length, loi };
  }

  // ---------- khởi động: chờ window.BLM của trang nền ----------
  function khoi() {
    if (window.__blmB4) return; // đã nạp (nạp lại tệp không dựng lần hai)
    window.__blmB4 = true;
    dungDom();
    noiSuKien();
    nghe();
    dangKy();
  }
  function dangKy() {
    const h = (BLM.qt.handlers = BLM.qt.handlers || {});
    h.CapNhatDuLieuPhapLy = (hs, ev) => moTacVu('CapNhatDuLieuPhapLy', hs, ev, plMo);
    h.GiayToDinhKem = (hs, ev) => moTacVu('GiayToDinhKem', hs, ev, gtMo);
    h.LuuKhoHoSoQuet = (hs, ev) => moTacVu('LuuKhoHoSoQuet', hs, ev, lkMo);
    h.KetISO = (hs, ev) => moTacVu('KetISO', hs, ev, isoMo);
    BLM.b4 = {
      cfg,
      // chỉnh (giữ qua tải lại trang – trong BLM.S): BLM.b4.set({ msPhapLy: 70000, plLoi: true })
      set: (o) => {
        BLM.S.b4cfg = Object.assign({}, BLM.S.b4cfg || {}, o || {});
        save();
        return cfg();
      },
      kiem,
    };
  }
  const boot = (n) => {
    if (window.BLM && window.BLM.qt) {
      BLM = window.BLM;
      return khoi();
    }
    if (n > 100) return console.warn('mock-bl-buoc4.js: không thấy window.BLM của trang nền – không dựng cửa sổ bước 4');
    setTimeout(() => boot(n + 1), 100);
  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => boot(0));
  else boot(0);
})();
