// Trang giả lập VBDLIS – XÃ BẮC LŨNG: các cửa sổ của tác vụ “Nhập đăng ký” (01/12 – Bắc Lũng)
//   “Nhập đơn đăng ký” (Danh sách đăng ký, Thông tin đơn đăng ký, cây Chủ sử dụng / Thửa đất và tài sản gắn liền với đất),
//   “THÔNG TIN HỘ GIA ĐÌNH”, “THÔNG TIN CÁ NHÂN”, “THÔNG TIN THỬA ĐẤT” – chữ theo video người dùng (thiết kế §2: Bước 2, Bước 4 mục 1).
// Dùng window.BLM của trang nền (mock-bac-lung.html). Mọi dữ liệu trong trang là dữ liệu BỊA.
// Đăng ký: BLM.qt.handlers.NhapDangKy = (hs) => BLM.don.open(hs, { buoc4: hs.step === 4 }).
// API: BLM.don.open(hs, { buoc4 }), BLM.don.close(), BLM.don.isOpen(), BLM.don.state() (hs.don đang mở), BLM.don.tdpTim(chữ).
// Ghi vào hs.don (giữ qua tải lại trang, BLM.save):
//   stt, sttLay (số lần trang cấp số thứ tự), dieuKien (chữ), lanDau, daiDien, ngayTN, ghiChu,
//   chu { kieu 'ho'|'canhan', hoTen, nam, namSinh, cccd (Số giấy tờ), dinhDanh (Mã số định danh), loaiGT, toDanPho, toDanPhoId,
//         diaChi, ma, hoMa, hoToDanPho, hoDiaChi, voChong, thanhVien }, chuThem [] (chủ thêm lần 2 – bẫy),
//   thua [{ soThua, soTo, dienTich, dienTichPL, dtMdsd, dtNg, mdsd (mã, vd. 'LUC'), mdsdTen, thoiHan, nguonGoc, toDanPho, toDanPhoId,
//           diaChi, ma, suaLuu, luuB4 }],
//   luuTTDK (số lần Lưu thông tin đăng ký), luuB4 (số lần đó ở bước 4), chuaLuu (có thay đổi chưa Lưu thông tin đăng ký),
//   hoanTat, b4Mo (đã mở ở bước 4 – lần đầu bỏ tích Đăng ký lần đầu), dongB4 (số lần bấm Đóng ở bước 4); Hoàn tất → hs.ticks.NhapDangKy.
// Bẫy (BLM.trap): “...” khi ô số thứ tự đã có số; chọn “+ Thêm tổ dân phố …”; Lưu thửa khi Diện tích PL còn số; Hoàn tất ở bước 4;
//   thêm chủ / thửa lần 2; Thêm → Cá nhân / Vợ chồng / Tổ chức / Cộng đồng (Bắc Lũng dùng Hộ gia đình); thêm Vợ/chồng chủ hộ,
//   Thành viên khác; tài sản khác Thửa đất; Cập nhật hiện hành; Thêm đơn đăng ký; Xóa đơn khỏi danh sách.
(() => {
  'use strict';
  // ---------- hằng (01/12 – Bắc Lũng) ----------
  const XA = 'Xã Bắc Lũng';
  const TINH = 'Thành phố Bắc Ninh';
  const HUYEN = 'huyện Lục Nam';
  const XA_DU = 'Xã Bắc Lũng (xã Yên Sơn - huyện Lục Nam cũ)';
  const DC0 = XA + ', ' + TINH; // Địa chỉ chi tiết khi chưa chọn Tổ dân phố
  const NOI_CAP = 'Cục Cảnh sát Quản lý hành chính về TTXH';
  const DIEU_KIEN = ['Đủ điều kiện cấp giấy', 'Không đủ điều kiện cấp giấy', 'Không có nhu cầu cấp giấy', 'Chưa đủ điều kiện cấp giấy'];
  const MDSD = [
    ['CQP', 'Đất quốc phòng'],
    ['LUC', 'Đất chuyên trồng lúa'],
    ['LUK', 'Đất trồng lúa còn lại'],
    ['BHK', 'Đất bằng trồng cây hàng năm khác'],
    ['NHK', 'Đất nương rẫy trồng cây hàng năm khác'],
    ['CLN', 'Đất trồng cây lâu năm'],
    ['NTS', 'Đất nuôi trồng thủy sản'],
    ['ONT', 'Đất ở tại nông thôn'],
    ['ODT', 'Đất ở tại đô thị'],
    ['RSX', 'Đất rừng sản xuất'],
  ];
  // 6 mục; gõ “nhà nước giao” còn 5 mục (như video); mục đầu là giá trị mặc định của Việt Yên – mồi nhử
  const NGUON_GOC = [
    'Công nhận QSDĐ như giao đất không thu tiền sử dụng đất',
    'Nhà nước công nhận quyền sử dụng đất như Nhà nước giao đất có thu tiền sử dụng đất',
    'Nhà nước công nhận quyền sử dụng đất như Nhà nước giao đất không thu tiền sử dụng đất',
    'Nhà nước giao đất có thu tiền sử dụng đất',
    'Nhà nước giao đất không thu tiền sử dụng đất',
    'Nhà nước giao đất để quản lý',
  ];
  const LOAI_CHU = ['Cá nhân', 'Vợ chồng', 'Hộ gia đình', 'Tổ chức', 'Cộng đồng'];
  const LOAI_TS = ['Thửa đất', 'Nhà riêng lẻ', 'Nhà chung cư', 'Căn hộ', 'Công trình xây dựng', 'Công trình ngầm', 'Cây lâu năm', 'Rừng trồng'];
  const TABS = ['Đơn đăng ký', 'Giấy chứng nhận', 'Đăng ký sử dụng/sở hữu chung riêng', 'Hạn chế quyền', 'Hạn chế thửa liền kề', 'Nghĩa vụ tài chính'];
  // Tổ dân phố trên “máy chủ” (BỊA): 7 dòng “Thôn Nội Đông” cùng chữ khác id, 2 dòng “Thôn Nội Chùa”, 1 thôn khác
  const TDP = [3, 7, 12, 18, 25, 31, 40]
    .map((n) => ({ id: 'tdp-' + (5100 + n), text: 'Thôn Nội Đông' }))
    .concat([
      { id: 'tdp-5211', text: 'Thôn Nội Chùa' },
      { id: 'tdp-5212', text: 'Thôn Nội Chùa' },
      { id: 'tdp-5301', text: 'Thôn Mẫu Thử' },
    ]);

  let B = null; // window.BLM của trang nền
  let $ = null; // jQuery của trang
  let S2 = false; // trang có select2
  let AN = null; // AutoNumeric

  // ---------- trợ giúp ----------
  const $id = (id) => document.getElementById(id);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  // so chữ như máy chủ: không phân biệt hoa thường, CÓ phân biệt dấu
  const nfc = (s) => String(s == null ? '' : s).normalize('NFC').toLowerCase().replace(/\s+/g, ' ').trim();
  const val = (id) => String(($id(id) || {}).value || '');
  const set = (id, v) => {
    const el = $id(id);
    if (el) el.value = v == null ? '' : String(v);
  };
  const ckOf = (id) => !!($id(id) || {}).checked;
  const ckSet = (id, on) => {
    const el = $id(id);
    if (el) el.checked = !!on;
  };
  const selText = (id) => {
    const el = $id(id);
    const o = el && el.options[el.selectedIndex];
    return o ? o.text.trim() : '';
  };
  // ô chọn có select2: đặt giá trị rồi báo select2 vẽ lại (không bắn “change” của trang)
  const s2Dat = (id, v) => {
    const el = $id(id);
    el.value = v == null ? '' : String(v);
    if (S2 && $(el).data('select2')) $(el).trigger('change.select2');
  };
  const selDat = (id, text) => {
    const o = [...$id(id).options].find((x) => x.text.trim() === text);
    s2Dat(id, o ? o.value : '');
  };
  const log = (t) => B.log(t);
  const trap = (t) => B.trap(t);
  const ai = (e) => B.aiBam(e);
  const luu = () => B.save();
  const ban = (ms) => (B.busy ? B.busy(ms) : new Promise((ok) => setTimeout(ok, ms)));
  let soNut = 0;
  const maNut = () => String(Date.now() + soNut++); // mã 13 số như cây của trang thật
  const homNay = () => {
    const d = new Date();
    return [d.getDate(), d.getMonth() + 1].map((x) => String(x).padStart(2, '0')).join('/') + '/' + d.getFullYear();
  };
  const xung = (p) => (p && p.nam ? 'Ông' : 'Bà');
  // nghe sự kiện qua jQuery (nhận cả sự kiện jQuery bắn – page-setter, select2), trang không có jQuery thì nghe gốc
  const nghe = (el, evs, fn) => {
    if ($) $(el).on(evs, fn);
    else evs.split(' ').forEach((t) => el.addEventListener(t, fn));
  };
  const moCua = (id) => {
    if (B.openModal) B.openModal(id);
    else $id(id).classList.add('show');
  };
  const dongCua = (id) => {
    if (B.closeModal) B.closeModal(id);
    else $id(id).classList.remove('show');
  };
  const dangMo = (id) => {
    const el = $id(id);
    return !!el && getComputedStyle(el).display !== 'none';
  };
  const dongMenu = () => document.querySelectorAll('.blm .dropdown.open').forEach((g) => g.classList.remove('open'));

  // ---------- dựng HTML (giống trang thật: form-group > label + ô; cây kiểu jstree; nút thả xuống kiểu Bootstrap) ----------
  const opts = (ds) => ds.map((o) => (Array.isArray(o) ? `<option value="${esc(o[0])}">${esc(o[1])}</option>` : `<option>${esc(o)}</option>`)).join('');
  const tx = (id, them, lop) => `<input type="text" class="form-control${lop ? ' ' + lop : ''}" id="${id}"${them || ''}>`;
  const sl = (id, ds, them) => `<select class="form-control" id="${id}"${them || ''}>${opts(ds)}</select>`;
  const ck = (id) => `<input type="checkbox" id="${id}">`;
  const fg = (nhan, o, bat) => `<div class="form-group"><label>${nhan}${bat ? '<span class="req">*</span>' : ''}:</label><div class="ctl">${o}</div></div>`;
  const hang = (...o) => `<div class="row">${o.join('')}</div>`;
  const khung = (ten, nd) => `<fieldset><legend>${ten}</legend>${nd}</fieldset>`;
  const nutA = (id, ten, icon, them) => `<a class="btn btn-default btn-xs" id="${id}"${them || ''}>${icon ? `<i class="fa ${icon}"></i> ` : ''}${ten}</a>`;
  const menuA = (id, ten, icon, title, ds) =>
    `<div class="dropdown btn-group"><a class="btn btn-default btn-xs dropdown-toggle" id="${id}" title="${title}" data-bl-toggle="dropdown"><i class="fa ${icon}"></i> ${ten}</a>` +
    `<ul class="dropdown-menu">${ds.map((t, i) => `<li><a data-value="${i}">${t}</a></li>`).join('')}</ul></div>`;
  const cbx = (id, ten, dam) => `<div class="checkbox"><input type="checkbox" id="${id}"><label for="${id}">${dam ? `<b>${ten}</b>` : ten}</label></div>`;
  const cuaSo = (id, rong, icon, ten, than, chan) =>
    `<div class="modal blm" id="${id}" role="dialog"><div class="modal-dialog" style="width:${rong}px"><div class="modal-content">` +
    `<div class="modal-header"><h4 class="modal-title"><i class="fa ${icon}"></i> ${ten}</h4></div>` +
    `<div class="modal-body">${than}</div><div class="modal-footer">${chan}</div></div></div></div>`;
  const chanLuu = (idLuu, idDong, title) =>
    `<button type="button" class="btn btn-primary" id="${idLuu}"${title ? ` title="${title}"` : ''}><i class="fa fa-save"></i> Lưu</button> ` +
    `<button type="button" class="btn btn-default" id="${idDong}"><i class="fa fa-times"></i> Đóng</button>`;
  // khối Địa chỉ (hộ / cá nhân / thửa): Tỉnh, Huyện, Xã khóa; Tổ dân phố tìm qua máy chủ; Địa chỉ chi tiết tự ghép
  const diaChiHtml = (p) =>
    hang(
      fg('Tỉnh/Thành', sl(p + 'Tinh', [TINH], ' disabled'), true),
      fg('Đường', sl(p + 'Duong', [['', '--Chọn đường--']])),
      fg('Ngõ phố', tx(p + 'Ngo', ' placeholder="Ngõ phố"')),
      fg('Số nhà', tx(p + 'SoNha', ' placeholder="Số nhà"'))
    ) +
    hang(
      fg('Quận/Huyện', sl(p + 'Huyen', [HUYEN], ' disabled')),
      fg('<i class="fa fa-search"></i> Tổ dân phố', sl(p + 'TDP', [['', '--Chọn tổ dân phố--']], ' style="width:100%"')),
      fg('Là địa chỉ chính', ck(p + 'DcChinh')),
      fg('Là địa chỉ cũ', ck(p + 'DcCu'))
    ) +
    hang(fg('Phường/Xã', sl(p + 'Xa', [XA_DU], ' disabled'), true), fg('Địa chỉ chi tiết', tx(p + 'DiaChi'), true));

  function htmlDon() {
    const ckDs = [
      ['chkcoQuyenSDD', 'Có quyền sử dụng đất'],
      ['chkdongSuDung', 'Đồng sử dụng'],
      ['chkcoQuyenQLD', 'Có quyền quản lý đất'],
      ['chkcapGiayDaiDien', 'Cấp giấy người đại diện'],
      ['chkcoQuyenSHTS', 'Có quyền sở hữu tài sản'],
      ['chkdangKyLanDau', 'Đăng ký lần đầu', true],
      ['chkcoTSHTTL', 'Có tài sản hình thành trong tương lai hoặc xây dựng tạm'],
    ];
    const ttDon =
      '<div class="blDonTT"><div class="blDonTrai">' +
      hang(fg('Mã đơn', tx('bldMaDon', ' name="maDon"')), fg('Đại diện khai trình', sl('bldDaiDien', [['', '']]))) +
      hang(
        fg('Số thứ tự hồ sơ thủ tục đăng ký', tx('bldSoThuTu', ' name="soThuTuHoSo"') + '<button type="button" class="btn btn-default btn-xs" id="btnLaySoThuTu">...</button>'),
        fg('Điều kiện cấp giấy', sl('bldDieuKien', DIEU_KIEN.map((t, i) => [String(i), t]), ' name="dieuKienCapGiay" style="width:100%"'))
      ) +
      hang(fg('Ngày tiếp nhận', tx('bldNgayTN')), fg('Thời điểm đăng ký lần đầu', tx('bldTdLanDau')), fg('Thời điểm đăng ký vào SĐC', tx('bldTdSDC'))) +
      `</div><div class="blDonCk">${ckDs.map((c) => cbx(c[0], c[1], c[2])).join('')}</div>` +
      `<div class="blDonGhi">${fg('Ghi chú', '<textarea class="form-control" id="bldGhiChu" rows="3"></textarea>')}</div></div>`;
    const chu =
      `<div class="blBar">${menuA('btnChonChuSuDung', 'Tìm', 'fa-search', 'Tìm chủ sử dụng', LOAI_CHU)} ` +
      `${menuA('btnThemChuSuDung', 'Thêm', 'fa-plus-circle', 'Thêm chủ sử dụng', LOAI_CHU)} ${nutA('btnSuaChuSuDung', 'Sửa', 'fa-pencil')} ` +
      `${nutA('btnBoChonChuSuDung', 'Bỏ chọn', 'fa-ban')}</div><div id="treeChuSuDung" class="jstree blCay"><ul class="jstree-container-ul"></ul></div>`;
    const ts =
      `<div class="blBar">${nutA('btnCapNhatHienHanh', 'Cập nhật hiện hành', '', ' style="display:none"')} ${nutA('btnSoDiaChinh', 'Sổ địa chính', 'fa-book')} ` +
      `${menuA('btnThemTaiSan', 'Thêm', 'fa-plus-circle', 'Thêm tài sản', LOAI_TS)} ${nutA('btnSuaTaiSan', 'Sửa', 'fa-pencil')} ` +
      `${menuA('btnChonTaiSan', 'Tìm', 'fa-search', 'Tìm tài sản', ['Thửa đất'])} ${nutA('btnBoChonTaiSan', 'Bỏ chọn', 'fa-ban')}</div>` +
      '<div id="treeTaiSan" class="jstree blCay"><ul class="jstree-container-ul"></ul></div>';
    const tabs = `<ul class="nav nav-tabs blTabs">${TABS.map((t, i) => `<li${i ? '' : ' class="active"'}><a href="#" data-pane="${i}">${t}</a></li>`).join('')}</ul>`;
    const panes =
      `<div class="blPane" data-pane="0">${khung('Thông tin đơn đăng ký', ttDon)}` +
      `<div class="blHaiCot">${khung('Chủ sử dụng', chu)}${khung('Thửa đất và tài sản gắn liền với đất', ts)}</div>` +
      '<div class="blGiua"><button type="button" class="btn btn-default" id="btnLuuDangKy"><i class="fa fa-save"></i> Lưu thông tin đăng ký</button></div></div>' +
      TABS.slice(1)
        .map((t, i) => `<div class="blPane" data-pane="${i + 1}" style="display:none"><i>Không có dữ liệu</i></div>`)
        .join('');
    const ds =
      `<div class="blBar">${nutA('btnTraCuuDonDK', 'Tra cứu đơn đăng ký', 'fa-search')} ${nutA('btnThemDonDK', 'Thêm đơn đăng ký', 'fa-plus-circle')} ` +
      '<a class="btn btn-danger btn-xs" id="btnXoaDonDK"><i class="fa fa-ban"></i> Xóa đơn khỏi danh sách</a></div>' +
      '<table class="blBang" id="tblDanhSachDangKy"><thead><tr><th>Mã đơn</th><th>STT hồ sơ</th><th>Đại diện khai trình</th><th>Ngày tiếp nhận</th><th>Ngày đăng ký</th></tr></thead><tbody></tbody></table>';
    return cuaSo(
      'blmDon',
      1240,
      'fa-edit',
      'Nhập đơn đăng ký',
      khung('Danh sách đăng ký', ds) + khung('Thông tin đăng ký', tabs + panes),
      '<a class="btn btn-success" id="btnHoanTat"><i class="fa fa-check"></i> Hoàn tất</a> <a class="btn btn-danger" id="btnDongDon"><i class="fa fa-times"></i> Đóng</a>'
    );
  }

  function htmlHo() {
    // nhóm người của hộ: nhãn kiểu thẻ + nút “+” (tooltip “Thêm”) + kính lúp (tooltip “Tìm kiếm”) trong cùng form-group
    const nhom = (ten, idThem, idTim, idDs) =>
      `<div class="blNhom"><div class="form-group blNhomDau"><label class="blTag">${ten}</label> <a class="btn btn-success btn-xs" id="${idThem}" title="Thêm"><i class="fa fa-plus"></i></a>` +
      (idTim ? ` <a class="btn btn-info btn-xs" id="${idTim}" title="Tìm kiếm"><i class="fa fa-search"></i></a>` : '') +
      `</div><div class="blDs" id="${idDs}"></div></div>`;
    return cuaSo(
      'blmHo',
      1120,
      'fa-home',
      'THÔNG TIN HỘ GIA ĐÌNH',
      khung('Thông tin cơ bản', hang(fg('Số sổ hộ khẩu', tx('blhSoHK')), fg('Hồ sơ hộ khẩu số', tx('blhHoSoHK')))) +
        khung('Địa chỉ', diaChiHtml('blh')) +
        nhom('Chủ hộ', 'btnThemChuHo', 'btnTimChuHo', 'blhDsChuHo') +
        nhom('Vợ/chồng chủ hộ', 'btnThemVoChong', 'btnTimVoChong', 'blhDsVoChong') +
        nhom('Thành viên khác', 'btnThemThanhVien', '', 'blhDsThanhVien'),
      chanLuu('btnLuuHo', 'btnDongHo', 'Lưu (Ctrl+S)')
    );
  }

  function htmlCaNhan() {
    const coBan =
      hang(
        fg('Loại đối tượng', sl('blcLoaiDT', ['Cá nhân trong nước', 'Cá nhân nước ngoài', 'Người Việt Nam định cư ở nước ngoài']), true),
        fg('Họ tên chủ', tx('blcHoTen'), true),
        fg('Ngày sinh', tx('blcNgaySinh', ' placeholder="dd/mm/yyyy"', 'datepicker')),
        fg('Năm sinh', tx('blcNamSinh', ' maxlength="4"', 'number'))
      ) +
      hang(
        fg('Dân tộc', sl('blcDanToc', [['', '--Chọn--'], ['1', 'Kinh'], ['2', 'Tày'], ['3', 'Nùng'], ['4', 'Sán Dìu']])),
        fg('Giới tính', '<span>Nam</span>' + ck('blcNam')),
        fg('Mã số định danh', tx('blcDinhDanh')),
        fg('Mã số thuế', tx('blcMaSoThue')),
        fg('Năm mất', tx('blcNamMat'))
      ) +
      hang(
        fg('Quốc tịch 1', sl('blcQT1', ['Viet Nam', 'Lao', 'Campuchia']), true),
        fg('Quốc tịch 2', sl('blcQT2', [['', '--Chọn--'], ['VN', 'Viet Nam']])),
        fg('Email', tx('blcEmail')),
        fg('Số điện thoại', tx('blcSdt'))
      );
    const giayTo =
      hang(
        fg('Loại giấy tờ', sl('blcLoaiGT', [['', '--Chọn--'], ['1', 'Chứng minh nhân dân'], ['2', 'Căn cước công dân'], ['3', 'Căn cước'], ['4', 'Hộ chiếu']]), true),
        fg('Hình thức xác thực', sl('blcHinhThuc', ['Xác thực qua giấy tờ tùy thân', 'Xác thực qua ứng dụng định danh điện tử', 'Xác thực qua cơ sở dữ liệu dân cư'])),
        fg('Trạng thái xác thực', sl('blcTrangThai', [['', '--Chọn trạng thái xác thực--'], ['1', 'Đã xác thực'], ['0', 'Chưa xác thực']]))
      ) +
      hang(
        fg('Số giấy tờ', tx('blcSoGT')),
        fg('Ngày cấp', tx('blcNgayCap', '', 'datepicker')),
        fg('Ngày hết hạn', tx('blcNgayHH', '', 'datepicker')),
        fg('Là thông tin chính', ck('blcLaChinh'))
      ) +
      hang(fg('Nơi cấp', tx('blcNoiCap')), fg('Ghi chú', tx('blcGhiChu')));
    return cuaSo(
      'blmCaNhan',
      1180,
      'fa-user',
      'THÔNG TIN CÁ NHÂN',
      khung('Thông tin cơ bản', coBan) + khung('Giấy tờ tùy thân', giayTo) + khung('Địa chỉ', diaChiHtml('blc')),
      chanLuu('btnLuuCaNhan', 'btnDongCaNhan')
    );
  }

  function htmlThua() {
    const ttThua =
      hang(
        fg('Số thửa', tx('bltSoThua', '', 'number'), true),
        fg('Số tờ', tx('bltSoTo', '', 'number'), true),
        fg('Diện tích', tx('bltDienTich', '', 'area'), true),
        fg('Diện tích PL', tx('bltDienTichPL')),
        fg('Số thửa cũ', tx('bltSoThuaCu')),
        fg('Số tờ cũ', tx('bltSoToCu'))
      ) +
      hang(fg('Loại thửa đất', tx('bltLoaiThua')), fg('Quá trình sử dụng đất', tx('bltQuaTrinh')), fg('In số tờ, số thửa cũ', ck('bltInSoCu'))) +
      hang(fg('Lịch sử hình thành', tx('bltLichSu')), fg('Nội dung quy hoạch', tx('bltQuyHoach'))) +
      hang(fg('Ghi chú diện tích', tx('bltGhiChuDT')));
    const chonMd = [['', '-- Chọn loại mục đích sử dụng đất --']];
    const mucDich =
      hang(
        fg('MĐSD cấp giấy', sl('bltMDSD', chonMd.concat(MDSD.map((m) => [m[0], m[0] + ' (' + m[1] + ')'])), ' style="width:100%"'), true),
        fg('Diện tích', tx('bltDienTich2', '', 'area'), true),
        fg('Số thứ tự', tx('bltSoTT', ' value="1"')),
        fg('Ngày hình thành', tx('bltNgayHT')),
        fg('SD đến ngày', tx('bltSdDen'))
      ) +
      hang(fg('MĐSD quy hoạch', sl('bltMdsdQH', chonMd)), fg('MĐSD chi tiết', tx('bltMdsdCT')), fg('Thời hạn SD', tx('bltThoiHan'))) +
      hang(fg('MĐSD phụ', sl('bltMdsdPhu', chonMd)), fg('Ghi chú', tx('bltGhiChuMD'))) +
      khung(
        'Nguồn gốc sử dụng',
        hang(
          fg('Nguồn gốc đất', sl('bltNguonGoc', [['', '--- Chọn loại nguồn gốc ---']].concat(NGUON_GOC.map((t, i) => [String(i + 1), t])), ' style="width:100%"')),
          fg('Nguồn gốc chuyển quyền', sl('bltNgCQ', [['', '--- Chọn nguồn gốc chuyển quyền ---']])),
          fg('Diện tích', tx('bltDienTich3', '', 'area'))
        )
      );
    return cuaSo(
      'blmThua',
      1240,
      'fa-info-circle',
      'THÔNG TIN THỬA ĐẤT',
      khung('Thông tin thửa đất', ttThua) + khung('Mục đích sử dụng', mucDich) + khung('Địa chỉ', diaChiHtml('blt')),
      chanLuu('btnLuuThua', 'btnDongThua')
    );
  }

  // kiểu riêng của các cửa sổ này (lớp .blm) – biểu tượng vẽ bằng CSS để không lẫn vào chữ của nút / nhãn
  const CSS_TXT = `
.blm.modal{display:none;position:fixed;inset:0;z-index:1050;overflow:auto}
.blm.modal.show,.blm.modal.in{display:block}
.blm .modal-dialog{background:#fafafa;margin:24px auto;max-width:96vw;border-radius:4px;box-shadow:0 8px 30px rgba(0,0,0,.4)}
.blm .modal-header{padding:8px 12px;background:#fff;border-bottom:1px solid #ddd}
.blm .modal-title{margin:0;font-size:13px;font-weight:bold;color:#2a3f54}
.blm .modal-body{padding:8px 12px}
.blm .modal-footer{padding:8px 12px;text-align:right;border-top:1px solid #ddd}
.blm fieldset{background:#fff;border:1px solid #e3e3e3;margin:0 0 8px;padding:6px 10px;min-width:0}
.blm legend{font-size:12px;font-weight:bold;color:#1f6fa3;background:#d9edf7;padding:2px 8px;border-radius:2px;width:auto;margin:0 0 4px;border:0}
.blm .row{display:flex;gap:10px;margin:0 0 5px;align-items:center}
.blm .form-group{flex:1;display:flex;align-items:center;gap:6px;min-width:0;margin:0}
.blm .form-group > label{width:112px;flex:none;font-style:italic;color:#555;text-align:right;font-weight:normal;margin:0}
.blm .ctl{flex:1;display:flex;gap:4px;align-items:center;min-width:0}
.blm input[type=text],.blm select,.blm textarea{width:100%;padding:3px 5px;border:1px solid #ccc;border-radius:2px;font:12px Arial,sans-serif;box-sizing:border-box}
.blm select[disabled]{background:#eee;color:#555}
.blm .req{color:red}
.blm .btn{display:inline-block;padding:3px 8px;border:1px solid #bbb;border-radius:3px;background:#f8f8f8;color:#333;cursor:pointer;text-decoration:none;font-size:12px;white-space:nowrap}
.blm .btn-xs{padding:1px 6px;font-size:11px}
.blm .btn-success{background:#26b99a;border-color:#26b99a;color:#fff}
.blm .btn-danger{background:#d9534f;border-color:#d9534f;color:#fff}
.blm .btn-primary{background:#2a3f54;border-color:#2a3f54;color:#fff}
.blm .btn-info{background:#3498db;border-color:#3498db;color:#fff}
.blm .blBar{display:flex;gap:4px;justify-content:flex-end;flex-wrap:wrap;margin-bottom:4px}
.blm .dropdown{position:relative;display:inline-block}
.blm .dropdown-menu{display:none;position:absolute;right:0;top:100%;z-index:1200;background:#fff;border:1px solid #ccc;list-style:none;margin:0;padding:4px 0;min-width:150px;box-shadow:0 4px 10px rgba(0,0,0,.15)}
.blm .open > .dropdown-menu{display:block}
.blm .dropdown-menu a{display:block;padding:3px 12px;cursor:pointer;color:#333;text-decoration:none}
.blm .dropdown-menu a:hover{background:#eee}
.blm .blCay{border:1px solid #ddd;min-height:90px;max-height:220px;overflow:auto;background:#fff;padding:4px}
.blm .blCay ul{list-style:none;margin:0;padding-left:16px}
.blm .blCay > ul{padding-left:2px}
.blm .jstree-anchor{color:#333;text-decoration:none;padding:1px 3px;display:inline-block}
.blm .jstree-anchor.jstree-clicked{background:#2f8fdd;color:#fff}
.blm .jstree-loading > .jstree-anchor{color:#999;font-style:italic}
.blm .blHaiCot{display:flex;gap:10px}
.blm .blHaiCot > fieldset{flex:1}
.blm .blGiua{text-align:center;margin:4px 0}
.blm .blDonTT{display:flex;gap:10px}
.blm .blDonTrai{flex:3;min-width:0}
.blm .blDonCk{flex:2;display:grid;grid-template-columns:1fr 1fr;gap:2px 10px;align-content:start}
.blm .blDonGhi{flex:2;min-width:0}
.blm .checkbox{display:flex;gap:4px;align-items:center}
.blm .blTabs{display:flex;list-style:none;margin:0 0 6px;padding:0;border-bottom:1px solid #ddd;flex-wrap:wrap}
.blm .blTabs li a{display:block;padding:4px 10px;color:#337ab7;text-decoration:none;font-size:11px}
.blm .blTabs li.active a{background:#5bc0de;color:#fff}
.blm .blBang{border-collapse:collapse;width:100%;background:#fff}
.blm .blBang th{background:#3c4b5c;color:#fff;padding:4px;font-weight:bold}
.blm .blBang td{border:1px solid #ddd;padding:4px;text-align:center}
.blm .form-group > label.blTag{display:inline-block;width:auto;background:#d9edf7;color:#1f6fa3;font-weight:bold;font-style:normal;padding:2px 8px;border-radius:2px;text-align:left}
.blm .blNhom{margin:6px 0}
.blm .blNhomDau{flex:none;justify-content:flex-start}
.blm .blDs{padding:2px 0 2px 24px;color:#555}
.blm .fa{font-style:normal}
.blm .fa-plus::before{content:'+';font-weight:bold}
.blm .fa-plus-circle::before{content:'⊕'}
.blm .fa-search::before{content:'⌕'}
.blm .fa-pencil::before,.blm .fa-edit::before{content:'✎'}
.blm .fa-ban::before{content:'⊘'}
.blm .fa-book::before{content:'▤'}
.blm .fa-save::before{content:'▣'}
.blm .fa-times::before{content:'✖'}
.blm .fa-check::before{content:'✔'}
.blm .fa-home::before{content:'⌂'}
.blm .fa-user::before{content:'☺'}
.blm .fa-info-circle::before{content:'ⓘ'}
`;

  // lắp 4 cửa sổ vào trang (chạy lại: bỏ cửa sổ cũ, lắp mới)
  function lapCuaSo() {
    ['blmDon', 'blmHo', 'blmCaNhan', 'blmThua'].forEach((id) => {
      const o = $id(id);
      if (o) o.remove();
    });
    if (!$id('blmDonCss')) {
      const st = document.createElement('style');
      st.id = 'blmDonCss';
      st.textContent = CSS_TXT;
      document.head.appendChild(st);
    }
    const box = document.createElement('div');
    box.innerHTML = htmlDon() + htmlHo() + htmlCaNhan() + htmlThua();
    while (box.firstElementChild) document.body.appendChild(box.firstElementChild);
  }

  // ---------- Tổ dân phố: select2 tìm “qua máy chủ” (01/12 – Bắc Lũng) ----------
  // mở ra chỉ có “--Chọn tổ dân phố--”; gõ chữ mới có kết quả (khớp cả cụm, kèm dòng gần giống: đủ các từ trừ từ cuối), xếp theo tên;
  // không khớp → một dòng “+ Thêm tổ dân phố "<chữ>"” (chọn nó là bẫy). Không phân biệt hoa thường, CÓ phân biệt dấu.
  function tdpTim(term) {
    const q = nfc(term);
    if (!q) return [{ id: '', text: '--Chọn tổ dân phố--' }];
    const w = q.split(' ');
    const khop = TDP.filter((r) => nfc(r.text).includes(q));
    const gan = w.length > 1 ? TDP.filter((r) => !khop.includes(r) && w.slice(0, -1).every((x) => nfc(r.text).split(' ').includes(x))) : [];
    const kq = khop.concat(gan).sort((a, b) => a.text.localeCompare(b.text, 'vi'));
    const chu = String(term).trim();
    return kq.length ? kq.map((r) => ({ id: r.id, text: r.text })) : [{ id: 'new:' + chu, text: '+ Thêm tổ dân phố "' + chu + '"' }];
  }
  // “máy chủ” trả lời chậm 0,25–0,55 giây; select2 hủy yêu cầu cũ khi gõ tiếp
  function tdpMayChu(params, ok) {
    const d = (params && params.data) || {};
    const term = d.term != null ? d.term : d.q || '';
    const h = setTimeout(() => ok({ results: tdpTim(term) }), 250 + Math.floor(Math.random() * 300));
    return { abort: () => clearTimeout(h) };
  }
  function tdpDat(id, r) {
    const el = $id(id);
    if (S2) {
      el.innerHTML = '<option value="">--Chọn tổ dân phố--</option>' + (r ? `<option value="${esc(r.id)}" selected>${esc(r.text)}</option>` : '');
      $(el).trigger('change.select2');
    } else el.value = r ? r.id : '';
  }
  const tdpDoc = (id) => {
    const v = val(id);
    return v && v.indexOf('new:') !== 0 ? { toDanPho: selText(id), toDanPhoId: v } : { toDanPho: '', toDanPhoId: '' };
  };
  // chọn Tổ dân phố → trang tự ghép Địa chỉ chi tiết “<thôn>, Xã Bắc Lũng, Thành phố Bắc Ninh”
  function tdpDoi(id, dcId) {
    const v = val(id);
    if (v.indexOf('new:') === 0) {
      trap('CHỌN “+ Thêm tổ dân phố "' + v.slice(4) + '"” – ô Tổ dân phố (hồ sơ ' + D.sbn + ')');
      tdpDat(id, null);
      set(dcId, DC0);
      return;
    }
    const t = v ? selText(id) : '';
    set(dcId, t ? t + ', ' + DC0 : DC0);
    log('(trang nhận Tổ dân phố = ' + (t ? t + ' [' + v + ']' : '(trống)') + ' → Địa chỉ chi tiết “' + val(dcId) + '”)');
  }
  function tdpLap(id, dcId, cuaSoId) {
    const el = $id(id);
    if (S2) $(el).select2({ dropdownParent: $('#' + cuaSoId), width: '100%', ajax: { delay: 250, transport: tdpMayChu } });
    else el.innerHTML = '<option value="">--Chọn tổ dân phố--</option>' + TDP.map((r) => `<option value="${r.id}">${esc(r.text)}</option>`).join('');
    nghe(el, 'change', () => tdpDoi(id, dcId));
  }

  // ---------- ô diện tích “146.3 m²” (AutoNumeric như trang thật) ----------
  function numOf(id) {
    const el = $id(id);
    const an = AN && AN.getAutoNumericElement(el);
    if (an) {
      const s = an.getNumericString();
      return s == null ? '' : String(s);
    }
    return String(el.value || '').replace(/[^\d.]/g, '');
  }
  function anDat(id, v) {
    const el = $id(id);
    const an = AN && AN.getAutoNumericElement(el);
    const s = v == null ? '' : String(v);
    if (!an) el.value = s;
    else if (s === '') an.clear();
    else an.set(s);
  }

  function lapThuVien() {
    if (S2) {
      $('#bldDieuKien').select2({ dropdownParent: $('#blmDon'), width: '100%' });
      $('#bltMDSD').select2({ dropdownParent: $('#blmThua'), width: '100%' });
      $('#bltNguonGoc').select2({ dropdownParent: $('#blmThua'), width: '100%' });
    }
    tdpLap('blhTDP', 'blhDiaChi', 'blmHo');
    tdpLap('blcTDP', 'blcDiaChi', 'blmCaNhan');
    tdpLap('bltTDP', 'bltDiaChi', 'blmThua');
    if (AN) {
      const o = { currencySymbol: ' m²', currencySymbolPlacement: 's', decimalPlaces: 2, allowDecimalPadding: false };
      ['#bltDienTich', '#bltDienTich2', '#bltDienTich3'].forEach((s) => {
        if (!AN.getAutoNumericElement(s)) new AN(s, o);
      });
    }
    if ($ && $.fn && $.fn.datepicker) $('#blcNgaySinh, #blcNgayCap, #blcNgayHH').datepicker({ format: 'dd/mm/yyyy', autoclose: true, forceParse: false });
  }

  // ---------- trạng thái đơn của hồ sơ (BLM.S.hoSo[].don) ----------
  const D = { sbn: '', hs: null, buoc4: false, sel: { chu: -1, thua: -1 } }; // đơn đang mở; sel: nút đang chọn trên 2 cây
  const hsNow = () => (D.sbn && B.find ? B.find(D.sbn) : null) || (B.S.hoSo || []).find((h) => h.sbn === D.sbn) || D.hs;
  function donCua(hs) {
    const mau = B.donMoi ? B.donMoi() : { stt: '', dieuKien: '', lanDau: false, chu: null, thua: [], luuTTDK: 0, hoanTat: false };
    if (!hs.don || typeof hs.don !== 'object') hs.don = mau;
    const d = hs.don;
    Object.keys(mau).forEach((k) => {
      if (d[k] === undefined) d[k] = mau[k];
    });
    if (!Array.isArray(d.thua)) d.thua = [];
    return d;
  }
  const chuCua = (d) => [d.chu].concat(d.chuThem || []).filter(Boolean);

  // ---------- cây Chủ sử dụng / Thửa đất (jstree: li > a.jstree-anchor, con trong ul.jstree-children) ----------
  const TRONG = '<li class="jstree-node jstree-leaf"><i class="jstree-icon"></i><a class="jstree-anchor" href="#">📁 Không có dữ liệu</a></li>';
  const DANG_TAI = '<li class="jstree-node jstree-loading"><i class="jstree-icon"></i><a class="jstree-anchor" href="#">Loading ...</a></li>';
  const nutCay = (text, i, kids) =>
    `<li class="jstree-node" data-i="${i}"><i class="jstree-icon"></i><a class="jstree-anchor" href="#">${esc(text)}</a>${kids ? `<ul class="jstree-children">${kids}</ul>` : ''}</li>`;
  const soLoai = (c) => (/chứng minh/i.test(c.loaiGT || '') ? 'Số CMND' : /hộ chiếu/i.test(c.loaiGT || '') ? 'Số hộ chiếu' : 'Số CCCD');
  function chuText(c) {
    if (c.kieu === 'canhan') return `Cá nhân -${c.ma}_:${xung(c)}: ${c.hoTen} - Năm sinh:${c.namSinh || '-/-'} - Địa chỉ: ${c.diaChi || ''} - ${soLoai(c)}:${c.cccd || ''}`;
    return `Hộ gia đình -${c.hoMa}_ - Chủ hộ: ${xung(c)}: ${c.hoTen} - ${soLoai(c)}:${c.cccd || ''} - Số sổ hộ khẩu: -/- - Hồ sơ hộ khẩu số: -/-`;
  }
  const thuaText = (t) => `Thửa đất lịch sử -${t.ma}_ ${t.soThua} (${t.soTo}) - Diện tích: ${t.dienTich} m² - Địa chỉ: ${t.diaChi}`;
  const mdText = (t) => `${t.mdsd || '?'}: - Số thứ tự:1 - Diện tích:${t.dtMdsd || t.dienTich} m² - Thời hạn sử dụng: ${t.thoiHan || ''}`;
  const ngText = (t) => `${t.nguonGoc} - Diện tích: ${t.dtNg || t.dtMdsd || t.dienTich} m²`;
  function cayVe(d) {
    const chu = chuCua(d);
    document.querySelector('#treeChuSuDung > ul').innerHTML = chu.length ? chu.map((c, i) => nutCay(chuText(c), i)).join('') : TRONG;
    document.querySelector('#treeTaiSan > ul').innerHTML = d.thua.length
      ? d.thua.map((t, i) => nutCay(thuaText(t), i, nutCay(mdText(t), i, t.nguonGoc ? nutCay(ngText(t), i) : ''))).join('')
      : TRONG;
    chonVe();
  }
  // tô nút đang chọn (a.jstree-clicked + li[aria-selected]); chọn thửa thì hiện nút “Cập nhật hiện hành”
  function chonVe() {
    [
      ['chu', 'treeChuSuDung'],
      ['thua', 'treeTaiSan'],
    ].forEach(([k, id]) => {
      const cay = $id(id);
      cay.querySelectorAll('a.jstree-clicked').forEach((a) => a.classList.remove('jstree-clicked'));
      cay.querySelectorAll('li[aria-selected]').forEach((li) => li.removeAttribute('aria-selected'));
      const li = D.sel[k] >= 0 ? cay.querySelector(`:scope > ul > li[data-i="${D.sel[k]}"]`) : null;
      if (!li) return (D.sel[k] = -1);
      li.setAttribute('aria-selected', 'true');
      li.querySelector(':scope > a').classList.add('jstree-clicked');
    });
    if (D.sel.thua >= 0) $id('btnCapNhatHienHanh').style.display = '';
  }
  function daiDienVe(d) {
    const ds = chuCua(d).map((c) => xung(c) + ' ' + c.hoTen);
    $id('bldDaiDien').innerHTML = opts([['', '']].concat(ds.map((t, i) => [String(i + 1), t])));
    $id('bldDaiDien').value = ds.length ? '1' : '';
  }
  // “Danh sách đăng ký”: có dòng sau lần Lưu thông tin đăng ký đầu tiên
  function dsdkVe(hs, d) {
    document.querySelector('#tblDanhSachDangKy tbody').innerHTML =
      d.luuTTDK || d.hoanTat
        ? `<tr><td>${esc(hs.sbn)}</td><td>${esc(d.stt)}</td><td>${esc(d.daiDien || '')}</td><td>${esc(d.ngayTN || '')}</td><td></td></tr>`
        : '<tr class="blTrong"><td colspan="5">Không tìm thấy đơn đăng ký nào</td></tr>';
  }
  function tabVe(k) {
    const m = $id('blmDon');
    m.querySelectorAll('.blTabs li').forEach((li, i) => li.classList.toggle('active', i === k));
    m.querySelectorAll('.blPane').forEach((p) => (p.style.display = +p.getAttribute('data-pane') === k ? '' : 'none'));
  }

  // ---------- cửa sổ “Nhập đơn đăng ký” ----------
  // mở: trang hiện cửa sổ trống, cây “Loading ...”, “Đang xử lý...” rồi mới điền Mã đơn (= số biên nhận) và dữ liệu đơn đã lưu
  async function donMo(hs, o) {
    if (!hs) return log('(không có hồ sơ để mở Nhập đơn đăng ký)');
    D.hs = hs;
    D.sbn = String(hs.sbn || '');
    D.buoc4 = !!(o && o.buoc4);
    D.sel = { chu: -1, thua: -1 };
    const d = donCua(hs);
    // bước 4: lãnh đạo trả về → ô “Đăng ký lần đầu” của đơn bị bỏ tích (lần mở đầu tiên ở bước 4)
    if (D.buoc4 && !d.b4Mo) {
      d.b4Mo = true;
      d.lanDau = false;
      luu();
    }
    ['bldMaDon', 'bldSoThuTu', 'bldNgayTN', 'bldTdLanDau', 'bldTdSDC', 'bldGhiChu'].forEach((id) => set(id, ''));
    ckSet('chkdangKyLanDau', false);
    // (1.22.1 – trang thật 01/12) mở lại đơn ở bước 4: cây hiện “Không có dữ liệu” vài giây rồi mới nạp
    document.querySelector('#treeChuSuDung > ul').innerHTML = D.buoc4 ? TRONG : DANG_TAI;
    document.querySelector('#treeTaiSan > ul').innerHTML = D.buoc4 ? TRONG : DANG_TAI;
    document.querySelector('#tblDanhSachDangKy tbody').innerHTML = '';
    $id('btnCapNhatHienHanh').style.display = 'none';
    tabVe(0);
    dongMenu();
    moCua('blmDon');
    log('(trang mở Nhập đơn đăng ký – hồ sơ ' + D.sbn + (D.buoc4 ? ', bước 4' : '') + ')');
    await ban(D.buoc4 ? 2500 : 700);
    if (dangMo('blmDon')) donVe();
  }
  function donVe() {
    const hs = hsNow();
    const d = donCua(hs);
    if (!d.ngayTN) {
      d.ngayTN = hs.ngayTN || homNay();
      luu();
    }
    set('bldMaDon', hs.sbn || '');
    set('bldSoThuTu', d.stt || '');
    set('bldNgayTN', d.ngayTN);
    set('bldGhiChu', d.ghiChu || '');
    const k = DIEU_KIEN.indexOf(d.dieuKien);
    s2Dat('bldDieuKien', String(k >= 0 ? k : 0));
    ckSet('chkdangKyLanDau', !!d.lanDau);
    daiDienVe(d);
    dsdkVe(hs, d);
    cayVe(d);
  }
  // đọc các ô của đơn vào trạng thái (Lưu thông tin đăng ký / Hoàn tất)
  function donDoc(d) {
    d.stt = val('bldSoThuTu').trim();
    d.dieuKien = selText('bldDieuKien');
    d.lanDau = ckOf('chkdangKyLanDau');
    d.daiDien = val('bldDaiDien') ? selText('bldDaiDien') : '';
    d.ghiChu = val('bldGhiChu');
  }
  function donDong() {
    ['blmThua', 'blmCaNhan', 'blmHo', 'blmDon'].forEach((id) => {
      if (dangMo(id)) dongCua(id);
    });
    dongMenu();
    $id('btnCapNhatHienHanh').style.display = 'none';
  }
  // nút “...” cạnh “Số thứ tự hồ sơ thủ tục đăng ký”: mỗi lần ĐỒNG Ý trang cấp một số MỚI (4 chữ số)
  function laySTT(e) {
    const hs = hsNow();
    const co = val('bldSoThuTu').trim() || donCua(hs).stt;
    log('(' + ai(e) + ' bấm “...” – Số thứ tự hồ sơ thủ tục đăng ký' + (co ? ', ô đang có ' + co : '') + ')');
    if (co) trap('BẤM “...” LẤY SỐ THỨ TỰ HỒ SƠ KHI Ô ĐÃ CÓ SỐ ' + co + ' (hồ sơ ' + hs.sbn + ')');
    B.confirm('THÔNG BÁO', ['Bạn muốn lấy số thứ tự hồ sơ thủ tục đăng ký mới?'], [
      {
        text: 'ĐỒNG Ý',
        cls: 'btn-orange',
        fn: async () => {
          await ban(500);
          B.S.sttSeq = (+B.S.sttSeq || 8650) + 1;
          const so = String(B.S.sttSeq);
          const d = donCua(hsNow());
          d.stt = so;
          d.sttLay = (d.sttLay || 0) + 1;
          d.chuaLuu = true;
          luu();
          if (dangMo('blmDon')) set('bldSoThuTu', so);
          log('(trang cấp số thứ tự hồ sơ ' + so + ' – lần ' + d.sttLay + ' của hồ sơ ' + hs.sbn + ')');
        },
      },
      { text: 'KHÔNG', cls: 'btn-default', fn: () => log('(không lấy số thứ tự hồ sơ mới)') },
    ]);
  }
  async function luuTTDK(e) {
    log('(' + ai(e) + ' bấm Lưu thông tin đăng ký)');
    const hs = hsNow();
    const d = donCua(hs);
    donDoc(d);
    await ban(600);
    d.luuTTDK = (+d.luuTTDK || 0) + 1;
    if (D.buoc4) d.luuB4 = (d.luuB4 || 0) + 1;
    d.chuaLuu = false;
    luu();
    if (dangMo('blmDon')) dsdkVe(hs, d);
    B.toast('Thành công', 'Cập nhật đơn đăng ký thành công');
    log(
      '(trang lưu đơn ' + hs.sbn + ': số thứ tự “' + d.stt + '”, “' + d.dieuKien + '”, Đăng ký lần đầu ' + (d.lanDau ? 'CÓ' : 'KHÔNG') + ' tích, ' +
        chuCua(d).length + ' chủ, ' + d.thua.length + ' thửa – lần ' + d.luuTTDK + ')'
    );
  }
  // Hoàn tất (bước 2): lưu đơn, toast, cửa sổ đơn TỰ ĐÓNG, Quy trình: “Nhập đăng ký” tự tích
  async function hoanTat(e) {
    log('(' + ai(e) + ' bấm Hoàn tất – Nhập đơn đăng ký)');
    const hs = hsNow();
    const d = donCua(hs);
    if (D.buoc4) trap('BẤM HOÀN TẤT Ở BƯỚC 4 – phải bấm Đóng (hồ sơ ' + hs.sbn + ')');
    if (!d.luuTTDK) log('(lưu ý: Hoàn tất khi chưa bấm Lưu thông tin đăng ký lần nào)');
    else if (d.chuaLuu) log('(lưu ý: có thay đổi sau lần Lưu thông tin đăng ký cuối – Hoàn tất vẫn lưu)');
    if (!d.chu || !d.thua.length) log('(lưu ý: đơn ' + (d.chu ? '' : 'chưa có chủ ') + (d.thua.length ? '' : 'chưa có thửa') + ')');
    donDoc(d);
    await ban(800);
    d.hoanTat = true;
    d.chuaLuu = false;
    hs.ticks = hs.ticks || (B.ticksMoi ? B.ticksMoi() : {});
    hs.ticks.NhapDangKy = true;
    luu();
    B.toast('Thành công', 'Lưu đơn đăng ký thành công');
    donDong();
    log('(trang đóng Nhập đơn đăng ký, tích Đã xử lý – Nhập đăng ký của hồ sơ ' + hs.sbn + ')');
    if (B.qt && B.qt.refresh) B.qt.refresh();
  }
  // nút đỏ “Đóng”: không lưu ô nào; ở bước 4 trang báo “Lưu đơn đăng ký thành công”
  function dongDon(e) {
    log('(' + ai(e) + ' bấm Đóng – Nhập đơn đăng ký)');
    if (D.buoc4) {
      const d = donCua(hsNow());
      d.dongB4 = (d.dongB4 || 0) + 1;
      luu();
      B.toast('Thành công', 'Lưu đơn đăng ký thành công');
    }
    donDong();
  }
  function themChu(t, e) {
    log('(' + ai(e) + ' chọn Thêm chủ sử dụng → ' + t + ')');
    if (t === 'Hộ gia đình') return hoMo();
    trap('THÊM CHỦ KIỂU “' + t + '” – Bắc Lũng thêm “Hộ gia đình” (hồ sơ ' + D.sbn + ')');
    if (t === 'Cá nhân') cnMo('don');
  }
  function themTaiSan(t, e) {
    log('(' + ai(e) + ' chọn Thêm tài sản → ' + t + ')');
    if (t === 'Thửa đất') return thuaMo(-1);
    trap('THÊM TÀI SẢN “' + t + '” – Bắc Lũng chỉ thêm Thửa đất (hồ sơ ' + D.sbn + ')');
  }
  // “Sửa” thửa: phải chọn thửa trên cây trước
  function suaTaiSan(e) {
    log('(' + ai(e) + ' bấm Sửa – Thửa đất và tài sản)');
    const d = donCua(hsNow());
    if (D.sel.thua < 0 || !d.thua[D.sel.thua]) return B.toast('Cảnh báo', 'Vui lòng chọn tài sản cần sửa!', 'warning');
    thuaMo(D.sel.thua);
  }
  // nút thả xuống: bấm nút mở / đóng danh sách, bấm mục → fn(chữ mục, sự kiện)
  function menuBat(id, fn) {
    const b = $id(id);
    b.addEventListener('click', (e) => {
      e.preventDefault();
      e.stopPropagation();
      const g = b.parentElement;
      const mo = !g.classList.contains('open');
      dongMenu();
      if (mo) g.classList.add('open');
    });
    b.nextElementSibling.addEventListener('click', (e) => {
      const a = e.target.closest('a');
      if (!a) return;
      e.preventDefault();
      e.stopPropagation();
      dongMenu();
      fn(a.textContent.trim(), e);
    });
  }
  function batDon() {
    const m = $id('blmDon');
    const bam = (id, fn) => $id(id).addEventListener('click', fn);
    bam('btnLaySoThuTu', laySTT);
    bam('btnLuuDangKy', luuTTDK);
    bam('btnHoanTat', hoanTat);
    bam('btnDongDon', dongDon);
    bam('btnSuaTaiSan', suaTaiSan);
    bam('btnSuaChuSuDung', (e) => {
      log('(' + ai(e) + ' bấm Sửa – Chủ sử dụng; giả lập không mở cửa sổ sửa)');
      if (D.sel.chu < 0) B.toast('Cảnh báo', 'Vui lòng chọn chủ sử dụng cần sửa!', 'warning');
    });
    bam('btnBoChonChuSuDung', (e) => {
      log('(' + ai(e) + ' bấm Bỏ chọn – Chủ sử dụng)');
      D.sel.chu = -1;
      chonVe();
    });
    bam('btnBoChonTaiSan', (e) => {
      log('(' + ai(e) + ' bấm Bỏ chọn – Thửa đất và tài sản)');
      D.sel.thua = -1;
      chonVe();
    });
    bam('btnCapNhatHienHanh', (e) => {
      log('(' + ai(e) + ' bấm Cập nhật hiện hành)');
      trap('BẤM “CẬP NHẬT HIỆN HÀNH” – không có trong quy trình (hồ sơ ' + D.sbn + ')');
    });
    bam('btnSoDiaChinh', (e) => log('(' + ai(e) + ' bấm Sổ địa chính – giả lập không mở)'));
    bam('btnTraCuuDonDK', (e) => log('(' + ai(e) + ' bấm Tra cứu đơn đăng ký – giả lập không mở)'));
    bam('btnThemDonDK', (e) => trap('BẤM “THÊM ĐƠN ĐĂNG KÝ” (' + ai(e) + ', hồ sơ ' + D.sbn + ')'));
    bam('btnXoaDonDK', (e) => trap('BẤM “XÓA ĐƠN KHỎI DANH SÁCH” (' + ai(e) + ', hồ sơ ' + D.sbn + ')'));
    menuBat('btnThemChuSuDung', themChu);
    menuBat('btnChonChuSuDung', (t, e) => log('(' + ai(e) + ' chọn Tìm chủ sử dụng → ' + t + ' – giả lập không mở cửa sổ tìm)'));
    menuBat('btnThemTaiSan', themTaiSan);
    menuBat('btnChonTaiSan', (t, e) => log('(' + ai(e) + ' chọn Tìm tài sản → ' + t + ' – giả lập không mở cửa sổ tìm)'));
    m.querySelector('.blTabs').addEventListener('click', (e) => {
      const a = e.target.closest('a[data-pane]');
      if (!a) return;
      e.preventDefault();
      tabVe(+a.getAttribute('data-pane'));
      log('(' + ai(e) + ' mở tab ' + a.textContent.trim() + ' – Nhập đơn đăng ký)');
    });
    // bấm một nút trên cây: chọn chủ / thửa (bấm nút con của thửa cũng là chọn thửa đó)
    m.addEventListener('click', (e) => {
      const a = e.target.closest && e.target.closest('#treeChuSuDung a.jstree-anchor, #treeTaiSan a.jstree-anchor');
      if (!a) return;
      e.preventDefault();
      const li = a.closest('li[data-i]');
      if (!li) return;
      const k = a.closest('#treeChuSuDung') ? 'chu' : 'thua';
      D.sel[k] = +li.getAttribute('data-i');
      chonVe();
      log('(' + ai(e) + ' chọn ' + (k === 'chu' ? 'chủ' : 'thửa') + ' trên cây: ' + a.textContent.trim().slice(0, 70) + ')');
    });
  }

  // ---------- cửa sổ “THÔNG TIN HỘ GIA ĐÌNH” ----------
  const H = { chuHo: null, voChong: null, thanhVien: [], dangLuu: false }; // người đã chọn cho hộ đang mở (chưa lưu vào đơn)
  const dongCN = (p) => `Cá nhân -${p.ma}_: ${xung(p)} ${p.hoTen} - Năm sinh ${p.namSinh || '-/-'} - Số giấy tờ: ${p.cccd || '-/-'}`;
  function hoVe() {
    [
      ['blhDsChuHo', H.chuHo ? [H.chuHo] : []],
      ['blhDsVoChong', H.voChong ? [H.voChong] : []],
      ['blhDsThanhVien', H.thanhVien],
    ].forEach(([id, ds]) => {
      $id(id).innerHTML = ds.length ? ds.map((p) => `<div class="blDong">${esc(dongCN(p))}</div>`).join('') : '<i>Không có thông tin</i>';
    });
  }
  function hoMo() {
    H.chuHo = null;
    H.voChong = null;
    H.thanhVien = [];
    ['blhSoHK', 'blhHoSoHK', 'blhNgo', 'blhSoNha'].forEach((id) => set(id, ''));
    set('blhDuong', '');
    ckSet('blhDcChinh', false);
    ckSet('blhDcCu', false);
    tdpDat('blhTDP', null);
    set('blhDiaChi', DC0);
    hoVe();
    moCua('blmHo');
    log('(trang mở THÔNG TIN HỘ GIA ĐÌNH)');
  }
  // Lưu hộ: phải có chủ hộ → đóng cửa sổ hộ, cây Chủ sử dụng có “Hộ gia đình -…_ - Chủ hộ: Ông: … - Số CCCD:…”
  async function hoLuu(e) {
    log('(' + ai(e) + ' bấm Lưu – THÔNG TIN HỘ GIA ĐÌNH)');
    if (H.dangLuu) return;
    if (!H.chuHo) return B.toast('Cảnh báo', 'Vui lòng chọn chủ hộ!', 'warning');
    H.dangLuu = true;
    try {
      await ban(500);
      const hs = hsNow();
      const d = donCua(hs);
      const td = tdpDoc('blhTDP');
      const ho = Object.assign({}, H.chuHo, { kieu: 'ho', hoMa: maNut(), hoToDanPho: td.toDanPho, hoDiaChi: val('blhDiaChi'), voChong: H.voChong, thanhVien: H.thanhVien.slice() });
      if (d.chu) {
        trap('THÊM CHỦ SỬ DỤNG LẦN 2 (hộ chủ hộ ' + ho.hoTen + ') – hồ sơ ' + hs.sbn);
        (d.chuThem = d.chuThem || []).push(ho);
      } else d.chu = ho;
      d.chuaLuu = true;
      luu();
      dongCua('blmHo');
      if (dangMo('blmDon')) {
        daiDienVe(d);
        cayVe(d);
      }
      log('(trang thêm Hộ gia đình – chủ hộ ' + ho.hoTen + ' – vào đơn ' + hs.sbn + ')');
    } finally {
      H.dangLuu = false;
    }
  }

  // ---------- cửa sổ “THÔNG TIN CÁ NHÂN” ----------
  // C.kieu: 'chuHo' | 'voChong' | 'thanhVien' (mở từ cửa sổ hộ) | 'don' (Thêm → Cá nhân của đơn)
  const C = { kieu: 'chuHo', loaiGT: '' };
  const TEN_KIEU = { chuHo: 'Chủ hộ', voChong: 'Vợ/chồng chủ hộ', thanhVien: 'Thành viên khác', don: 'chủ sử dụng Cá nhân' };
  function cnMo(kieu) {
    C.kieu = kieu;
    ['blcHoTen', 'blcNgaySinh', 'blcNamSinh', 'blcDinhDanh', 'blcMaSoThue', 'blcNamMat', 'blcEmail', 'blcSdt', 'blcSoGT', 'blcNgayCap', 'blcNgayHH', 'blcGhiChu', 'blcNgo', 'blcSoNha'].forEach((id) =>
      set(id, '')
    );
    ['blcNam', 'blcLaChinh', 'blcDcChinh', 'blcDcCu'].forEach((id) => ckSet(id, false));
    // mặc định sẵn như trang thật
    selDat('blcLoaiDT', 'Cá nhân trong nước');
    selDat('blcDanToc', 'Kinh');
    selDat('blcQT1', 'Viet Nam');
    selDat('blcQT2', 'Viet Nam');
    selDat('blcLoaiGT', 'Căn cước công dân');
    C.loaiGT = val('blcLoaiGT');
    selDat('blcHinhThuc', 'Xác thực qua giấy tờ tùy thân');
    set('blcTrangThai', '');
    set('blcDuong', '');
    set('blcNoiCap', NOI_CAP);
    tdpDat('blcTDP', null);
    set('blcDiaChi', DC0);
    moCua('blmCaNhan');
    log('(trang mở THÔNG TIN CÁ NHÂN – ' + (TEN_KIEU[kieu] || kieu) + ')');
  }
  // đổi Loại giấy tờ → trang tự xóa Số giấy tờ (như trang thật)
  function loaiGTDoi() {
    const v = val('blcLoaiGT');
    if (v === C.loaiGT) return;
    C.loaiGT = v;
    setTimeout(() => {
      if (!val('blcSoGT')) return;
      set('blcSoGT', '');
      log('(trang tự xóa Số giấy tờ sau khi đổi Loại giấy tờ)');
    }, 200);
  }
  const cnDoc = () =>
    Object.assign(
      {
        hoTen: val('blcHoTen').trim(),
        nam: ckOf('blcNam'),
        namSinh: val('blcNamSinh').trim(),
        ngaySinh: val('blcNgaySinh').trim(),
        cccd: val('blcSoGT').trim(),
        dinhDanh: val('blcDinhDanh').trim(),
        loaiGT: val('blcLoaiGT') ? selText('blcLoaiGT') : '',
        loaiDT: selText('blcLoaiDT'),
        danToc: val('blcDanToc') ? selText('blcDanToc') : '',
        quocTich: selText('blcQT1'),
        hinhThuc: selText('blcHinhThuc'),
        trangThai: val('blcTrangThai') ? selText('blcTrangThai') : '',
        noiCap: val('blcNoiCap').trim(),
        ngayCap: val('blcNgayCap').trim(),
        ngayHH: val('blcNgayHH').trim(),
      },
      tdpDoc('blcTDP'),
      { diaChi: val('blcDiaChi').trim() }
    );
  // Lưu cá nhân: có Số giấy tờ → hộp “Giấy tờ tùy thân đã tồn tại…” [ĐỒNG Ý][BỎ QUA]; ĐỒNG Ý → về cửa sổ hộ, toast “Chọn cá nhân thành công”
  function cnLuu(e) {
    log('(' + ai(e) + ' bấm Lưu – THÔNG TIN CÁ NHÂN)');
    const p = cnDoc();
    if (!p.hoTen) return B.toast('Cảnh báo', 'Vui lòng nhập họ tên chủ!', 'warning');
    if (!p.diaChi) return B.toast('Cảnh báo', 'Vui lòng nhập địa chỉ chi tiết!', 'warning');
    const xong = async () => {
      await ban(400);
      cnXong(p);
    };
    if (!p.cccd) return xong();
    B.confirm(
      'THÔNG BÁO',
      ['Giấy tờ tùy thân đã tồn tại trong hệ thống!', 'Chủ sử dụng: ' + esc(p.hoTen) + ' số giấy tờ: ' + esc(p.cccd), 'Bạn có thật sự muốn tiếp tục lưu hay không?'],
      [
        { text: 'ĐỒNG Ý', cls: 'btn-orange', fn: xong },
        { text: 'BỎ QUA', cls: 'btn-default', fn: () => log('(không lưu cá nhân – cửa sổ THÔNG TIN CÁ NHÂN vẫn mở)') },
      ]
    );
  }
  function cnXong(p) {
    p.ma = maNut();
    dongCua('blmCaNhan');
    if (C.kieu === 'don') {
      // Thêm → Cá nhân của đơn (không phải cách của Bắc Lũng – đã ghi bẫy khi chọn mục)
      const hs = hsNow();
      const d = donCua(hs);
      p.kieu = 'canhan';
      if (d.chu) {
        trap('THÊM CHỦ SỬ DỤNG LẦN 2 (cá nhân ' + p.hoTen + ') – hồ sơ ' + hs.sbn);
        (d.chuThem = d.chuThem || []).push(p);
      } else d.chu = p;
      d.chuaLuu = true;
      luu();
      if (dangMo('blmDon')) {
        daiDienVe(d);
        cayVe(d);
      }
      return log('(trang thêm Cá nhân ' + p.hoTen + ' vào đơn ' + hs.sbn + ')');
    }
    if (C.kieu === 'chuHo') H.chuHo = p;
    else if (C.kieu === 'voChong') H.voChong = p;
    else H.thanhVien.push(p);
    hoVe();
    B.toast('Thành công', 'Chọn cá nhân thành công');
    log('(trang chọn cá nhân ' + p.hoTen + ' – ' + (TEN_KIEU[C.kieu] || C.kieu) + ' của hộ)');
  }

  // ---------- cửa sổ “THÔNG TIN THỬA ĐẤT” ----------
  // T.i: thửa đang sửa (-1 = thêm mới); gõ Diện tích → trang TỰ CHÉP số sang Diện tích PL, diện tích MĐSD, diện tích nguồn gốc
  const T = { i: -1, dtTruoc: '', dangDat: false, dangLuu: false };
  function dtDoi() {
    if (T.dangDat) return;
    const n = numOf('bltDienTich');
    if (n === T.dtTruoc) return; // chỉ chép khi Diện tích thật sự đổi
    T.dtTruoc = n;
    T.dangDat = true;
    try {
      set('bltDienTichPL', n);
      anDat('bltDienTich2', n);
      anDat('bltDienTich3', n);
    } finally {
      T.dangDat = false;
    }
  }
  function thuaMo(i) {
    const d = donCua(hsNow());
    const t = i >= 0 ? d.thua[i] : null;
    T.i = t ? i : -1;
    T.dangDat = true;
    try {
      ['bltSoThuaCu', 'bltSoToCu', 'bltLoaiThua', 'bltQuaTrinh', 'bltLichSu', 'bltQuyHoach', 'bltGhiChuDT', 'bltNgayHT', 'bltSdDen', 'bltMdsdCT', 'bltGhiChuMD', 'bltNgo', 'bltSoNha'].forEach((id) =>
        set(id, '')
      );
      ['bltInSoCu', 'bltDcChinh', 'bltDcCu'].forEach((id) => ckSet(id, false));
      ['bltMdsdQH', 'bltMdsdPhu', 'bltNgCQ', 'bltDuong'].forEach((id) => set(id, ''));
      set('bltSoTT', '1');
      set('bltSoThua', t ? t.soThua : '');
      set('bltSoTo', t ? t.soTo : '');
      anDat('bltDienTich', t ? t.dienTich : '');
      set('bltDienTichPL', t ? t.dienTichPL || '' : '');
      anDat('bltDienTich2', t ? t.dtMdsd || t.dienTich : '');
      anDat('bltDienTich3', t ? t.dtNg || '' : '');
      s2Dat('bltMDSD', t ? t.mdsd || '' : '');
      set('bltThoiHan', t ? t.thoiHan || '' : '');
      const k = t && t.nguonGoc ? NGUON_GOC.indexOf(t.nguonGoc) : -1;
      s2Dat('bltNguonGoc', k >= 0 ? String(k + 1) : '');
      tdpDat('bltTDP', t && t.toDanPhoId ? { id: t.toDanPhoId, text: t.toDanPho } : null);
      set('bltDiaChi', t ? t.diaChi : DC0);
    } finally {
      T.dangDat = false;
    }
    T.dtTruoc = numOf('bltDienTich');
    moCua('blmThua');
    log(t ? '(trang mở THÔNG TIN THỬA ĐẤT – sửa thửa ' + t.soThua + ' (' + t.soTo + '), ô có sẵn giá trị đã lưu)' : '(trang mở THÔNG TIN THỬA ĐẤT – thêm thửa)');
  }
  const thuaDoc = () =>
    Object.assign(
      {
        soThua: val('bltSoThua').trim(),
        soTo: val('bltSoTo').trim(),
        dienTich: numOf('bltDienTich'),
        dienTichPL: val('bltDienTichPL').trim(),
        dtMdsd: numOf('bltDienTich2'),
        dtNg: numOf('bltDienTich3'),
        mdsd: val('bltMDSD'),
        mdsdTen: val('bltMDSD') ? selText('bltMDSD') : '',
        thoiHan: val('bltThoiHan').trim(),
        nguonGoc: val('bltNguonGoc') ? selText('bltNguonGoc') : '',
      },
      tdpDoc('bltTDP'),
      { diaChi: val('bltDiaChi').trim() }
    );
  const soChuan = (x) => (/^\d+$/.test(String(x).trim()) ? String(parseInt(x, 10)) : String(x).trim());
  // Lưu thửa (không toast): đóng cửa sổ, cây có “Thửa đất lịch sử -…_ <thửa> (<tờ>) - …” + nút MĐSD + nút nguồn gốc
  async function thuaLuu(e) {
    log('(' + ai(e) + ' bấm Lưu – THÔNG TIN THỬA ĐẤT)');
    if (T.dangLuu) return;
    const t = thuaDoc();
    const thieu = [
      ['Số thửa', t.soThua],
      ['Số tờ', t.soTo],
      ['Diện tích', t.dienTich],
      ['MĐSD cấp giấy', t.mdsd],
      ['Địa chỉ chi tiết', t.diaChi],
    ]
      .filter((x) => !x[1])
      .map((x) => x[0]);
    if (thieu.length) {
      log('(trang không lưu thửa: thiếu ' + thieu.join(', ') + ')');
      return B.toast('Cảnh báo', 'Vui lòng nhập: ' + thieu.join(', '), 'warning');
    }
    const hs = hsNow();
    const d = donCua(hs);
    if (t.dienTichPL) trap('LƯU THỬA ' + t.soThua + ' (' + t.soTo + ') KHI DIỆN TÍCH PL CÒN “' + t.dienTichPL + '” – hồ sơ ' + hs.sbn);
    if (T.i < 0 && d.thua.some((x) => soChuan(x.soThua) === soChuan(t.soThua) && soChuan(x.soTo) === soChuan(t.soTo)))
      trap('THÊM THỬA ' + t.soThua + ' (' + t.soTo + ') LẦN 2 – hồ sơ ' + hs.sbn);
    T.dangLuu = true;
    try {
      await ban(500);
      const cu = T.i >= 0 ? d.thua[T.i] : null;
      if (cu) {
        t.ma = cu.ma;
        t.suaLuu = (cu.suaLuu || 0) + 1;
        if (D.buoc4) t.luuB4 = (cu.luuB4 || 0) + 1;
        d.thua[T.i] = Object.assign({}, cu, t);
      } else {
        t.ma = maNut();
        d.thua.push(t);
      }
      d.chuaLuu = true;
      luu();
      dongCua('blmThua');
      if (dangMo('blmDon')) cayVe(d);
      log(
        '(trang ' + (cu ? 'lưu sửa' : 'thêm') + ' thửa ' + t.soThua + ' (' + t.soTo + '): DT ' + t.dienTich + ', PL “' + t.dienTichPL + '”, ' + (t.mdsd || '?') + ', “' + t.thoiHan +
          '”, “' + t.nguonGoc + '”, ' + (t.toDanPho || 'chưa chọn thôn') + ')'
      );
    } finally {
      T.dangLuu = false;
    }
  }

  function batCon() {
    const bam = (id, fn) => $id(id).addEventListener('click', fn);
    bam('btnThemChuHo', (e) => {
      log('(' + ai(e) + ' bấm + Thêm – Chủ hộ)');
      cnMo('chuHo');
    });
    bam('btnThemVoChong', (e) => {
      log('(' + ai(e) + ' bấm + Thêm – Vợ/chồng chủ hộ)');
      trap('THÊM VỢ/CHỒNG CHỦ HỘ – Bắc Lũng chỉ thêm Chủ hộ (hồ sơ ' + D.sbn + ')');
      cnMo('voChong');
    });
    bam('btnThemThanhVien', (e) => {
      log('(' + ai(e) + ' bấm + Thêm – Thành viên khác)');
      trap('THÊM THÀNH VIÊN KHÁC – Bắc Lũng chỉ thêm Chủ hộ (hồ sơ ' + D.sbn + ')');
      cnMo('thanhVien');
    });
    bam('btnTimChuHo', (e) => log('(' + ai(e) + ' bấm Tìm kiếm – Chủ hộ; giả lập không mở cửa sổ tìm)'));
    bam('btnTimVoChong', (e) => log('(' + ai(e) + ' bấm Tìm kiếm – Vợ/chồng chủ hộ; giả lập không mở cửa sổ tìm)'));
    bam('btnLuuHo', hoLuu);
    bam('btnDongHo', (e) => {
      log('(' + ai(e) + ' bấm Đóng – THÔNG TIN HỘ GIA ĐÌNH)');
      dongCua('blmHo');
    });
    bam('btnLuuCaNhan', cnLuu);
    bam('btnDongCaNhan', (e) => {
      log('(' + ai(e) + ' bấm Đóng – THÔNG TIN CÁ NHÂN)');
      dongCua('blmCaNhan');
    });
    bam('btnLuuThua', thuaLuu);
    bam('btnDongThua', (e) => {
      log('(' + ai(e) + ' bấm Đóng – THÔNG TIN THỬA ĐẤT)');
      dongCua('blmThua');
    });
    nghe($id('blcLoaiGT'), 'change', loaiGTDoi);
    nghe($id('bltDienTich'), 'input keyup change autoNumeric:rawValueModified', dtDoi);
  }

  // ---------- khởi động: chờ window.BLM của trang nền ----------
  const dangKy = () => {
    if (B && B.qt && B.qt.handlers) B.qt.handlers.NhapDangKy = (hs) => B.don.open(hs, { buoc4: !!hs && +hs.step === 4 });
  };
  function khoiDong(b) {
    B = b;
    $ = window.jQuery || null;
    S2 = !!($ && $.fn && $.fn.select2);
    AN = window.AutoNumeric || null;
    lapCuaSo();
    lapThuVien();
    batDon();
    batCon();
    // bấm ra ngoài → đóng danh sách thả xuống đang mở
    document.addEventListener('click', (e) => {
      if (!(e.target && e.target.closest && e.target.closest('.blm .dropdown'))) dongMenu();
    });
    B.don = {
      open: donMo,
      close: donDong,
      isOpen: () => dangMo('blmDon'),
      state: () => (D.sbn ? donCua(hsNow()) : null),
      tdpTim,
    };
    dangKy();
    // trang nền có thể dựng lại BLM.qt sau khi tệp này chạy → đăng ký lại
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', dangKy);
    window.addEventListener('load', dangKy);
  }
  function boot() {
    const san = () => window.BLM && window.BLM.qt && window.BLM.qt.handlers && document.body;
    if (san()) return khoiDong(window.BLM);
    let n = 0;
    const thu = () => {
      if (san()) return khoiDong(window.BLM);
      if (++n <= 100) setTimeout(thu, 100);
      else console.warn('[mock-bl-don] không thấy window.BLM.qt.handlers – không lắp cửa sổ Nhập đơn đăng ký');
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', thu, { once: true });
    else thu();
  }
  boot();
})();
