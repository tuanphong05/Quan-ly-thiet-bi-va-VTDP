// === NHẬP DỮ LIỆU THEO MẪU "PHÂN HỆ ANTEN" VÀO WEB ===
// Dán vào Apps Script (cùng project với Code.gs, file riêng tên Import.gs).
// Cách dùng: dán sheet theo mẫu vào cùng file Google Sheet (thành một tab), sửa khối NHAP bên dưới,
// chọn hàm nhapTheoMau rồi bấm Chạy.
//
// Hàm nhận cột theo TÊN TIÊU ĐỀ (không phụ thuộc thứ tự cột) nên chỉ cần giữ đúng tên cột của mẫu.
// Hàm hiểu cấu trúc mẫu:
//   - Dòng chỉ có 1 ô chữ ở cột "Loại hệ thống"  -> tên loại hệ thống (VD "Radar PSR/SSR")
//   - Dòng chỉ có 1 ô chữ ở cột khác              -> tên phân hệ / tủ (VD "Phân hệ Anten"), hiện thành tab trên web
//   - Các dòng còn lại có tên                     -> vật tư (khối thiết bị hoặc vật tư dự phòng)
const NHAP = {
  NGUON: 'Spare DVOR/DME',                   // tên tab chứa bảng theo mẫu
  DICH: 'spare',                             // 'equip' = Khối thiết bị | 'spare' = Vật tư dự phòng
  NHOM: 'Hệ thống DVOR/DME',   // phải trùng đúng 1 trong 19 hệ thống trên web (VD: 'Hệ thống đường truyền TB06 - Rx')
  TU: '',  // để trống = lấy tên phân hệ ghi trong sheet; điền tên để ép tất cả vào một tab
  TU_CU: 'Tủ ACU'                               // chỉ dùng cho hàm thayTheTu: tên tủ cũ cần thay thế
};

// Nhập CÙNG MỘT sheet nguồn vào NHIỀU hệ thống (mỗi hệ thống nhận một bản đầy đủ, số lượng mỗi bên tính riêng).
// Đặt NGUON, DICH như trên rồi liệt kê các hệ thống ở DS_NHOM. Chạy lại an toàn: dòng đã có không bị nhân đôi.
const DS_NHOM = ['Hệ thống đường truyền TB06 - Tx', 'Hệ thống đường truyền TB06 - Rx', 'Hệ thống đường truyền TB06 - ATCT'];
function nhapNhieuHeThong() {
  const goc = NHAP.NHOM;
  try { DS_NHOM.forEach(n => { NHAP.NHOM = n; Logger.log('--- ' + n); nhapTheoMau(); }); }
  finally { NHAP.NHOM = goc; }
}

// tên tiêu đề (viết thường, bỏ dấu) -> trường dữ liệu
const BO_COT = {
  'loai he thong': 'stt', 'stt': 'stt', 'so thu tu': 'stt', 'loai vat tu': 'loai', 'ten ky thuat': 'tenkt', 'ten su dung': 'ten',
  'don vi tinh/so luong': 'sl', 'dvt/so luong': 'sl', 'so luong': 'sl',
  'serial': 'sn', 'serial number': 'sn', 's/n': 'sn', 'p/n': 'pn', 'part number': 'pn',
  'hang san xuat': 'hang', 'xuat xu': 'xuatxu', 'nam san xuat': 'nam', 'he thong': 'hethong',
  'tinh trang vat tu': 'tinhtrang', 'phan nhom thiet bi': 'nhomtb', 'dia diem': 'diadiem',
  'don vi quan ly': 'donvi', 'tai san vtdp': 'taisan', 'tai san vat tu du phong': 'taisan',
  'nguyen gia': 'nguyengia', 'thong tin bo sung': 'ghichu',
  'tinh trang hoat dong': 'tt', 'phan he': 'tu', 'tu thiet bi': 'tu'
};
const chuan = s => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/đ/g, 'd').replace(/\s+/g, ' ').trim();

// Tìm tab nguồn theo tên, BỎ QUA khoảng trắng thừa ở đầu/cuối tên tab (VD tab "Thiết bị ATM G18 " có dấu cách cuối)
// Nếu không có tab trùng tên, tự chọn tab chỉ khác về dấu gạch, khoảng trắng, hoa/thường (chỉ khi có đúng 1 tab như vậy).
function tabNguon() {
  const ten = String(NHAP.NGUON).trim(), ds = SS().getSheets();
  const kq = x => chuan(x).replace(/[^a-z0-9]/g, '');
  const ct = ds.find(x => x.getName().trim() === ten);
  if (ct) return ct;
  const gan = ds.filter(x => kq(x.getName()) === kq(ten));
  if (gan.length === 1) { Logger.log('Lưu ý: không có tab "' + ten + '", dùng tab gần giống là "' + gan[0].getName() + '"'); return gan[0]; }
  return null;
}

// Đọc sheet nguồn theo mẫu, trả về danh sách vật tư (chưa kiểm tra trùng)
function docMau() {
  const src = tabNguon();
  if (!src) throw Error('Không tìm thấy sheet "' + NHAP.NGUON + '". Các tab hiện có: ' + SS().getSheets().map(x => '"' + x.getName() + '"').join(', '));
  if (NHAP.DICH !== 'equip' && NHAP.DICH !== 'spare') throw Error('DICH phải là "equip" hoặc "spare"');
  const rg = src.getDataRange(), raw = rg.getDisplayValues(), v = raw.map(r => r.slice());
  // Ô gộp chỉ giữ giá trị ở ô đầu: chép giá trị đó ra cả vùng gộp (dùng giá trị hiển thị nên giữ nguyên số 0 đầu của Serial)
  rg.getMergedRanges().forEach(m => {
    const r0 = m.getRow() - 1, c0 = m.getColumn() - 1, val = raw[r0][c0];
    for (let i = 0; i < m.getNumRows(); i++)
      for (let j = 0; j < m.getNumColumns(); j++) v[r0 + i][c0 + j] = val;
  });

  // Tìm dòng tiêu đề: dòng đầu tiên (trong 10 dòng đầu) có từ 3 tên cột trở lên khớp mẫu
  let hr = -1, col = {};
  for (let i = 0; i < Math.min(raw.length, 10) && hr < 0; i++) {
    const c = {}; let n = 0;
    raw[i].forEach((t, j) => { const k = BO_COT[chuan(t)]; if (k && c[k] === undefined) { c[k] = j; n++; } });
    if (n >= 3) { hr = i; col = c; }
  }
  if (hr < 0) throw Error('Không thấy dòng tiêu đề theo mẫu (Loại vật tư, Tên sử dụng, Serial Number...)');

  const get = (r, k) => (col[k] === undefined ? '' : String(v[r][col[k]] || '').trim());
  const out = []; let phanHe = '';
  for (let i = hr + 1; i < raw.length; i++) {
    const co = raw[i].map((t, j) => [String(t || '').trim(), j]).filter(x => x[0]);
    if (!co.length) continue;
    if (co.length === 1 && !SO.test(co[0][0])) {          // dòng nhóm
      if (co[0][1] === col.stt) phanHe = ''; else phanHe = co[0][0];   // ô chữ ở cột đầu = tên loại hệ thống (bỏ qua)
      continue;
    }
    const ten = get(i, 'ten') || get(i, 'tenkt') || get(i, 'loai');
    if (!ten) continue;
    const st0 = get(i, 'stt');
    if (st0 && !SO.test(st0) && ten === st0) continue;     // dòng tên hệ thống (VD "SMR" lặp ở nhiều cột) -> bỏ qua, không phải thiết bị
    const o = {
      stt: get(i, 'stt').replace(/,/g, '.'), loai: get(i, 'loai'), tenkt: get(i, 'tenkt'), ten,
      sl: get(i, 'sl') || '1', sn: get(i, 'sn'), pn: get(i, 'pn'), hang: get(i, 'hang'), xuatxu: get(i, 'xuatxu'),
      nam: get(i, 'nam'), hethong: get(i, 'hethong'),
      tinhtrang: get(i, 'tinhtrang') || (NHAP.DICH === 'spare' ? 'Dự phòng' : 'Đang sử dụng'),
      nhomtb: get(i, 'nhomtb'), diadiem: get(i, 'diadiem'), donvi: get(i, 'donvi'), taisan: get(i, 'taisan'),
      nguyengia: get(i, 'nguyengia'), ghichu: get(i, 'ghichu'),
      nhom: NHAP.NHOM, tu: NHAP.TU || get(i, 'tu') || phanHe, tt: get(i, 'tt') || 'Tốt'
    };
    out.push(o);
  }
  return out;
}

// Khóa nhận diện một vật tư
const SO = /^[\d.,]+$/;   // số thứ tự dạng 1, 2, 5,1, 5.2
const kh = x => [x.nhom, x.tu, x.loai, x.tenkt, x.ten, x.pn, x.sn].map(t => String(t || '').trim()).join('|');

function nhapTheoMau() {
  capNhatSTT();   // điền luôn số thứ tự cho các dòng cũ còn trống
  const dst = SS().getSheetByName(NHAP.DICH), h = hdr(NHAP.DICH);
  const have = new Map();   // khóa -> số dòng giống hệt đã có: chạy lại không bị nhân đôi
  rd(NHAP.DICH).forEach(x => { const k = kh(x); have.set(k, (have.get(k) || 0) + 1); });
  const out = [];
  docMau().forEach(o => {
    const k = kh(o);
    if (have.get(k) > 0) { have.set(k, have.get(k) - 1); return; }
    out.push(Object.assign({ id: nid(), anh: '', anhtem: '', cauhinh: '', capnhat: today(), nguoi: 'Nhập từ sheet gốc' }, o));
  });
  if (!out.length) { Logger.log('Không có dòng mới để nhập.'); return; }
  const dau = dst.getLastRow() + 1, cuoi = dau + out.length - 1;
  if (cuoi > dst.getMaxRows()) dst.insertRowsAfter(dst.getMaxRows(), cuoi - dst.getMaxRows());
  dst.getRange(dau, 1, out.length, h.length).setValues(out.map(o => h.map(c => o[c] ?? '')));
  Logger.log('Đã nhập ' + out.length + ' dòng vào sheet ' + NHAP.DICH + ' (phân hệ: ' + (NHAP.TU || 'theo sheet') + ').');
}

// CHẨN ĐOÁN CỘT: cho biết từng tiêu đề cột trong sheet nguồn có được nhận ra không, và so sánh giá trị sheet nguồn với sheet web (equip/spare).
// Chạy hàm này khi sửa sheet nguồn mà web không đổi, rồi xem Nhật ký chạy.
function kiemTraCot() {
  const src = tabNguon();
  if (!src) throw Error('Không tìm thấy sheet "' + NHAP.NGUON + '"');
  const raw = src.getDataRange().getDisplayValues();
  let best = -1, bn = 0;
  for (let i = 0; i < Math.min(raw.length, 15); i++) {
    const n = raw[i].filter(t => BO_COT[chuan(t)]).length; if (n > bn) { bn = n; best = i; }
  }
  if (best < 0) throw Error('Không thấy dòng tiêu đề');
  Logger.log('Dòng tiêu đề: dòng ' + (best + 1) + ' của sheet "' + NHAP.NGUON + '"');
  raw[best].forEach((t, j) => { if (String(t).trim()) Logger.log('Cột ' + (j + 1) + ' "' + t + '" -> ' + (BO_COT[chuan(t)] || 'KHÔNG NHẬN RA (bị bỏ qua)')); });
  const moi = docMau().slice(0, 3), cu = rd(NHAP.DICH).filter(x => x.nhom === NHAP.NHOM);
  moi.forEach(o => {
    const c = cu.find(x => kh(x) === kh(o));
    Logger.log('Dòng "' + o.ten + '": sheet nguồn hethong="' + o.hethong + '" | web (' + NHAP.DICH + ') hethong="' + (c ? c.hethong : '(không thấy dòng này)') + '"');
  });
}

// CẬP NHẬT LẠI TOÀN BỘ MỘT HỆ THỐNG theo sheet nguồn: dùng khi bạn đã sửa NỘI DUNG (tên, Serial Number, số lượng, hãng...) trong sheet nguồn.
// Cách hoạt động: sao lưu sheet đích -> đọc lại sheet nguồn -> các dòng của NHAP.NHOM được thay bằng nội dung mới.
//   - Dòng KHÔNG đổi khóa nhận diện (tủ, loại, tên, Part/Serial Number) giữ nguyên mã, tình trạng, ảnh, cấu hình => nhật ký, sự cố vẫn còn.
//   - Dòng bị sửa khóa nhận diện được coi là dòng mới (nhật ký/sự cố cũ của dòng đó không còn gắn với thiết bị).
//   - Dòng bị xóa khỏi sheet nguồn sẽ bị xóa khỏi web.
function capNhatHeThong() {
  const dst = SS().getSheetByName(NHAP.DICH), h = hdr(NHAP.DICH);
  const moi = docMau();
  if (!moi.length) throw Error('Sheet nguồn "' + NHAP.NGUON + '" không có dòng thiết bị nào, dừng để tránh xóa nhầm.');
  const cu = rd(NHAP.DICH).filter(x => x.nhom === NHAP.NHOM), q = new Map();
  cu.forEach(x => { const k = kh(x); if (!q.has(k)) q.set(k, []); q.get(k).push(x); });
  let giu = 0, them = 0;
  const out = moi.map(o => {
    const a = q.get(kh(o));
    if (a && a.length) {
      const old = a.shift(); giu++;
      return Object.assign({}, old, o, { id: old.id, tt: old.tt || o.tt, capnhat: today(), nguoi: 'Cập nhật từ sheet gốc' });
    }
    them++;
    return Object.assign({ id: nid(), anh: '', anhtem: '', cauhinh: '', capnhat: today(), nguoi: 'Nhập từ sheet gốc' }, o);
  });
  const xoa = cu.length - giu;
  dst.copyTo(SS()).setName('saoluu_' + NHAP.DICH + '_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss'));
  const v = dst.getDataRange().getDisplayValues(), ni = h.indexOf('nhom');
  for (let i = v.length - 1; i >= 1; i--) if (v[i][ni] === NHAP.NHOM) dst.deleteRow(i + 1);
  const dau = dst.getLastRow() + 1, cuoi = dau + out.length - 1;
  if (cuoi > dst.getMaxRows()) dst.insertRowsAfter(dst.getMaxRows(), cuoi - dst.getMaxRows());
  dst.getRange(dau, 1, out.length, h.length).setValues(out.map(o => h.map(c => o[c] ?? '')));
  Logger.log('Hệ thống "' + NHAP.NHOM + '": giữ mã cho ' + giu + ' dòng, thêm mới ' + them + ' dòng, loại bỏ ' + xoa + ' dòng cũ (đã sao lưu sheet trước khi sửa).');
}

// Điền Số thứ tự (cột stt) cho các dòng ĐÃ nhập trước đó mà còn trống, lấy từ sheet nguồn. Không xóa/không thêm dòng nào.
function capNhatSTT(ghiDe) {
  const items = docMau(), q = new Map();
  items.forEach(o => { const k = kh(o); if (!q.has(k)) q.set(k, []); q.get(k).push(o.stt); });
  const s = SS().getSheetByName(NHAP.DICH); hdr(NHAP.DICH);
  const v = s.getDataRange().getDisplayValues(), h = v[0], ci = h.indexOf('stt');
  const idx = {}; ['nhom', 'tu', 'loai', 'tenkt', 'ten', 'pn', 'sn'].forEach(c => idx[c] = h.indexOf(c));
  let n = 0;
  const col = v.slice(1).map(r => {
    if ((r[ci] !== '' && !ghiDe) || r[0] === '') return [r[ci]];
    const k = kh(Object.fromEntries(Object.keys(idx).map(c => [c, r[idx[c]]]))), a = q.get(k);
    if (a && a.length) { n++; return [a.shift()]; }
    return [r[ci]];
  });
  if (col.length) s.getRange(2, ci + 1, col.length, 1).setNumberFormat('@').setValues(col);
  Logger.log('Đã điền số thứ tự cho ' + n + ' dòng.');
}

// ĐỒNG BỘ LẠI SỐ THỨ TỰ: ghi ĐÈ cột stt của các dòng đã nhập bằng số thứ tự hiện có trong sheet nguồn (NHAP.NGUON).
// Dùng khi bạn sửa số thứ tự trong sheet nguồn rồi mà web chưa đổi. Không xóa, không thêm dòng nào.
// Dòng được nhận ra bằng: hệ thống, tủ, loại, tên kỹ thuật, tên sử dụng, Part Number, Serial Number (phải còn giống sheet nguồn).
function dongBoSTT() { capNhatSTT(true); }

// THAY THẾ dữ liệu của một tủ: sao lưu sheet đích, xóa các dòng có phân hệ/tủ = NHAP.TU_CU, rồi nhập lại từ sheet nguồn.
// VD: đặt NGUON = 'Tủ điều khiển Anten', TU = 'Tủ điều khiển Anten', TU_CU = 'Tủ ACU' rồi chạy thayTheTu.
function thayTheTu() {
  if (!NHAP.TU_CU) throw Error('Chưa điền TU_CU');
  if (!tabNguon()) throw Error('Không tìm thấy sheet "' + NHAP.NGUON + '"');
  const dst = SS().getSheetByName(NHAP.DICH), h = hdr(NHAP.DICH), ci = h.indexOf('tu'), ni = h.indexOf('nhom');
  const v = dst.getDataRange().getDisplayValues();
  dst.copyTo(SS()).setName('saoluu_' + NHAP.DICH + '_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss'));
  let n = 0;
  for (let i = v.length - 1; i >= 1; i--)
    if (v[i][ci] === NHAP.TU_CU && v[i][ni] === NHAP.NHOM) { dst.deleteRow(i + 1); n++; }
  Logger.log('Đã xóa ' + n + ' dòng của "' + NHAP.TU_CU + '" (đã sao lưu sheet trước khi xóa).');
  nhapTheoMau();
}

// XÓA toàn bộ dữ liệu của một tủ (cả Khối thiết bị lẫn Vật tư dự phòng) để tab của tủ đó biến mất khỏi web.
// Cách dùng: đặt NHAP.TU_CU = tên tủ cần xóa (VD 'Tủ Radar Distribution'), NHAP.NHOM = đúng nhóm hệ thống, rồi chạy xoaTu.
// Hàm tự sao lưu mỗi sheet thành sheet mới tên saoluu_... trước khi xóa.
function xoaTu() {
  if (!NHAP.TU_CU) throw Error('Chưa điền TU_CU');
  let n = 0;
  ['equip', 'spare'].forEach(k => {
    const dst = SS().getSheetByName(k), h = hdr(k), ci = h.indexOf('tu'), ni = h.indexOf('nhom');
    const v = dst.getDataRange().getDisplayValues();
    if (!v.slice(1).some(r => r[ci] === NHAP.TU_CU && r[ni] === NHAP.NHOM)) return;
    dst.copyTo(SS()).setName('saoluu_' + k + '_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss'));
    for (let i = v.length - 1; i >= 1; i--)
      if (v[i][ci] === NHAP.TU_CU && v[i][ni] === NHAP.NHOM) { dst.deleteRow(i + 1); n++; }
  });
  Logger.log('Đã xóa ' + n + ' dòng của "' + NHAP.TU_CU + '" (có sao lưu trước khi xóa).');
}

// XÓA DÒNG TÊN HỆ THỐNG đã lỡ nhập thành thiết bị (VD dòng "SMR" có Số thứ tự = Tên = "SMR").
// Chỉ xóa dòng thuộc NHAP.NHOM mà Số thứ tự không phải số và trùng Tên. Có sao lưu trước khi xóa.
function xoaDongTenHeThong() {
  let n = 0;
  ['equip', 'spare'].forEach(k => {
    const dst = SS().getSheetByName(k); if (!dst) return;
    const h = hdr(k), si = h.indexOf('stt'), ti = h.indexOf('ten'), ni = h.indexOf('nhom');
    const v = dst.getDataRange().getDisplayValues();
    const bad = r => r[ni] === NHAP.NHOM && r[si] && !SO.test(r[si]) && r[si] === r[ti];
    if (!v.slice(1).some(bad)) return;
    dst.copyTo(SS()).setName('saoluu_' + k + '_' + Utilities.formatDate(new Date(), 'GMT+7', 'yyyyMMdd_HHmmss'));
    for (let i = v.length - 1; i >= 1; i--) if (bad(v[i])) { dst.deleteRow(i + 1); n++; }
  });
  Logger.log('Đã xóa ' + n + ' dòng tên hệ thống (có sao lưu trước khi xóa).');
}

// KIỂM TRA: ghi vào nhật ký số dòng của từng (nhóm hệ thống | tủ) trong sheet equip và spare.
// Dùng khi nhập xong mà web không hiện dữ liệu: so tên ở đây với tên tab trên web.
function kiemTra() {
  ['equip', 'spare'].forEach(k => {
    const c = {};
    rd(k).forEach(x => { const t = '[' + x.nhom + ']  [' + x.tu + ']'; c[t] = (c[t] || 0) + 1; });
    Logger.log(k + ': ' + (Object.keys(c).length ? '' : '(trống)'));
    Object.keys(c).sort().forEach(t => Logger.log('   ' + t + ' = ' + c[t] + ' dòng'));
  });
}


// ======================================================================
// NHẬP "CÔNG CỤ DỤNG CỤ" VÀ "TÀI SẢN" (menu "Công cụ dụng cụ & tài sản")
// Nguồn: tab "CCDC" và tab "Tài sản" (tab nào không có thì bỏ qua). Cột nhận theo TÊN tiêu đề, không phụ thuộc thứ tự cột.
// Phân loại: dòng có "Loại vật tư" = "Tài sản" -> vào Tài sản; mọi dòng khác (CCDC, Khác, Tiêu hao...) -> vào Công cụ dụng cụ.
// Nếu ô "Loại vật tư" trống thì theo tên tab. Dòng giống hệt nhau xuất hiện ở cả hai tab chỉ được nhập 1 lần.
// Chạy lại an toàn: dòng đã có không bị nhân đôi.
// ======================================================================
const NGUON_CT = ['CCDC', 'Tài sản'];
const BO_COT_CT = {
  'column 24': 'stt', 'stt': 'stt', 'so thu tu': 'stt', 'loai he thong': 'stt',
  'loai vat tu': 'loai', 'ten ky thuat': 'tenkt', 'ten su dung': 'ten', 'dvt': 'dvt', 'don vi tinh': 'dvt', 'so luong': 'soluong',
  'serial': 'sn', 'serial number': 'sn', 's/n': 'sn', 'p/n': 'pn', 'part number': 'pn',
  'hang san xuat': 'hang', 'xuat xu': 'xuatxu', 'nam san xuat': 'nam', 'he thong': 'hethong', 'dia diem': 'diadiem',
  'don vi quan ly': 'donvi', 'nguyen gia': 'nguyengia', 'thong tin bo sung': 'ghichu',
  'ten ccdc': 'tenccdc', 'ma ccdc': 'maccdc', 'so px': 'sopx', 'ngay': 'ngaypx', 'thoi han kiem dinh': 'hankd'
};
const khCt = x => String(x.maccdc || '').trim()
  ? 'M|' + String(x.maccdc).trim()
  : ['K', x.loai, x.tenkt, x.ten, x.pn, x.sn, x.ghichu].map(s => String(s || '').trim()).join('|');

function timTab(ten) {
  const kq = x => chuan(x).replace(/[^a-z0-9]/g, ''), ds = SS().getSheets();
  return ds.find(x => x.getName().trim() === ten) || ds.find(x => kq(x.getName()) === kq(ten)) || null;
}

// Đọc một tab theo mẫu, trả về danh sách dòng (chưa phân loại)
function docTabCt(tab) {
  const v = tab.getDataRange().getDisplayValues();
  let hr = -1, col = {};
  for (let i = 0; i < Math.min(v.length, 10) && hr < 0; i++) {
    const c = {}; let n = 0;
    v[i].forEach((s, j) => { const k = BO_COT_CT[chuan(s)]; if (k && c[k] === undefined) { c[k] = j; n++; } });
    if (n >= 4) { hr = i; col = c; }
  }
  if (hr < 0) throw Error('Tab "' + tab.getName() + '": không thấy dòng tiêu đề (Loại vật tư, Tên sử dụng, Serial...)');
  const get = (r, k) => (col[k] === undefined ? '' : String(v[r][col[k]] || '').trim());
  const out = [];
  for (let i = hr + 1; i < v.length; i++) {
    const ten = get(i, 'ten') || get(i, 'tenkt');
    if (!ten) continue;
    const dvt = get(i, 'dvt'), sol = get(i, 'soluong') || '1';
    out.push({
      stt: get(i, 'stt').replace(/,/g, '.'), loai: get(i, 'loai'), tenkt: get(i, 'tenkt'), ten,
      sl: sol + (dvt ? ' ' + dvt : ''), sn: get(i, 'sn'), pn: get(i, 'pn'), hang: get(i, 'hang'), xuatxu: get(i, 'xuatxu'),
      nam: get(i, 'nam'), hethong: get(i, 'hethong'), diadiem: get(i, 'diadiem'), donvi: get(i, 'donvi'),
      nguyengia: get(i, 'nguyengia'), ghichu: get(i, 'ghichu'), tenccdc: get(i, 'tenccdc'), maccdc: get(i, 'maccdc'),
      sopx: get(i, 'sopx'), ngaypx: get(i, 'ngaypx'), hankd: get(i, 'hankd'), _tab: tab.getName()
    });
  }
  return out;
}

// Gộp các tab nguồn, phân loại và bỏ dòng trùng giữa các tab. Trả về {kho_ccdc:[...], kho_taisan:[...]}
function docCongCuTaiSan() {
  const kq = { kho_ccdc: [], kho_taisan: [] }, lay = new Map(); let thay = 0;
  NGUON_CT.forEach(ten => {
    const tab = timTab(ten);
    if (!tab) { Logger.log('Không có tab "' + ten + '" - bỏ qua.'); return; }
    thay++;
    const dem = new Map();
    docTabCt(tab).forEach(o => {
      const k = khCt(o), n = (dem.get(k) || 0) + 1; dem.set(k, n);
      if (n <= (lay.get(k) || 0)) return;          // dòng này đã lấy từ tab trước
      lay.set(k, n);
      const ts = chuan(o.loai) === 'tai san' || (!o.loai && chuan(tab.getName()) === 'tai san');
      kq[ts ? 'kho_taisan' : 'kho_ccdc'].push(o);
    });
  });
  if (!thay) throw Error('Không tìm thấy tab "CCDC" hoặc "Tài sản". Các tab hiện có: ' + SS().getSheets().map(x => '"' + x.getName() + '"').join(', '));
  return kq;
}

function nhapCongCuTaiSan() {
  const nguon = docCongCuTaiSan();
  Object.keys(nguon).forEach(dich => {
    const dst = SS().getSheetByName(dich) || (hdr(dich), SS().getSheetByName(dich)), h = hdr(dich);
    const hien = rd(dich), have = new Map();
    hien.forEach(x => { const k = khCt(x); have.set(k, (have.get(k) || 0) + 1); });
    let max = Math.max(0, ...hien.map(x => parseInt(x.stt) || 0));
    const out = [];
    nguon[dich].forEach(o => {
      const k = khCt(o);
      if (have.get(k) > 0) { have.set(k, have.get(k) - 1); return; }
      if (!o.stt) o.stt = String(++max);
      out.push(Object.assign({ id: nid(), capnhat: today(), nguoi: 'Nhập từ sheet gốc' }, o));
    });
    if (!out.length) { Logger.log(dich + ': không có dòng mới.'); return; }
    const dau = dst.getLastRow() + 1, cuoi = dau + out.length - 1;
    if (cuoi > dst.getMaxRows()) dst.insertRowsAfter(dst.getMaxRows(), cuoi - dst.getMaxRows());
    dst.getRange(dau, 1, out.length, h.length).setNumberFormat('@').setValues(out.map(o => h.map(c => o[c] ?? '')));
    Logger.log(dich + ': đã nhập ' + out.length + ' dòng mới.');
  });
}

// Khi đã SỬA nội dung trong sheet nguồn và muốn web giống hệt sheet: xóa toàn bộ dữ liệu hai mục này trên web rồi nhập lại.
// CẢNH BÁO: các chỉnh sửa làm trực tiếp trên web (nút Sửa, Thêm) của hai mục này sẽ mất. Nên chạy saoLuuToanBo trước.
function lamMoiCongCuTaiSan() {
  const nguon = docCongCuTaiSan();                    // đọc trước: nếu lỗi thì chưa xóa gì
  ['kho_ccdc', 'kho_taisan'].forEach(k => { const s = SS().getSheetByName(k); if (s && s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1); });
  nhapCongCuTaiSan();
}
