/**
 * NHÀ THÁM HIỂM THỜI GIAN – nhận điểm từ game và trả bảng điểm cho cô.
 *
 * CÁCH CÀI (làm 1 lần):
 * 1. Tạo một Google Sheet mới (hoặc dùng Sheet game cũ). Vào Tiện ích mở rộng > Apps Script.
 * 2. Dán toàn bộ file này vào, sửa ADMIN_KEY bên dưới thành mật khẩu của cô.
 * 3. Chọn hàm  caiDat  rồi bấm Chạy (cho phép quyền khi được hỏi). Sheet sẽ có 2 tab:
 *      - DanhSach: cô dán danh sách lớp (Mã HS | Họ tên | Lớp)
 *      - KetQua:   mỗi lần chơi tự thêm 1 dòng
 * 4. Triển khai > Ứng dụng web: "Thực thi bằng: Tôi", "Ai có quyền truy cập: Bất kỳ ai".
 *    Sao chép đường link /exec, dán vào SCRIPT_URL ở đầu file index.html.
 * 5. Mỗi lần sửa mã này, chọn Triển khai > Quản lý bản triển khai > Sửa > Phiên bản mới.
 */
const ADMIN_KEY = 'toan3a4-2026';
const SHEET_ID = '1hy4wKIOnxSoYJVhpSHdTZM0G19XMGfR2wyRbrYDPxG0'; // game Toán
const SHEET_ID_KH = '1beZrYj8NimQGRo3esKH0Z3iispoK_nbluwRSmrFi28w'; // game Khoa học (game gửi g=kh)
const SHEET_ID_XS = '11IjazvPXPccdiaWetUMSftjVaj_VmzhB9swGGvmMnys'; // game Xác suất 10.1 (g=xs)
const SHEET_DS = 'DanhSach';
const SHEET_KQ = 'KetQua';
const SHEET_CH = 'CauHoi';
// Mã trạm do game gửi: t1–t6 (Bài 9.2) và u1–u5 (Bài 9.1). Mỗi dòng KetQua có thêm cột 'Tên trạm'.

function caiDat() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let ds = ss.getSheetByName(SHEET_DS);
  if (!ds) { ds = ss.insertSheet(SHEET_DS); ds.appendRow(['Mã HS', 'Họ tên', 'Lớp']); ds.setFrozenRows(1); }
  let kq = ss.getSheetByName(SHEET_KQ);
  if (!kq) {
    kq = ss.insertSheet(SHEET_KQ);
    kq.appendRow(['Thời gian', 'Mã HS', 'Họ tên', 'Lớp', 'Trạm', 'Chế độ', 'Điểm', 'Số câu đúng', 'Tổng số câu', 'Điểm người nhà', 'Lần chơi thứ', 'Mã lượt', 'Tên trạm']);
    kq.setFrozenRows(1);
  }
}

function ss_(g) { return SpreadsheetApp.openById(g === 'kh' ? SHEET_ID_KH : g === 'xs' ? SHEET_ID_XS : SHEET_ID); }
function dsSheet_(g) {
  const ss = ss_(g);
  let ds = ss.getSheetByName(SHEET_DS);
  if (!ds) { ds = ss.getSheets()[0]; ds.setName(SHEET_DS); }
  return ds;
}
function kqSheet_(g) {
  const ss = ss_(g);
  let kq = ss.getSheetByName(SHEET_KQ);
  if (!kq) {
    kq = ss.insertSheet(SHEET_KQ);
    kq.appendRow(['Thời gian', 'Mã HS', 'Họ tên', 'Lớp', 'Trạm', 'Chế độ', 'Điểm', 'Số câu đúng', 'Tổng số câu', 'Điểm người nhà', 'Lần chơi thứ', 'Mã lượt', 'Tên trạm']);
    kq.setFrozenRows(1);
  }
  return kq;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function hocSinh_(code, g) {
  const ds = dsSheet_(g);
  if (!ds) return null;
  const v = ds.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim().toUpperCase() === code) return { name: String(v[i][1]), cls: String(v[i][2]) };
  }
  return null;
}

function thongKe_(g) {
  const kq = kqSheet_(g);
  const out = {};
  if (!kq) return out;
  const v = kq.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const code = String(v[i][1]).trim().toUpperCase(), tram = v[i][4], diem = Number(v[i][6]) || 0;
    const o = out[code] || (out[code] = { plays: 0, total: 0, best: {}, last: '', byTram: {} });
    o.plays++; o.total += diem;
    const bt = o.byTram[tram] || (o.byTram[tram] = { plays: 0, total: 0 }); bt.plays++; bt.total += diem;
    o.best[tram] = Math.max(o.best[tram] || 0, diem);
    o.last = Utilities.formatDate(new Date(v[i][0]), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
  }
  return out;
}

function ghiCauHoi_(code, cls, rid, tram, qs, g) {
  if (!qs) return;
  const arr = JSON.parse(qs);
  if (!arr.length) return;
  const ss = ss_(g);
  let ch = ss.getSheetByName(SHEET_CH);
  if (!ch) { ch = ss.insertSheet(SHEET_CH); ch.appendRow(['Thời gian', 'Mã HS', 'Lớp', 'Mã lượt', 'Trạm', 'Dạng câu', 'Đúng (1/0)', 'Em trả lời']); ch.setFrozenRows(1); }
  const now = new Date();
  const rows = arr.map(function (a) { return [now, code, cls, rid, tram, String(a[0]), Number(a[1]) ? 1 : 0, String(a[2] || '')]; });
  ch.getRange(ch.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
}

function doGet(e) {
  const p = e.parameter || {};
  const g = p.g === 'kh' ? 'kh' : p.g === 'xs' ? 'xs' : '';
  try {
    if (p.action === 'login') {
      const code = String(p.code || '').trim().toUpperCase();
      const hs = hocSinh_(code, g);
      if (!hs) return json_({ ok: false, msg: 'Không tìm thấy mã này. Em kiểm tra lại với cô nhé!' });
      const st = thongKe_(g)[code] || { plays: 0, total: 0, best: {}, byTram: {} };
      return json_({ ok: true, name: hs.name, cls: hs.cls, plays: st.plays, total: st.total, best: st.best, byTram: st.byTram });
    }
    if (p.action === 'save') {
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try {
        const code = String(p.code || '').trim().toUpperCase(), hs = hocSinh_(code, g);
        if (!hs) return json_({ ok: false, msg: 'Mã không có trong danh sách' });
        const kq = kqSheet_(g);
        const rid = String(p.rid || '');
        if (rid && kq.getLastRow() > 1 && kq.getRange(2, 12, kq.getLastRow() - 1, 1).createTextFinder(rid).matchEntireCell(true).findNext()) return json_({ ok: true, dup: true });
        const lan = (thongKe_(g)[code] || { plays: 0 }).plays + 1;
        kq.appendRow([new Date(), code, hs.name, hs.cls, String(p.tram), String(p.mode), Number(p.score) || 0, Number(p.correct) || 0, Number(p.total) || 0, p.fam === '' ? '' : Number(p.fam) || 0, lan, rid, String(p.tn || '')]);
        try { ghiCauHoi_(code, hs.cls, rid, String(p.tram), p.qs, g); } catch (e2) { }
        return json_({ ok: true });
      } finally { lock.releaseLock(); }
    }
    if (p.action === 'summary') {
      if (p.key !== ADMIN_KEY) return json_({ ok: false, msg: 'Sai mật khẩu' });
      const ds = dsSheet_(g).getDataRange().getValues(), st = thongKe_(g), rows = [];
      for (let i = 1; i < ds.length; i++) {
        const code = String(ds[i][0]).trim().toUpperCase(); if (!code) continue;
        const s = st[code] || { plays: 0, total: 0, best: {}, last: '', byTram: {} };
        rows.push({ code: code, name: String(ds[i][1]), cls: String(ds[i][2]), plays: s.plays, total: s.total, best: s.best, last: s.last, byTram: s.byTram });
      }
      return json_({ ok: true, rows: rows });
    }
    if (p.action === 'items') {
      if (p.key !== ADMIN_KEY) return json_({ ok: false, msg: 'Sai mật khẩu' });
      const ch = ss_(g).getSheetByName(SHEET_CH);
      if (!ch || ch.getLastRow() < 2) return json_({ ok: true, items: [] });
      const v = ch.getRange(2, 2, ch.getLastRow() - 1, 7).getValues();
      return json_({ ok: true, items: v.map(function (r) { return [String(r[0]).trim().toUpperCase(), String(r[1]), String(r[4]), Number(r[5]) ? 1 : 0, String(r[6]), String(r[3])]; }) });
    }
    return json_({ ok: true, msg: 'Game Toán và Khoa học đang chạy' });
  } catch (err) {
    return json_({ ok: false, msg: String(err) });
  }
}
