/**
 * MÁY CHỦ GOOGLE SHEET CHO WEBAPP CHẤM CÔNG NHẬN DIỆN
 * Phòng khám Đa khoa Hải Phòng – CÔNG TY CỔ PHẦN DỊCH VỤ Y TẾ HÀ NỘI
 * © Tác giả: Vũ Thiên Ngoạn – 0968834366
 *
 * Cách cài:
 * 1. Tạo Google Sheet mới → Tiện ích mở rộng → Apps Script → dán toàn bộ file này → Lưu.
 * 2. Triển khai → Tùy chọn triển khai mới → Loại: Ứng dụng web
 *    - Thực thi với tư cách: Tôi
 *    - Người có quyền truy cập: Bất kỳ ai
 * 3. Cấp quyền, copy link .../exec dán vào webapp: Quản trị → Cài đặt → Link Google Apps Script.
 * 4. Trên máy quản trị bấm “Đẩy cấu hình lên Sheet” để mọi điện thoại nhận danh sách nhân viên/ca/địa điểm.
 */
const SHEET = 'ChamCong';
const FOLDER = 'ChamCong_Anh';
const HEAD = ['ID', 'Ngày', 'Giờ', 'Loại', 'Mã NV', 'Họ tên', 'Ca', 'Địa điểm', 'Khoảng cách (m)', 'Sai số (m)',
  'Trong phạm vi', 'Khuôn mặt', 'Độ lệch mặt', 'Vĩ độ', 'Kinh độ', 'Thiết bị', 'Trạng thái', 'Link ảnh', 'Thời điểm (ms)', 'Khung giờ'];

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}
function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold'); }
  return sh;
}
function readConfig_() {
  const it = folder_().getFilesByName('config.json');
  return it.hasNext() ? JSON.parse(it.next().getBlob().getDataAsString()) : null;
}
/* ---------- BẢN QUYỀN: lưu trong Script Properties, không bị ghi đè khi đẩy cấu hình ---------- */
function mkKey_(org) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'PKDKHP-CHAMCONG|' + String(org).trim().toUpperCase(), Utilities.Charset.UTF_8);
  const h = b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('').slice(0, 12).toUpperCase();
  return h.match(/.{4}/g).join('-');
}
function getLic_() {
  const p = PropertiesService.getScriptProperties();
  const key = p.getProperty('LIC_KEY'), org = p.getProperty('LIC_ORG');
  return key && org && key === mkKey_(org) ? { key: key, org: org, at: p.getProperty('LIC_AT') } : null;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'config') {
    const c = readConfig_();
    if (c) delete c.adminPass;
    return out_({ ok: true, config: c });
  }
  if (p.action === 'license') {
    const l = getLic_();
    return out_({ ok: true, key: l ? l.key : '', org: l ? l.org : '', at: l ? l.at : '' });
  }
  if (p.action === 'records') {
    const c = readConfig_();
    if (!c || p.pass !== c.adminPass) return out_({ ok: false, error: 'Sai mật khẩu quản trị' });
    const v = sheet_().getDataRange().getValues(); v.shift();
    const fmt = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd') : String(d);
    const recs = v.filter(r => (!p.from || fmt(r[1]) >= p.from) && (!p.to || fmt(r[1]) <= p.to)).map(r => ({
      id: r[0], day: fmt(r[1]), time: r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Ho_Chi_Minh', 'HH:mm') : String(r[2]),
      type: r[3], emp: String(r[4]), name: r[5], shift: r[6], loc: r[7], dist: r[8], acc: r[9], inRange: r[10] === 'Có',
      face: r[11], faceDist: r[12], lat: r[13], lng: r[14], device: r[15], status: r[16], photoUrl: r[17], ts: Number(r[18]), win: r[19] || ''
    }));
    return out_({ ok: true, records: recs });
  }
  return out_({ ok: true, msg: 'Máy chủ chấm công đang chạy' });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'punch') {
      const r = b.record, sh = sheet_();
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().flat();
      if (ids.indexOf(r.id) > -1) return out_({ ok: true, dup: true });
      let url = '';
      if (r.photo && r.photo.indexOf('base64,') > -1) {
        const blob = Utilities.newBlob(Utilities.base64Decode(r.photo.split('base64,')[1]), 'image/jpeg',
          r.day + '_' + r.time.replace(':', 'h') + '_' + r.emp + '_' + r.name + '_' + r.type + '.jpg');
        const f = folder_().createFile(blob);
        f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        url = f.getUrl();
      }
      sh.appendRow([r.id, r.day, r.time, r.type, r.emp, r.name, r.shift, r.loc, r.dist, r.acc ? Math.round(r.acc) : '',
        r.inRange ? 'Có' : 'Không', r.face, r.faceDist, r.lat, r.lng, r.device, r.status, url, r.ts, r.win || '']);
      return out_({ ok: true, url: url });
    }
    const c = readConfig_();
    if (b.action === 'saveConfig') {
      if (c && c.adminPass && b.pass !== c.adminPass) return out_({ ok: false, error: 'Sai mật khẩu quản trị' });
      const it = folder_().getFilesByName('config.json');
      const txt = JSON.stringify(b.config);
      if (it.hasNext()) it.next().setContent(txt); else folder_().createFile('config.json', txt, 'application/json');
      const L = b.config && b.config.license;   // cấu hình đẩy lên kèm key bản quyền hợp lệ → lưu luôn
      if (L && L.org && String(L.key).toUpperCase() === mkKey_(L.org))
        PropertiesService.getScriptProperties().setProperties({ LIC_KEY: mkKey_(L.org), LIC_ORG: L.org,
          LIC_AT: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm') });
      return out_({ ok: true });
    }
    if (b.action === 'setLicense') {
      if (c && c.adminPass && b.pass !== c.adminPass) return out_({ ok: false, error: 'Sai mật khẩu quản trị' });
      const key = String(b.key || '').trim().toUpperCase(), org = String(b.org || '').trim();
      if (!org || key !== mkKey_(org)) return out_({ ok: false, error: 'Key không đúng với tên đơn vị' });
      PropertiesService.getScriptProperties().setProperties({ LIC_KEY: key, LIC_ORG: org,
        LIC_AT: Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm') });
      return out_({ ok: true });
    }
    if (b.action === 'status') {
      if (!c || b.pass !== c.adminPass) return out_({ ok: false, error: 'Sai mật khẩu quản trị' });
      const sh = sheet_(), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().flat();
      const i = ids.indexOf(b.id);
      if (i > 0) sh.getRange(i + 1, 17).setValue(b.status);
      return out_({ ok: i > 0 });
    }
    return out_({ ok: false, error: 'Hành động không hợp lệ' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}

/**
 * QUÊN MẬT KHẨU QUẢN TRỊ TRÊN SHEET:
 * Trong trình soạn Apps Script, chọn hàm datLaiMatKhau ở thanh trên → bấm Chạy.
 * Mật khẩu trên Sheet bị xóa; lần “Đẩy cấu hình lên Sheet” kế tiếp sẽ được chấp nhận
 * và Sheet nhận mật khẩu quản trị của máy đẩy. Bản quyền đã kích hoạt KHÔNG bị ảnh hưởng.
 */
function datLaiMatKhau() {
  const it = folder_().getFilesByName('config.json');
  if (!it.hasNext()) { Logger.log('Chưa có cấu hình – không cần đặt lại.'); return; }
  const f = it.next(), c = JSON.parse(f.getBlob().getDataAsString());
  delete c.adminPass;
  f.setContent(JSON.stringify(c));
  Logger.log('Đã xóa mật khẩu trên Sheet. Hãy bấm “Đẩy cấu hình lên Sheet” trên máy quản trị.');
}
