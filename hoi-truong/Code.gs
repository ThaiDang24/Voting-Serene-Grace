/**
 * BÌNH CHỌN THÍ SINH YÊU THÍCH – TẠI HỘI TRƯỜNG
 * Backend Google Apps Script (gắn vào 1 Google Sheet riêng, KHÔNG dùng chung với bình chọn Facebook)
 *
 * Cách dùng nhanh:
 *  1. Tạo Google Sheet mới → Tiện ích mở rộng → Apps Script → dán toàn bộ file này.
 *  2. Chạy hàm setup() 1 lần (cấp quyền) → Sheet tự tạo 3 trang: CauHinh, ThiSinh, PhieuBau.
 *  3. Điền danh sách thí sinh vào trang ThiSinh (link ảnh Drive để chế độ "Bất kỳ ai có link").
 *  4. Triển khai → Triển khai mới → Ứng dụng web → Thực thi: Tôi; Quyền truy cập: Bất kỳ ai.
 *  5. Copy URL /exec dán vào config.js.
 *  6. Đến giờ bình chọn: đổi ô TRANG_THAI trong CauHinh thành MO. Hết giờ: DONG.
 */

const SH_CONFIG = 'CauHinh';
const SH_CANDS = 'ThiSinh';
const SH_VOTES = 'PhieuBau';

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let c = ss.getSheetByName(SH_CONFIG) || ss.insertSheet(SH_CONFIG);
  if (c.getLastRow() === 0) {
    c.getRange(1, 1, 7, 3).setValues([
      ['KEY', 'GIÁ TRỊ', 'GHI CHÚ'],
      ['TEN_SU_KIEN', 'MIRAE 2026', 'Tên hiển thị trên đầu trang'],
      ['TIEU_DE', 'Bình chọn Thí sinh được yêu thích nhất', 'Dòng tiêu đề chính'],
      ['PHU_DE', 'Cuộc thi Nữ sinh Thanh lịch · Khoa Cơ bản và Ngoại ngữ Kinh tế', 'Dòng phụ'],
      ['TRANG_THAI', 'CHUA_MO', 'CHUA_MO / MO / DONG'],
      ['KHOA_THIET_BI', 'CO', 'CO = mỗi điện thoại chỉ bầu 1 lần; KHONG = chỉ khóa theo MSV'],
      ['AN_KET_QUA', 'KHONG', 'CO = màn chiếu chỉ hiện tổng số phiếu, giấu điểm từng thí sinh'],
    ]);
    c.getRange('A1:C1').setFontWeight('bold');
    c.setColumnWidth(1, 160); c.setColumnWidth(2, 360); c.setColumnWidth(3, 420);
  }

  let t = ss.getSheetByName(SH_CANDS) || ss.insertSheet(SH_CANDS);
  if (t.getLastRow() === 0) {
    t.getRange(1, 1, 1, 4).setValues([['SBD', 'HỌ TÊN', 'LỚP / MÔ TẢ', 'ẢNH (link Google Drive hoặc link ảnh)']]);
    t.getRange('A1:D1').setFontWeight('bold');
    t.getRange('A:A').setNumberFormat('@');
    const ds = [
      ['01', 'Bùi Thị Diệu Hương', 'Lớp TAKT15B', 'https://drive.google.com/file/d/1zghgYSyqD7G3TDXTFCuQO_0nDgPdmuIF/view'],
      ['02', 'Nguyễn Thùy Dương', 'Lớp TAKT15B', 'https://drive.google.com/file/d/1NUF9egNBdZ97N7Hr5DicrRg6mHE_taSQ/view'],
      ['03', 'Đoàn Thị Trang', 'Lớp TAKT15B', 'https://drive.google.com/file/d/1D-IU6PtG1ZWbZ2gMXhuCUwYgSFILVjiW/view'],
      ['04', 'Nguyễn Thị Trang', 'Lớp TAKT17A', 'https://drive.google.com/file/d/1HaEIdL3QsDNg73_meLbqw2K0vaWApmk9/view'],
      ['05', 'Vũ Quỳnh Chi', 'Lớp TAKT15B', 'https://drive.google.com/file/d/1z7lBrhDjGks63ePB0lr-OCxIcUJVhDBu/view'],
      ['06', 'Cao Thị Duyên', 'Lớp TAKT15B', 'https://drive.google.com/file/d/17yf0wn_OajD_WcjZ88ouFNyKEEd25u_k/view'],
      ['07', 'Lò Lan Anh', 'Lớp TAKT16A', 'https://drive.google.com/file/d/1QwN39CRYUO0snAZRjBQoz-pGTuinCigd/view'],
      ['08', 'Ngô Thị Thủy Hằng', 'Lớp TAKT15B', 'https://drive.google.com/file/d/1gvGDtGgVflzlcCvWvX0zMmgqY9qLBaYA/view'],
      ['09', 'Tiêu Kim Ngân', 'Lớp TAKT16B', 'https://drive.google.com/file/d/18VJUpy6dwDc9I8xI5YH92d6OKiKYw3av/view'],
      ['10', 'Lê Phương Nhi', 'Lớp TAKT16B', 'https://drive.google.com/file/d/1EznhEej1uodXJp_zaL-B_Goq_LY7wXDj/view'],
      ['11', 'Nguyễn Thị Thế Sơn', 'Lớp TAKT16B', 'https://drive.google.com/file/d/1TStbEW3ELF7qkm-uZfqOGf_Wkg3MwuI0/view'],
      ['12', 'Vũ Khánh Linh', 'Lớp TAKT17C', 'https://drive.google.com/file/d/187AVKZhwYhq0rueUV-CzdCuOPeePt3qQ/view'],
      ['13', 'Hứa Mỹ Linh', 'Lớp TAKT17C', 'https://drive.google.com/file/d/1PU__14l4ZyZ_3RgA3ZEseWdUVDBOI4gh/view'],
      ['14', 'Nguyễn Hồng Thắm', 'Lớp TAKT16A', 'https://drive.google.com/file/d/10LbU3KBP2cHpqRZF0EbH0kHDOYxQajlG/view'],
      ['15', 'Hoàng Quỳnh Mai', 'Lớp TAKT16A', 'https://drive.google.com/file/d/17fYiuFcSJLVASaOnfYtFRtv2Sv-129QS/view'],
    ];
    t.getRange(2, 1, ds.length, 4).setValues(ds);
    t.setColumnWidth(2, 220); t.setColumnWidth(4, 420);
  }

  let v = ss.getSheetByName(SH_VOTES) || ss.insertSheet(SH_VOTES);
  if (v.getLastRow() === 0) {
    v.getRange(1, 1, 1, 6).setValues([['THỜI GIAN', 'MSV / SĐT', 'HỌ TÊN NGƯỜI BẦU', 'SBD ĐƯỢC BẦU', 'MÃ THIẾT BỊ', 'TRÌNH DUYỆT']]);
    v.getRange('A1:F1').setFontWeight('bold');
    v.getRange('B:B').setNumberFormat('@');
    v.getRange('D:D').setNumberFormat('@');
    v.setFrozenRows(1);
  }
}

/* ---------------- HTTP ---------------- */

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'info';
  try {
    if (action === 'info') return json_(getInfo_());
    if (action === 'results') return json_(getResults_());
    if (action === 'check') return json_(checkVoted_(e.parameter.device || ''));
    return json_({ ok: false, error: 'Hành động không hợp lệ' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'vote') return json_(vote_(body));
    return json_({ ok: false, error: 'Hành động không hợp lệ' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Data ---------------- */

function getConfig_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CONFIG);
  const rows = sh.getDataRange().getValues();
  const cfg = {};
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0]) cfg[String(rows[i][0]).trim()] = String(rows[i][1]).trim();
  }
  return cfg;
}

function getCandidates_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_CANDS);
  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const sbd = String(rows[i][0]).trim();
    if (!sbd) continue;
    out.push({
      sbd: sbd,
      name: String(rows[i][1]).trim(),
      desc: String(rows[i][2]).trim(),
      photo: toImageUrl_(String(rows[i][3]).trim()),
    });
  }
  return out;
}

/** Đổi link Google Drive thành link ảnh hiển thị được trên web */
function toImageUrl_(link) {
  if (!link) return '';
  const m = link.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || link.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
  if (m && link.indexOf('drive.google.com') !== -1) {
    return 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w800';
  }
  return /^https:\/\//.test(link) ? link : '';
}

function getInfo_() {
  const cfg = getConfig_();
  return {
    ok: true,
    event: cfg.TEN_SU_KIEN || '',
    title: cfg.TIEU_DE || 'Bình chọn Thí sinh được yêu thích nhất',
    subtitle: cfg.PHU_DE || '',
    status: (cfg.TRANG_THAI || 'CHUA_MO').toUpperCase(),
    candidates: getCandidates_(),
  };
}

function getResults_() {
  const info = getInfo_();
  const cfg = getConfig_();
  const hide = (cfg.AN_KET_QUA || 'KHONG').toUpperCase() === 'CO';
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_VOTES);
  const last = sh.getLastRow();
  const counts = {};
  info.candidates.forEach(c => counts[c.sbd] = 0);
  let total = 0;
  if (last > 1) {
    const col = sh.getRange(2, 4, last - 1, 1).getValues();
    col.forEach(r => {
      const s = String(r[0]).trim();
      if (s in counts) { counts[s]++; total++; }
    });
  }
  info.total = total;
  info.hidden = hide;
  info.candidates = info.candidates.map(c => Object.assign({}, c, { votes: hide ? null : counts[c.sbd] }));
  return info;
}

function checkVoted_(device) {
  if (!device) return { ok: true, voted: false };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_VOTES);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, voted: false };
  const rows = sh.getRange(2, 4, last - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][1]) === device) return { ok: true, voted: true, sbd: String(rows[i][0]) };
  }
  return { ok: true, voted: false };
}

function normId_(s) {
  return String(s || '').toUpperCase().replace(/\s+/g, '');
}

function vote_(body) {
  const cfg = getConfig_();
  const status = (cfg.TRANG_THAI || 'CHUA_MO').toUpperCase();
  if (status !== 'MO') {
    return { ok: false, code: 'CLOSED', error: status === 'DONG' ? 'Cổng bình chọn đã đóng.' : 'Cổng bình chọn chưa mở.' };
  }

  const msv = normId_(body.msv);
  const name = String(body.name || '').trim().slice(0, 80);
  const sbd = String(body.sbd || '').trim();
  const device = String(body.device || '').slice(0, 64);
  const ua = String(body.ua || '').slice(0, 200);

  if (!/^[A-Z0-9]{6,12}$/.test(msv)) return { ok: false, code: 'BAD_ID', error: 'Mã sinh viên / SĐT không hợp lệ (6–12 ký tự chữ hoặc số).' };
  if (name.length < 2) return { ok: false, code: 'BAD_NAME', error: 'Vui lòng nhập họ tên.' };
  if (!getCandidates_().some(c => c.sbd === sbd)) return { ok: false, code: 'BAD_SBD', error: 'Thí sinh không hợp lệ.' };

  const lockDevice = (cfg.KHOA_THIET_BI || 'CO').toUpperCase() === 'CO';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, code: 'BUSY', error: 'Hệ thống đang đông, vui lòng bấm gửi lại sau vài giây.' };
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_VOTES);
    const last = sh.getLastRow();
    if (last > 1) {
      const rows = sh.getRange(2, 2, last - 1, 4).getValues(); // B..E
      for (let i = 0; i < rows.length; i++) {
        if (normId_(rows[i][0]) === msv) {
          return { ok: false, code: 'DUP_ID', error: 'Mã ' + msv + ' đã bình chọn rồi. Mỗi người chỉ được 1 phiếu.' };
        }
        if (lockDevice && device && String(rows[i][3]) === device) {
          return { ok: false, code: 'DUP_DEVICE', error: 'Thiết bị này đã được dùng để bình chọn. Mỗi người chỉ được 1 phiếu.' };
        }
      }
    }
    sh.appendRow([new Date(), msv, name, sbd, device, ua]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, sbd: sbd };
}
