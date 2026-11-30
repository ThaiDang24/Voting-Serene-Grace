/**
 * SERENE GRACE 2026 – kiểm tra lượt bình chọn (Google Apps Script, miễn phí).
 * Dán vào: Google Sheet nhận phản hồi của Form > Tiện ích mở rộng > Apps Script.
 * Form chỉ được có ĐÚNG 1 câu hỏi (trắc nghiệm), và phải bật thu thập email "Đã xác minh".
 * Cột phản hồi: A = Dấu thời gian, B = Email, C = Thí sinh, D = Trạng thái (script tự ghi).
 */
const START = new Date('2026-12-08T08:00:00+07:00'); // phải KHỚP với site/config.json
const END   = new Date('2026-12-11T22:00:00+07:00');
const CONTESTANTS = [ // [Số báo danh, Họ tên] – tối đa 10, phải KHỚP với site/config.json
  // ['01', 'Trương Tuyết Mai'],
];
const RESULT_SHEET = 'Kết quả';
const OK = 'Hợp lệ';

const label_ = c => c[0] + ' - ' + c[1];
const form_ = () => FormApp.openByUrl(SpreadsheetApp.getActive().getFormUrl());
const respSheet_ = () => SpreadsheetApp.getActive().getSheets().find(s => s.getName() !== RESULT_SHEET && s.getFormUrl());

/** Chạy MỘT LẦN (và chạy lại mỗi khi đổi danh sách hoặc lịch). */
function setup() {
  if (!CONTESTANTS.length || CONTESTANTS.length > 10) throw new Error('Hãy điền 1 đến 10 thí sinh vào CONTESTANTS.');
  const ss = SpreadsheetApp.getActive(), form = form_(), resp = respSheet_();
  const items = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE);
  if (!items.length) throw new Error('Form cần 1 câu hỏi dạng Trắc nghiệm (Một lựa chọn).');
  items[0].asMultipleChoiceItem().setChoiceValues(CONTESTANTS.map(label_));
  resp.getRange(1, 4).setValue('Trạng thái');

  let res = ss.getSheetByName(RESULT_SHEET) || ss.insertSheet(RESULT_SHEET);
  res.clear();
  res.getRange(1, 1, 1, 2).setValues([['Thí sinh', 'Số lượt vote hợp lệ']]);
  const n = "'" + resp.getName().replace(/'/g, "''") + "'";
  res.getRange(2, 1, CONTESTANTS.length, 2).setFormulas(CONTESTANTS.map((c, i) =>
    [label_(c), `=COUNTIFS(${n}!C:C,A${i + 2},${n}!D:D,"${OK}")`]));

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
  const now = new Date();
  if (now < START) { form.setAcceptingResponses(false); ScriptApp.newTrigger('openForm').timeBased().at(START).create(); }
  else if (now < END) form.setAcceptingResponses(true);
  if (now < END) ScriptApp.newTrigger('closeForm').timeBased().at(END).create(); else form.setAcceptingResponses(false);
  recheckAll();
}
function openForm()  { form_().setAcceptingResponses(true); }
function closeForm() { form_().setAcceptingResponses(false); }

function status_(prev, ts, email) {
  if (String(email).indexOf('@') < 0) return 'Thiếu email';
  if (ts < START || ts >= END) return 'Ngoài giờ';
  for (const p of prev)
    if (String(p[1]).trim().toLowerCase() === email && p[3] === OK && ts - new Date(p[0]) < 864e5) return 'Trùng trong 24 giờ';
  return OK;
}
/** Tự chạy mỗi khi có phản hồi mới. */
function onFormSubmit(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = e.range.getSheet(), row = e.range.getRow();
    const v = sh.getRange(row, 1, 1, 3).getValues()[0];
    const prev = row > 2 ? sh.getRange(2, 1, row - 2, 4).getValues() : [];
    sh.getRange(row, 4).setValue(status_(prev, new Date(v[0]), String(v[1]).trim().toLowerCase()));
  } finally { lock.releaseLock(); }
}
/** Tính lại toàn bộ trạng thái (dùng khi đổi lịch). */
function recheckAll() {
  const sh = respSheet_(), last = sh.getLastRow(); if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, 4).getValues(), out = [];
  rows.forEach((r, i) => {
    const prev = rows.slice(0, i).map((p, j) => [p[0], p[1], p[2], out[j][0]]);
    out.push([status_(prev, new Date(r[0]), String(r[1]).trim().toLowerCase())]);
  });
  sh.getRange(2, 4, out.length, 1).setValues(out);
}
