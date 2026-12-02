/**
 * Kéo pháo Điện Biên — game + bảng điểm chạy hoàn toàn trên Google Apps Script.
 * Dự án gồm 3 tệp: Code.gs (tệp này), Index.html (game), Models.html (mô hình 3D).
 * Triển khai thành Ứng dụng web: Thực thi với tư cách: Tôi · Người có quyền truy cập: Bất kỳ ai.
 * Điểm được ghi vào trang tính đầu tiên của Google Sheet chứa dự án này.
 */
const SHEET_ID = '1w2qxu1F4rsiJszCK7m1OgQ4tfQCLDz3PxWA1L9khrzA'; // Google Sheet lưu điểm
const NQ = 15;                        // số câu hỏi mỗi lượt (3 chặng × 5 câu)
const NEV = 6;                        // số sự cố mỗi lượt
const BONUS = 350 + 400;              // thưởng lực lượng (150 + 200) + thưởng bắn trúng tối đa
const MAX_SCORE = NQ * 150 + NEV * 80 + BONUS; // điểm tối đa có thể đạt: 3480

/* ---------- trang game ---------- */
function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'board') return json_({ ok: true, board: board_() });
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Kéo pháo Điện Biên')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- các hàm game gọi qua google.script.run ---------- */
function getModels() {
  return HtmlService.createHtmlOutputFromFile('Models').getContent();
}
function getBoard() {
  return { ok: true, board: board_() };
}
function saveScore(text) {
  let d;
  try { d = typeof text === 'string' ? JSON.parse(text) : text; } catch (err) { return { ok: false, error: 'bad_json' }; }
  return save_(d);
}
// (dự phòng) nhận điểm qua POST nếu game được đặt ở nơi khác
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  return json_(save_(d));
}

/* ---------- lưu & xếp hạng ---------- */
function sheet_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Thời điểm', 'Họ và tên', 'MSSV', 'Điểm', 'Câu đúng', 'Sự cố vượt qua', 'Thời gian (giây)']);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sh.getRange('1:1').setFontWeight('bold');
  }
  return sh;
}

function save_(d) {
  let name = String(d.name || '').replace(/\s+/g, ' ').trim().slice(0, 60);
  const mssv = String(d.mssv || '').toUpperCase().replace(/\s+/g, '');
  const score = Math.round(Number(d.score));
  const right = Math.round(Number(d.right));
  const events = Math.round(Number(d.events) || 0);
  const secs = Math.round(Number(d.secs));
  const valid = name.length >= 2 && /^[A-Z0-9]{5,12}$/.test(mssv) &&
    score >= 0 && score <= MAX_SCORE && right >= 0 && right <= NQ &&
    events >= 0 && events <= NEV && secs >= 30 && secs < 7200 &&
    score <= right * 150 + events * 80 + BONUS;  // điểm không thể vượt quá số câu đúng + sự cố + thưởng cho phép
  if (!valid) return { ok: false, error: 'invalid' };
  if (/^[=+\-@]/.test(name)) name = "'" + name;   // chặn công thức trong ô tên
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([new Date(), name, mssv, score, right, events, secs]);
    CacheService.getScriptCache().remove('board');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, board: board_() };
}

// Mỗi MSSV lấy lượt cao điểm nhất; bằng điểm thì ai nhanh hơn xếp trên.
function board_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('board');
  if (hit) return JSON.parse(hit);
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 7).getValues() : [];
  const best = {};
  rows.forEach(function (r) {
    const id = String(r[2]).toUpperCase().trim();
    if (!id) return;
    const x = { name: String(r[1]).replace(/^'/, ''), mssv: id, score: Number(r[3]) || 0, right: Number(r[4]) || 0, events: Number(r[5]) || 0, secs: Number(r[6]) || 0 };
    const b = best[id];
    if (!b || x.score > b.score || (x.score === b.score && x.secs < b.secs)) best[id] = x;
  });
  const list = Object.keys(best).map(function (k) { return best[k]; })
    .sort(function (a, b) { return b.score - a.score || a.secs - b.secs; })
    .slice(0, 1000);
  cache.put('board', JSON.stringify(list), 5);
  return list;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
