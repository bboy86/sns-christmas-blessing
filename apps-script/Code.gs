/**
 * 2026 SNS 크리스마스 블레싱 - 구글 시트 연결용 Apps Script
 *
 * 시트 구성 (첫 실행 때 자동으로 만들어져요)
 *   시트 이름: 후원
 *   열: 등록시각 | 입금자명 | 금액 | 응원메시지 | 항목
 *   (예전에 만든 시트에는 '항목' 제목이 E열에 자동으로 추가돼요)
 *
 * 관리 방법
 *   - 부적절한 메시지: 해당 줄을 통째로 삭제하면 페이지에서도 사라져요.
 *   - 메시지만 숨기고 금액은 남기려면 응원메시지 칸만 지우세요.
 *   - 금액이 잘못 들어왔으면 금액 칸을 고치면 합계에 바로 반영돼요.
 *   - 항목 칸에 아래 CATS 중 하나를 그대로 적으면 항목별 합계에 들어가요.
 */

const SHEET_NAME = '후원';
const MAX_MESSAGES = 200;      // 페이지에 보여 줄 최신 메시지 수
const MAX_WRITES_PER_MIN = 300; // 1분에 받을 수 있는 최대 등록 수 (봇이 수천 건씩 넣는 것만 막는 넉넉한 값)
const CATS = ['성탄 선물', '따뜻한 한 끼', '사역 준비']; // 후원 항목 (index.html과 같게)

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['등록시각', '입금자명', '금액', '응원메시지', '항목']);
    sh.setFrozenRows(1);
    sh.getRange('C:C').setNumberFormat('#,##0');
  } else if (sh.getRange(1, 5).getValue() === '') {
    sh.getRange(1, 5).setValue('항목');
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 시트 수식으로 해석되지 않도록 앞에 ' 를 붙여요
function safe_(s, max) {
  s = String(s || '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doGet() {
  const sh = sheet_();
  const rows = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    : [];
  let total = 0, count = 0;
  const byCat = {};
  CATS.forEach(function (c) { byCat[c] = 0; });
  const messages = [];
  rows.forEach(function (r) {
    const amount = Number(String(r[2]).replace(/[^0-9]/g, '')) || 0;
    if (!r[1] && !amount) return; // 빈 줄은 건너뛰기
    total += amount;
    count += 1;
    const cat = String(r[4] || '').trim();
    if (byCat.hasOwnProperty(cat)) byCat[cat] += amount;
    const text = String(r[3] || '').replace(/^'/, '').trim();
    if (text) {
      const ts = r[0] instanceof Date ? r[0].toISOString() : String(r[0]);
      messages.push({ text: text, ts: ts }); // 이름은 페이지로 보내지 않아요
    }
  });
  messages.sort(function (a, b) { return a.ts < b.ts ? 1 : -1; });
  return json_({ ok: true, total: total, count: count, byCat: byCat, messages: messages.slice(0, MAX_MESSAGES) });
}

function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request' });
  }
  if (data.website) return json_({ ok: true }); // 자동 등록 봇은 조용히 무시

  const amount = Math.floor(Number(data.amount));
  const name = safe_(data.name, 20);
  const text = safe_(data.text, 200);
  const cat = CATS.indexOf(data.cat) >= 0 ? data.cat : ''; // 예전 페이지에서 오면 빈칸
  if (!name) return json_({ ok: false, error: 'name' });
  if (!(amount >= 1000 && amount <= 10000000)) return json_({ ok: false, error: 'amount' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return json_({ ok: false, error: 'busy' });
  try {
    const cache = CacheService.getScriptCache();
    const key = 'w' + Math.floor(Date.now() / 60000);
    const n = Number(cache.get(key) || 0);
    if (n >= MAX_WRITES_PER_MIN) return json_({ ok: false, error: 'rate' });
    cache.put(key, String(n + 1), 120);

    sheet_().appendRow([new Date(), name, amount, text, cat]);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
