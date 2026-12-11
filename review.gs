/**
 * ONEMILL 고객 리뷰 서버 (구글 앱스 스크립트) — 견적·계약 스크립트와 따로 운영
 * - 구글 시트 "ONEMILL 고객 리뷰"의 [확장 프로그램 → Apps Script]에 붙여 넣어 씀
 * - 고객이 quote.dnalabs.kr/review.html 에서 남긴 리뷰를 시트 "ONEMILL 고객 리뷰"에 모음
 * - 시트의 "공개" 칸을 체크한 리뷰만 quote.dnalabs.kr/reviews.html (홈페이지용 목록)에 보임
 * - 새 리뷰가 오면 hello@dnalabs.kr 로 메일 (스크립트 속성 TELEGRAM_TOKEN·TELEGRAM_CHAT_ID 가 있으면 텔레그램도)
 */
const OWNER_EMAIL = 'hello@dnalabs.kr';
const HEAD = ['접수 시각', '업체', '작성자', '직함', '별점', '후기', '좋았던 점', '홈페이지 주소', '공개 동의', '공개', '접수번호'];
const C = { at: 1, client: 2, name: 3, role: 4, stars: 5, text: 6, tags: 7, site: 8, agree: 9, show: 10, id: 11 };

function props_() { return PropertiesService.getScriptProperties(); }
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheets()[0];
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#eef1f6');
    sh.setColumnWidth(C.text, 420);
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function ts_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); }

function telegram_(text) {
  const p = props_();
  const t = (p.getProperty('TELEGRAM_TOKEN') || '').trim(), c = (p.getProperty('TELEGRAM_CHAT_ID') || '').trim();
  if (!t || !c) return;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + t + '/sendMessage', { method: 'post', contentType: 'application/json',
      muteHttpExceptions: true, payload: JSON.stringify({ chat_id: c, text: text, disable_web_page_preview: true }) });
  } catch (err) {}
}

function submit_(d) {
  if (d.hp) return { ok: true }; // 스팸 로봇 함정 칸
  const client = clean_(d.client, 60), name = clean_(d.name, 30), text = clean_(d.text, 1500);
  const stars = Math.max(1, Math.min(5, parseInt(d.stars, 10) || 0));
  if (!client || !name || text.length < 5 || !d.stars) return { ok: false, error: '업체명·성함·별점·후기를 모두 적어 주세요.' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache = CacheService.getScriptCache(), dup = 'r' + Utilities.base64EncodeWebSafe(client + name).slice(0, 200);
    if (cache.get(dup)) return { ok: false, error: '방금 같은 이름으로 접수되었습니다. 잠시 후 다시 시도해 주세요.' };
    const id = 'V' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
    const sh = sheet_();
    sh.appendRow([ts_(), client, name, clean_(d.role, 30), stars, text, clean_((d.tags || []).join(', '), 200),
      clean_(d.site, 120), d.agree ? '동의' : '비공개 희망', false, id]);
    sh.getRange(sh.getLastRow(), C.show).insertCheckboxes();
    cache.put(dup, '1', 120);
    const msg = '[새 리뷰] ' + client + ' ' + '★'.repeat(stars) + '\n' + name + (d.role ? ' ' + d.role : '') + '\n' + text +
      '\n\n공개 동의: ' + (d.agree ? '예' : '아니오') + '\n시트: ' + sh.getParent().getUrl();
    try { MailApp.sendEmail(OWNER_EMAIL, '[ONEMILL 새 리뷰] ' + client + ' ' + '★'.repeat(stars), msg); } catch (err) {}
    telegram_(msg);
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

// 공개 체크 + 공개 동의한 리뷰만 돌려줌 (작성자 이름은 가운데 글자 가림)
function list_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('list');
  if (hit) return JSON.parse(hit);
  const v = sheet_().getDataRange().getValues(), items = [];
  for (let i = v.length - 1; i > 0; i--) {
    const r = v[i];
    if (r[C.show - 1] !== true || r[C.agree - 1] !== '동의') continue;
    const n = String(r[C.name - 1]);
    items.push({ client: r[C.client - 1], name: n.length > 1 ? n[0] + '*' + (n.length > 2 ? n.slice(2) : '') : n,
      role: r[C.role - 1], stars: Number(r[C.stars - 1]) || 5, text: r[C.text - 1], tags: r[C.tags - 1],
      site: r[C.site - 1], date: String(r[C.at - 1]).slice(0, 10) });
  }
  const res = { ok: true, items: items };
  cache.put('list', JSON.stringify(res), 300);
  return res;
}

// 시트에서 "공개" 체크를 바꾸면 홈페이지 목록에 바로 반영되도록 저장된 목록을 비움
function onEdit() { CacheService.getScriptCache().remove('list'); }

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'setup') { sheet_(); return out_({ ok: true, sheet: sheet_().getParent().getUrl() }); }
  return out_(list_());
}
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'review') return out_(submit_(d));
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
}

// 처음 한 번: 편집기에서 이 함수를 실행하면 시트가 만들어지고 주소가 로그에 나옴
function setup() { Logger.log(sheet_().getParent().getUrl()); }
