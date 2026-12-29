/**
 * 단어 읽기 링크 저장소
 * @OnlyCurrentDoc
 */

// 링크를 만들 때 쓸 비밀번호. 따옴표 안을 원하는 값으로 바꾸세요.
const PASSWORD = '여기에 비밀번호';

const TAB = '링크';
const PAGE = 'https://word.sgenglish.kr/#';
const MAX = 200;
// 열 순서: 저장한 날짜, 주제, 링크 이름, 링크, 넘김 시간(초), 단어 수, 단어, 단어 순서(순서대로/무작위)

function sheet_() { return SpreadsheetApp.getActive().getSheetByName(TAB); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function norm_(s) { return String(s).normalize('NFC').trim().replace(/\s+/g, '-').toLowerCase(); }
function words_(s) { return String(s).split(/[,\n]/).map(function (w) { return w.trim().replace(/\s+/g, ' '); }).filter(String); }

function rows_() {
  const sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 8).getDisplayValues().map(function (r, i) {
    return { row: i + 2, date: r[0], topic: r[1], name: r[2], sec: parseFloat(r[4]) || 1.5, words: words_(r[6]), shuffle: r[7].trim() === '무작위' };
  }).filter(function (r) { return r.name; });
}

// 학생이 링크를 열 때: 이름 하나의 단어만 돌려준다
function doGet(e) {
  const key = norm_((e && e.parameter && e.parameter.name) || '');
  const hit = key && rows_().filter(function (r) { return norm_(r.name) === key; })[0];
  return out_(hit ? { ok: true, sec: hit.sec, shuffle: hit.shuffle, words: hit.words.slice(0, MAX) } : { ok: false, error: 'notfound' });
}

// 만들기 화면: 목록 보기와 저장. 비밀번호가 있어야 한다
function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad' }); }
  if (PASSWORD === '여기에 비밀번호' || !PASSWORD) return out_({ ok: false, error: 'nopassword' });
  if (q.pw !== PASSWORD) { Utilities.sleep(1000); return out_({ ok: false, error: 'password' }); }

  if (q.action === 'list') return out_({ ok: true, items: rows_() });
  if (q.action !== 'save') return out_({ ok: false, error: 'bad' });

  const clean = function (s) { return String(s || '').trim().replace(/^[=+@]+/, ''); };
  const name = clean(q.name).normalize('NFC').replace(/\s+/g, '-');
  const topic = clean(q.topic), sec = Number(q.sec);
  const words = words_((q.words || []).join('\n')).map(clean).filter(String);
  if (!/^[A-Za-z0-9가-힣-]+$/.test(name) || !topic || !(sec >= 0.3 && sec <= 60) || !words.length || words.length > MAX) return out_({ ok: false, error: 'bad' });

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const old = rows_().filter(function (r) { return norm_(r.name) === norm_(name); })[0];
    if (old && !q.overwrite) return out_({ ok: false, error: 'exists', item: old });
    const sh = sheet_(), row = old ? old.row : sh.getLastRow() + 1;
    const date = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const range = sh.getRange(row, 1, 1, 8);
    range.setNumberFormat('@').setWrap(false);
    range.setValues([[date, topic, name, PAGE + encodeURIComponent(name), String(sec), String(words.length), words.join(', '), q.shuffle ? '무작위' : '순서대로']]);
    SpreadsheetApp.flush();
    return out_({ ok: true, items: rows_() });
  } finally { lock.releaseLock(); }
}
