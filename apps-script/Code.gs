/**
 * 단어 읽기 링크 저장소
 * @OnlyCurrentDoc
 */

// 비밀번호와 ElevenLabs 키는 코드가 아니라 [프로젝트 설정 > 스크립트 속성]에 적는다.
//   PASSWORD    : 만들기 화면에 들어갈 때 쓰는 비밀번호
//   ELEVEN_KEY  : ElevenLabs API 키 (지문 읽기 음성을 만들 때 사용)
// 코드를 새 버전으로 바꿔도 이 값들은 그대로 남는다.
const PROPS = PropertiesService.getScriptProperties();
const PASSWORD = PROPS.getProperty('PASSWORD') || '';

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

// 링크 이름에서 끝 번호를 뗀 것이 책 페이지 이름 (wmh1, wmh2 → wmh)
function code_(name) { return norm_(name).replace(/-?\d+$/, ''); }
function book_(topic) { return topic.replace(/[\s\-_.,:·(]*(day|unit|lesson|chapter|part)?\s*\d+\s*(과|강|회|회차|일차|단원|차시)?\s*\)?$/i, '').trim() || topic; }
function num_(name) { return Number((name.match(/\d+$/) || [0])[0]); }

// 학생이 링크를 열 때: 이름이 맞으면 그 단어만, 책 페이지 이름이면 그 책의 목록만 돌려준다
function doGet(e) {
  const key = norm_((e && e.parameter && e.parameter.name) || '');
  if (e && e.parameter && e.parameter.type === 'read') return readGet_(key);
  const all = key ? rows_() : [];
  const hit = all.filter(function (r) { return norm_(r.name) === key; })[0];
  if (!hit) {
    const list = all.filter(function (r) { return code_(r.name) === key && norm_(r.name) !== key; })
      .sort(function (a, b) { return num_(a.name) - num_(b.name); });
    if (list.length) return out_({ ok: true, book: book_(list[0].topic), items: list.map(function (r) { return { name: r.name, topic: r.topic, count: Math.min(r.words.length, MAX), sec: r.sec }; }) });
  }
  return out_(hit ? { ok: true, sec: hit.sec, shuffle: hit.shuffle, words: hit.words.slice(0, MAX) } : { ok: false, error: 'notfound' });
}

// 만들기 화면: 목록 보기와 저장. 비밀번호가 있어야 한다
function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad' }); }
  if (!PASSWORD) return out_({ ok: false, error: 'nopassword' });
  if (q.pw !== PASSWORD) { Utilities.sleep(1000); return out_({ ok: false, error: 'password' }); }

  if (q.action === 'list') return out_({ ok: true, books: true, items: rows_() });
  if (q.action === 'rlist') return out_({ ok: true, v: 2, items: readRows_() });
  if (q.action === 'rsave') return readSave_(q);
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

/* ---------- 지문 읽기 (word.sgenglish.kr/read/) ---------- */

const RTAB = '지문';
const RPAGE = 'https://word.sgenglish.kr/read/#';
const RMAX = 3000;
const RHEAD = ['저장한 날짜', '주제', '링크 이름', '링크', '지문 제목', '지문', '목소리', '말하기 속도', '혼자 읽는 시간(초, 빈칸은 자동)', '음성 파일 ID', '음성을 만든 속도'];
const VOICES = {
  bella: 'hpp4J3VqNfWAUOO0d1Us', matilda: 'XrExE9yKIg1WjnnlVkGX', eric: 'cjVigY5qzO86Huf0OWal', chris: 'iP95p4xoKVk53GoZ742B',
  alice: 'Xb7hH8MSUJpSbSDYk0k2', george: 'JBFqnCBsd6RMkjVDRZzb'
};

// 처음 한 번 실행: 권한 승인, '지문' 탭과 음성 폴더 만들기, 키 확인(약 6크레딧 사용)
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(RTAB)) {
    const sh = ss.insertSheet(RTAB, ss.getNumSheets());
    sh.getRange(1, 1, 1, RHEAD.length).setValues([RHEAD]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#404600');
    sh.setFrozenRows(1);
    sh.setColumnWidth(4, 320).setColumnWidth(6, 420);
  }
  folder_();
  if (!PASSWORD) throw new Error('스크립트 속성에 PASSWORD가 없습니다.');
  speak_('Hello.', 'bella', 1);
  console.log('준비가 끝났습니다. 이제 새 버전으로 배포하세요.');
}

function folder_() {
  const id = PROPS.getProperty('AUDIO_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) {} }
  const f = DriveApp.createFolder('지문 읽기 음성');
  PROPS.setProperty('AUDIO_FOLDER', f.getId());
  return f;
}

function speak_(text, voice, speed) {
  const key = PROPS.getProperty('ELEVEN_KEY');
  if (!key) throw new Error('nokey');
  const res = UrlFetchApp.fetch('https://api.elevenlabs.io/v1/text-to-speech/' + VOICES[voice] + '?output_format=mp3_44100_64', {
    method: 'post', contentType: 'application/json', headers: { 'xi-api-key': key.trim() }, muteHttpExceptions: true,
    payload: JSON.stringify({ text: text, model_id: 'eleven_multilingual_v2', voice_settings: { stability: 0.6, similarity_boost: 0.75, speed: speed } })
  });
  const code = res.getResponseCode();
  if (code !== 200) {
    const body = res.getContentText();
    console.error('ElevenLabs ' + code + ' ' + body.slice(0, 500));
    throw new Error(/quota|credit/i.test(body) ? 'quota' : (code === 401 || code === 403) ? 'badkey' : 'tts');
  }
  return res.getBlob();
}

function readRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(RTAB);
  if (!sh) return [];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, RHEAD.length).getDisplayValues().map(function (r, i) {
    return { row: i + 2, date: r[0], topic: r[1], name: r[2], title: r[4], text: r[5], voice: r[6], speed: parseFloat(r[7]) || 1, solo: parseFloat(r[8]) || 0, file: r[9], made: parseFloat(r[10]) || parseFloat(r[7]) || 1 };
  }).filter(function (r) { return r.name; });
}

function readGet_(key) {
  const all = key ? readRows_() : [];
  const hit = all.filter(function (r) { return norm_(r.name) === key; })[0];
  if (!hit) {
    const list = all.filter(function (r) { return code_(r.name) === key; }).sort(function (a, b) { return num_(a.name) - num_(b.name); });
    if (list.length) return out_({ ok: true, book: book_(list[0].topic), items: list.map(function (r) { return { name: r.name, topic: r.topic }; }) });
    return out_({ ok: false, error: 'notfound' });
  }
  const audio = Utilities.base64Encode(DriveApp.getFileById(hit.file).getBlob().getBytes());
  return out_({ ok: true, title: hit.title, text: hit.text, solo: hit.solo, rate: hit.speed / hit.made, audio: audio });
}

function readSave_(q) {
  const clean = function (s) { return String(s || '').replace(/\r/g, '').trim().replace(/^[=+@]+/, ''); };
  const name = clean(q.name).normalize('NFC').replace(/\s+/g, '-');
  const topic = clean(q.topic), title = clean(q.title), text = clean(q.text), speed = Number(q.speed), solo = Number(q.solo) || 0;
  if (!/^[A-Za-z0-9가-힣-]+$/.test(name) || !topic || !text || text.length > RMAX || !VOICES[q.voice] || !(speed >= 0.7 && speed <= 1.2) || !(solo === 0 || (solo >= 5 && solo <= 900))) return out_({ ok: false, error: 'bad' });
  if (!SpreadsheetApp.getActive().getSheetByName(RTAB)) return out_({ ok: false, error: 'nosetup' });
  const at = function (rows, n) { return rows.filter(function (r) { return norm_(r.name) === norm_(n); })[0]; };
  const pick = function (rows) {
    const from = q.from ? at(rows, q.from) : null, same = at(rows, name);
    if (q.from && !from) return { error: 'gone' };
    if (from && same && same.row !== from.row) return { error: 'exists', item: same };   // 이름 바꾸기: 다른 링크를 덮지 않는다
    if (!from && same && !q.overwrite) return { error: 'exists', item: same };
    return { old: from || same };
  };
  const first = readRows_();
  let p = pick(first);
  if (p.error) return out_({ ok: false, error: p.error, item: p.item });

  // 같은 지문과 목소리로 만든 음성이 있으면 그대로 쓴다. 속도는 재생할 때 맞추므로 음성은 늘 보통 속도로 만든다
  const has = first.filter(function (r) { return r.file && r.text === text && r.voice === q.voice; });
  const keep = has.filter(function (r) { return p.old && r.row === p.old.row; })[0] || has[0];
  let file, made;
  if (keep) { file = keep.file; made = keep.made; }
  else {
    try { file = folder_().createFile(speak_(text, q.voice, 1).setName(name + '.mp3')).getId(); made = 1; }
    catch (err) { return out_({ ok: false, error: /^(nokey|quota|badkey|tts)$/.test(err.message) ? err.message : 'tts' }); }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    p = pick(readRows_());
    if (p.error) return out_({ ok: false, error: p.error, item: p.item });
    const sh = SpreadsheetApp.getActive().getSheetByName(RTAB), old = p.old, row = old ? old.row : sh.getLastRow() + 1;
    sh.getRange(1, 1, 1, RHEAD.length).setValues([RHEAD]);
    const range = sh.getRange(row, 1, 1, RHEAD.length);
    range.setNumberFormat('@').setWrap(false);
    range.setValues([[Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), topic, name, RPAGE + encodeURIComponent(name), title, text, q.voice, String(speed), solo ? String(solo) : '', file, String(made)]]);
    SpreadsheetApp.flush();
    const items = readRows_();
    if (old && old.file && !items.some(function (r) { return r.file === old.file; })) { try { DriveApp.getFileById(old.file).setTrashed(true); } catch (err) {} }
    return out_({ ok: true, v: 2, items: items });
  } finally { lock.releaseLock(); }
}
