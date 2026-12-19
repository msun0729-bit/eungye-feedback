/**
 * 은계더(THE)최강학원 · 주간 피드백 리뷰 (구글 시트 + Apps Script 웹앱)
 *
 * 시트 3개를 씁니다.
 *  - 선생님: 이름 | 역할(원장/선생님) | 접속코드
 *  - 학생:   id | 이름 | 학년 | 반 | 담임 | 교재
 *  - 피드백: 학생·주차별 기록 한 줄
 *
 * 이 파일 하나에 화면까지 들어 있습니다. 웹 앱으로 배포하면 나오는 주소가 선생님용 주소입니다.
 * (GitHub Pages를 쓸 때는 같은 화면이 doPost로 이 스크립트와 연결됩니다.)
 * 선생님은 본인이 담임인 학생만 보고, 원장은 전체를 보고 승인·수정 요청을 합니다.
 */

const SH = { T: '선생님', S: '학생', F: '피드백' };
const HEAD = {
  '선생님': ['이름', '역할', '접속코드'],
  '학생': ['id', '이름', '학년', '반', '담임', '교재'],
  '피드백': ['key', 'week', 'sid', 'progress', 'good', 'issue', 'next', 'hw', 'draft', 'status', 'comment', 'updatedAt', 'updatedBy', 'sentAt']
};
const OWNER = '원장';
const TEXT_FIELDS = ['progress', 'good', 'issue', 'next', 'hw', 'draft'];

/* ---------- 처음 설정 (편집기에서 setup을 골라 실행) ---------- */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    // script.google.com에서 따로 만든 프로젝트라 붙어 있는 시트가 없을 때: 새 시트를 만들어 연결
    const id = props.getProperty('SHEET_ID');
    ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('주간 피드백 리뷰');
    Logger.log('기록용 시트 주소: ' + ss.getUrl());
  }
  props.setProperty('SHEET_ID', ss.getId());
  Object.keys(HEAD).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    // 모든 칸을 글자로 저장 (날짜·수식으로 바뀌지 않게)
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@');
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEAD[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEAD[name].length).setFontWeight('bold');
    }
  });
  const t = ss.getSheetByName(SH.T);
  if (t.getLastRow() < 2) t.appendRow(['원장', OWNER, '']);
  const def = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  makeCodes();
  alert_('처음 설정이 끝났어요. 시트 아래쪽 탭에서 「선생님」「학생」「피드백」을 확인해 주세요.\n시트 주소: ' + ss.getUrl());
}

function makeCodes() {
  const sh = sheet_(SH.T);
  const v = sh.getDataRange().getValues();
  const used = {};
  v.slice(1).forEach(function (r) { used[String(Number(str_(r[2]))) ] = 1; used[str_(r[2]).trim().toUpperCase()] = 1; });
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] && !v[i][2]) {
      let c;
      do { c = newCode_(); } while (used[c] || used[String(Number(c))]);
      used[c] = 1; used[String(Number(c))] = 1;
      sh.getRange(i + 1, 3).setValue(c);
      if (!v[i][1]) sh.getRange(i + 1, 2).setValue('선생님');
      Logger.log(v[i][0] + ' 접속코드: ' + c);
      n++;
    }
  }
  alert_(n ? '접속코드 ' + n + '개를 만들었어요. 「선생님」 시트에서 확인해 각자에게 따로 전해 주세요.' : '새로 만들 접속코드가 없어요. 「선생님」 시트에 이름을 먼저 적어 주세요.');
}

/** 시트 화면이면 알림 창, 편집기에서 실행했으면 실행 로그에 남깁니다. */
function alert_(m) {
  try { SpreadsheetApp.getUi().alert(m); } catch (e) { Logger.log(m); }
}

function onOpen() {
  try { SpreadsheetApp.getUi(); } catch (e) {
    Logger.log('이 함수는 시트를 열 때 메뉴를 만드는 함수예요. 편집기 위쪽 함수 목록에서 「setup」을 골라 실행해 주세요.');
    return;
  }
  SpreadsheetApp.getUi().createMenu('피드백 리뷰')
    .addItem('1. 처음 설정', 'setup')
    .addItem('2. 선생님 접속코드 만들기', 'makeCodes')
    .addItem('3. AI 초안용 API 키 등록', 'setApiKey')
    .addToUi();
}

function setApiKey() {
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {
    Logger.log('API 키 등록은 시트 화면 메뉴(피드백 리뷰 → 3)에서 하거나, 편집기 왼쪽 톱니(프로젝트 설정) → 스크립트 속성에 이름 ANTHROPIC_API_KEY로 추가해 주세요.');
    return;
  }
  const r = ui.prompt('AI 초안용 API 키', 'Claude Console(console.anthropic.com)에서 만든 API 키를 붙여 넣어 주세요.\n비워 두고 확인을 누르면 키를 지웁니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim();
  const p = PropertiesService.getScriptProperties();
  if (k) p.setProperty('ANTHROPIC_API_KEY', k); else p.deleteProperty('ANTHROPIC_API_KEY');
  ui.alert(k ? '등록했어요. 화면을 새로고침하면 「초안 만들기」 버튼이 보입니다.' : 'API 키를 지웠어요.');
}

/* ---------- 웹앱 ---------- */

function doGet() {
  return HtmlService.createHtmlOutput(PAGE_HTML)
    .setTitle('주간 피드백 리뷰 · 은계더(THE)최강학원')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** GitHub Pages 화면이 보내는 요청을 받는 곳 */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    out = { ok: api(b.code, b.action, b.p) };
  } catch (err) {
    out = { err: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 화면에서 부르는 단 하나의 입구. 모든 요청에서 접속코드를 확인합니다. */
function api(code, action, p) {
  if (action === 'names') return names_();
  const me = auth_(code);
  p = p || {};
  switch (action) {
    case 'me': return { name: me.name, role: me.role, ai: !!apiKey_() };
    case 'load': return load_(me, p.week);
    case 'save': return save_(me, p.week, p.sid, p.patch || {});
    case 'prev': return prev_(me, p.sid, p.week);
    case 'draft': return draft_(me, p);
    case 'addStudents': owner_(me); return addStudents_(p.rows || []);
    case 'deleteStudent': owner_(me); return deleteStudent_(p.sid);
  }
  throw new Error('알 수 없는 요청이에요.');
}

/* ---------- 내부 ---------- */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(n) {
  const s = ss_().getSheetByName(n);
  if (!s) throw new Error('「' + n + '」 시트가 없어요. 시트 메뉴에서 「처음 설정」을 먼저 실행해 주세요.');
  return s;
}
function apiKey_() { return PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY'); }
function newCode_() {
  // 6자리 숫자 (0으로 시작해도 됨)
  let c = '';
  for (let i = 0; i < 6; i++) c += Math.floor(Math.random() * 10);
  return c;
}
function sameCode_(a, b) {
  const x = str_(a).trim().toUpperCase(), y = str_(b).trim().toUpperCase();
  if (x === y) return true;
  // 시트에 숫자로 저장돼 앞의 0이 빠진 경우 (예: 0620 → 620)
  return /^\d+$/.test(x) && /^\d+$/.test(y) && Number(x) === Number(y);
}
function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

/** 로그인 화면의 선생님 목록 (이름만). 코드가 있는 사람만 보입니다. */
function names_() {
  return sheet_(SH.T).getDataRange().getValues().slice(1)
    .filter(function (r) { return str_(r[0]).trim() && str_(r[2]).trim(); })
    .map(function (r) { return str_(r[0]).trim(); });
}

/** cred: { name, code } (이름을 고르고 코드를 넣은 경우) 또는 코드 문자열(예전 방식) */
function auth_(cred) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 30) throw new Error('접속 시도가 너무 많아요. 10분 뒤에 다시 해 주세요.');
  const byName = cred && typeof cred === 'object';
  const name = byName ? String(cred.name || '').trim() : '';
  const c = String(byName ? cred.code : cred || '').trim().toUpperCase();
  if (c.length >= 4 && (!byName || name)) {
    const v = sheet_(SH.T).getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      const rowName = str_(v[i][0]).trim();
      if (!rowName || !str_(v[i][2]).trim()) continue;
      if (byName && rowName !== name) continue;
      if (sameCode_(v[i][2], c)) {
        return { name: rowName, role: str_(v[i][1]).trim() === OWNER ? OWNER : '선생님' };
      }
    }
  }
  cache.put('fails', String(fails + 1), 600);
  throw new Error(byName ? '이름과 접속코드가 맞지 않아요.' : '접속코드가 맞지 않아요.');
}
function owner_(me) { if (me.role !== OWNER) throw new Error('원장만 할 수 있어요.'); }

function students_() {
  const v = sheet_(SH.S).getDataRange().getValues();
  return v.slice(1).filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { id: str_(r[0]), name: str_(r[1]), grade: str_(r[2]), cls: str_(r[3]), teacher: str_(r[4]).trim(), book: str_(r[5]) };
  });
}
function visible_(me) {
  const all = students_();
  return me.role === OWNER ? all : all.filter(function (s) { return s.teacher === me.name; });
}
function rows_() {
  const sh = sheet_(SH.F);
  const v = sh.getDataRange().getValues();
  const h = HEAD[SH.F];
  return v.slice(1).map(function (r, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = str_(r[j]); });
    return o;
  });
}
function clean_(o) {
  const r = {};
  HEAD[SH.F].forEach(function (k) { r[k] = o[k] || ''; });
  delete r.key;
  return r;
}

function load_(me, week) {
  const ss = visible_(me);
  const ids = {};
  ss.forEach(function (s) { ids[s.id] = 1; });
  const fb = {};
  rows_().forEach(function (r) { if (r.week === week && ids[r.sid]) fb[r.sid] = clean_(r); });
  const teachers = me.role === OWNER
    ? sheet_(SH.T).getDataRange().getValues().slice(1).map(function (r) { return str_(r[0]).trim(); }).filter(String)
    : [];
  return { students: ss, fb: fb, teachers: teachers };
}

function save_(me, week, sid, patch) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(week))) throw new Error('주차 정보가 잘못됐어요.');
  if (!visible_(me).some(function (s) { return s.id === sid; })) throw new Error('담당 학생이 아니에요.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const key = week + '_' + sid;
    const all = rows_();
    const cur = all.filter(function (r) { return r.key === key; })[0] || { key: key, week: week, sid: sid, status: 'none' };
    const next = {};
    Object.keys(cur).forEach(function (k) { next[k] = cur[k]; });
    TEXT_FIELDS.forEach(function (f) { if (typeof patch[f] === 'string') next[f] = patch[f].slice(0, 5000); });

    if (typeof patch.comment === 'string' && me.role === OWNER) next.comment = patch.comment.slice(0, 2000);

    let st = patch.status;
    if (st) {
      const allowed = me.role === OWNER
        ? ['none', 'draft', 'review', 'revise', 'ok', 'sent']
        : ['draft', 'review', 'sent'];
      if (allowed.indexOf(st) < 0) throw new Error('이 단계는 원장만 바꿀 수 있어요.');
      if (st === 'sent' && cur.status !== 'ok' && me.role !== OWNER) throw new Error('승인된 문구만 발송 완료로 표시할 수 있어요.');
      if (me.role !== OWNER && st === 'draft' && (cur.status === 'ok' || cur.status === 'sent')) throw new Error('승인된 문구는 원장이 되돌릴 수 있어요.');
      next.status = st;
      if (st === 'sent') next.sentAt = new Date().toISOString();
    } else {
      // 승인 뒤 문구를 고치면 다시 검토로
      if (cur.status === 'ok' && next.draft !== cur.draft) next.status = 'review';
    }
    if ((next.status || 'none') === 'none' && TEXT_FIELDS.some(function (f) { return next[f]; })) next.status = 'draft';
    next.updatedAt = new Date().toISOString();
    next.updatedBy = me.name;

    const row = HEAD[SH.F].map(function (k) { return next[k] || ''; });
    const sh = sheet_(SH.F);
    if (cur._row) sh.getRange(cur._row, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return clean_(next);
  } finally {
    lock.releaseLock();
  }
}

function prev_(me, sid, week) {
  if (!visible_(me).some(function (s) { return s.id === sid; })) return null;
  const p = rows_().filter(function (r) { return r.sid === sid && r.week < week; })
    .sort(function (a, b) { return b.week < a.week ? -1 : 1; })[0];
  return p ? { week: p.week, next: p.next, issue: p.issue } : null;
}

/** rows: [[이름, 학년, 담임, 지정교재], ...] */
function addStudents_(rows) {
  const sh = sheet_(SH.S);
  // 예전에 만든 시트에는 「교재」 제목 칸이 없을 수 있어 채워 둡니다.
  if (!str_(sh.getRange(1, 6).getValue())) sh.getRange(1, 6).setValue('교재').setFontWeight('bold');
  const t = function (v) { return String(v || '').trim().slice(0, 100); };
  const out = rows.filter(function (r) { return r && t(r[0]); }).slice(0, 300).map(function (r) {
    return ['s' + Utilities.getUuid().slice(0, 8), t(r[0]), t(r[1]), '', t(r[2]), t(r[3])];
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, 6).setNumberFormat('@').setValues(out);
  return out.length;
}

function deleteStudent_(sid) {
  const sh = sheet_(SH.S);
  const v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (str_(v[i][0]) === sid) sh.deleteRow(i + 1);
  return true;
}

/* ---------- AI 초안 (Claude API) ---------- */

const SYSTEM_PROMPT = [
  "당신은 시흥 은계지구의 초·중등 수학학원 '은계더(THE)최강학원'의 담임 선생님입니다.",
  '선생님이 남긴 수업 기록만 사용해, 학부모님께 보낼 이번 주 피드백 카톡 문구를 씁니다.',
  '',
  '규칙',
  '- 실제 담임이 평소에 보내는 말투로, 존댓말이되 딱딱하지 않고 담백하게.',
  '- 첫 줄은 짧은 인사("안녕하세요 어머님, ○○ 담임입니다." 정도). 학부모 호칭은 \'어머님\'.',
  '- 이번 주 아이가 잘한 점이나 실제로 관찰한 장면을 먼저 전하기. 아이가 세운 식이나 설명한 말이 기록에 있으면 그 장면을 살리기.',
  '- 이어서 남은 실수나 어려움을 짚고, 수업에서 어떻게 다시 지도했는지(풀이 다시 쓰기, 유사 문제 확인 등) 쓰기.',
  '- 마지막에 다음 수업에서 챙길 내용을 짧게.',
  '- 기록에 없는 점수, 오답 개수, 아이의 말, 성적 변화, 학부모 반응은 절대 지어내지 않기.',
  "- '체계적인 관리', '맞춤', '차별화', '최선을 다하겠습니다' 같은 어디서나 쓰는 말, 과장, 억지 감동은 쓰지 않기.",
  '- 이모지는 쓰지 않거나 1개까지. 300~450자.',
  '- 바로 복사해서 보낼 수 있는 본문만 출력하기. 제목, 따옴표, 설명, 마크다운 기호 없이.'
].join('\n');

function draft_(me, p) {
  const key = apiKey_();
  if (!key) throw new Error('AI 초안 기능이 꺼져 있어요. 원장님이 시트 메뉴에서 API 키를 등록해야 해요.');
  const s = visible_(me).filter(function (x) { return x.id === p.sid; })[0];
  if (!s) throw new Error('담당 학생이 아니에요.');
  const f = p.fields || {};
  const v = function (k) { return String(f[k] || '').trim().slice(0, 2000) || '(기록 없음)'; };
  let user = '학생: ' + s.name + ' (' + ([s.grade, s.cls].filter(String).join(' ') || '학년 미기재') + ')\n' +
    (s.book ? '지정교재: ' + s.book + '\n' : '') +
    '이번 주 진도·단원: ' + v('progress') + '\n' +
    '잘한 점·관찰한 장면: ' + v('good') + '\n' +
    '남은 실수·어려움과 지도: ' + v('issue') + '\n' +
    '다음 수업에서 챙길 것: ' + v('next') + '\n' +
    '숙제·태도: ' + v('hw');
  if (p.comment && p.current) {
    user += '\n\n지금 문구에 대한 원장의 수정 요청: ' + String(p.comment).slice(0, 2000) +
      '\n지금 문구:\n' + String(p.current).slice(0, 3000) + '\n수정 요청을 반영해 다시 써 주세요.';
  }

  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      'x-api-key': key,
      'anthropic-version': '2026-10-21',
      'anthropic-beta': 'server-side-fallback-2026-07-01'
    },
    payload: JSON.stringify({
      model: 'claude-opus-5-5',
      max_tokens: 8000,
      output_config: { effort: 'medium' },
      fallbacks: 'default',
      system: SYSTEM_PROMPT,
      messages: [{ role: 'user', content: user }]
    })
  });
  const code = res.getResponseCode();
  let body = {};
  try { body = JSON.parse(res.getContentText()); } catch (e) { /* 아래에서 처리 */ }
  if (code !== 200) {
    const msg = body && body.error && body.error.message ? body.error.message : ('HTTP ' + code);
    if (code === 401) throw new Error('API 키가 맞지 않아요. 원장님이 키를 다시 등록해 주세요.');
    if (code === 429 || code === 529) throw new Error('요청이 몰렸어요. 잠시 뒤 다시 눌러 주세요.');
    throw new Error('초안을 만들지 못했어요: ' + msg);
  }
  if (body.stop_reason === 'refusal') throw new Error('이 기록으로는 초안을 만들 수 없었어요. 직접 써 주세요.');
  const text = (body.content || []).filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; }).join('').trim();
  if (!text) throw new Error('초안이 비어 있어요. 다시 눌러 주세요.');
  return text;
}

/* ---------- 화면 (tools/build.py가 index.html로 자동 생성, 직접 고치지 마세요) ---------- */
const PAGE_HTML = "<!DOCTYPE html>\n<html lang=\"ko\">\n<head>\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>주간 피드백 리뷰 · 은계더(THE)최강학원<\/title>\n<meta name=\"robots\" content=\"noindex\">\n<meta charset=\"utf-8\">\n<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n<link href=\"https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+KR:wght@400;500;700&display=swap\" rel=\"stylesheet\">\n<style>\n:root{color-scheme:light dark;\n--bg:light-dark(#ffffff,#0f1626);--panel:light-dark(#f4f5f8,#172036);--line:light-dark(#dfe2e9,#2a3550);\n--ink:light-dark(#141b2d,#eef1f7);--mute:light-dark(#5b6478,#a3adc2);\n--navy:light-dark(#14213d,#0a1120);--gold:light-dark(#b8901f,#e0b84a);--onnavy:#f5f1e6;\n--red:light-dark(#c0392b,#ff7b6b);--green:light-dark(#2e7d4f,#6fd39b);--blue:light-dark(#2b5fb8,#7fa8ff)}\n:root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}\n*{box-sizing:border-box;min-width:0}\nbody{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 \"IBM Plex Sans KR\",system-ui,sans-serif;overflow-x:clip}\nbutton,input,textarea,select{font:inherit;color:inherit}\nbutton{cursor:pointer;border:1px solid var(--line);background:var(--bg);border-radius:8px;padding:9px 14px;min-height:44px}\nbutton:focus-visible,input:focus-visible,textarea:focus-visible,select:focus-visible{outline:3px solid var(--gold);outline-offset:1px}\nbutton:disabled{opacity:.45;cursor:not-allowed}\n.pri{background:var(--navy);color:var(--onnavy);border-color:var(--navy)}\n:root[data-theme=dark] .pri{background:var(--gold);color:#141b2d;border-color:var(--gold)}\n@media(prefers-color-scheme:dark){:root:not([data-theme=light]) .pri{background:var(--gold);color:#141b2d;border-color:var(--gold)}}\n.gold{background:var(--gold);color:#141b2d;border-color:var(--gold);font-weight:700}\n.warn{color:var(--red);border-color:var(--red)}\ntextarea,input,select{width:100%;border:1px solid var(--line);background:var(--bg);border-radius:8px;padding:10px 12px;font-size:16px}\ntextarea{resize:vertical;line-height:1.6}\nlabel{display:block;font-weight:500;font-size:14px;margin:14px 0 6px}\nlabel small{font-weight:400;color:var(--mute)}\nheader{background:var(--navy);color:var(--onnavy);padding:18px max(16px,calc((100% - 1240px)/2)) 16px}\n.top{display:flex;flex-wrap:wrap;gap:12px 20px;align-items:center;justify-content:space-between}\n.brand{font-size:13px;opacity:.75;margin:0}\nh1{font-size:clamp(26px,4vw,36px);line-height:1.1;margin:2px 0 0}\n.wk{display:flex;align-items:center;gap:6px}\n.wk button{background:transparent;color:var(--onnavy);border-color:#ffffff40;min-width:44px}\n.wk b{min-width:13em;text-align:center;font-weight:500}\n.bar{display:flex;height:12px;border-radius:6px;overflow:hidden;background:#ffffff22;margin-top:16px}\n.bar i{display:block;height:100%}\n.legend{display:flex;flex-wrap:wrap;gap:4px 16px;font-size:13px;margin-top:8px;opacity:.9}\n.legend span::before{content:\"\";display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px;background:var(--c)}\nnav{display:flex;flex-wrap:wrap;gap:8px;margin-top:14px}\nnav button{background:transparent;color:var(--onnavy);border-color:#ffffff40;padding:6px 14px}\nnav button[aria-pressed=true]{background:var(--gold);color:#141b2d;border-color:var(--gold);font-weight:700}\nnav select{width:auto;background:transparent;color:var(--onnavy);border-color:#ffffff40;min-height:44px}\nnav select option{color:#141b2d}\nmain{max-width:1240px;margin:0 auto;padding:16px;display:grid;grid-template-columns:minmax(0,320px) minmax(0,1fr);gap:20px;align-items:start}\n.list{display:flex;flex-direction:column;gap:6px}\n.item{display:flex;justify-content:space-between;align-items:center;gap:10px;text-align:left;width:100%;background:var(--panel);border:1px solid transparent}\n.item[aria-current=true]{border-color:var(--gold);background:var(--bg);box-shadow:0 0 0 2px var(--gold) inset}\n.item small{display:block;color:var(--mute);font-size:13px}\n.chip{flex:none;font-size:13px;padding:2px 9px;border-radius:99px;border:1px solid var(--c);color:var(--c);white-space:nowrap}\n.ed{background:var(--panel);border-radius:12px;padding:20px}\n.ed h2{font-size:24px;margin:0;line-height:1.2}\n.ed h3{font-size:17px;margin:26px 0 0;padding-top:18px;border-top:1px solid var(--line)}\n.steps{display:flex;flex-wrap:wrap;gap:4px;margin:12px 0 4px}\n.steps span{font-size:13px;padding:4px 10px;border-radius:6px;background:var(--bg);color:var(--mute)}\n.steps span.on{background:var(--navy);color:var(--onnavy);font-weight:700}\n.steps span.done{color:var(--ink)}\n.row{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px;align-items:center}\n.grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:0 16px}\n.checks{list-style:none;padding:0;margin:10px 0 0;font-size:14px}\n.checks li{padding:3px 0}\n.checks .bad{color:var(--red)}.checks .good{color:var(--green)}\n.prev{background:var(--bg);border-left:4px solid var(--gold);padding:10px 14px;border-radius:0 8px 8px 0;font-size:14px;margin-top:14px;white-space:pre-wrap}\n.note{background:var(--bg);border:1px solid var(--red);color:var(--ink);padding:10px 14px;border-radius:8px;margin-top:12px;white-space:pre-wrap}\n.empty{color:var(--mute);padding:30px 10px;text-align:center}\n.back{display:none}\n.mgr{grid-column:1/-1;max-width:820px}\n.mgr table{width:100%;border-collapse:collapse;margin-top:16px;font-size:15px}\n.mgr td,.mgr th{border-bottom:1px solid var(--line);padding:8px 6px;text-align:left}\n.mgr th{font-weight:500;color:var(--mute);font-size:13px}\n.muted{color:var(--mute);font-size:14px}\n#toast{position:fixed;left:50%;bottom:20px;transform:translateX(-50%);background:var(--navy);color:var(--onnavy);padding:10px 18px;border-radius:8px;font-size:14px;opacity:0;pointer-events:none;transition:opacity .2s}\n#toast.show{opacity:1}\n@media(prefers-reduced-motion:reduce){#toast{transition:none}}\n@media(max-width:800px){main{grid-template-columns:minmax(0,1fr)}\nbody.has-sel .list,body.has-sel #filters{display:none}body:not(.has-sel) .ed{display:none}.back{display:inline-block;margin-bottom:10px}}\n@media(max-width:600px){table{font-size:13px}.stack thead{display:none}.stack tr{display:grid;padding-block:10px}.stack td{display:flow-root;border:0;padding:3px 0;padding-inline-start:8em;text-align:start}.stack td::before{content:attr(data-l);float:inline-start;width:7.5em;margin-inline-start:-8em;white-space:normal}.stack td:empty{display:none}}\n<\/style>\n<style>\n.login{max-width:420px;margin:8vh auto;padding:28px;background:var(--panel);border-radius:12px}\n.login h2{margin:0 0 6px;font-size:24px}\n.who{font-size:14px;opacity:.85}\n.who button{background:transparent;color:var(--onnavy);border-color:#ffffff40;padding:4px 12px;min-height:36px;margin-left:8px}\n.card{background:var(--panel);border-radius:12px;padding:16px 18px;margin-top:16px}\n.card h3{margin:0 0 10px;font-size:18px}\n.one{display:grid;grid-template-columns:minmax(0,1.4fr) minmax(0,.8fr) minmax(0,1fr);gap:10px}\n.one #nBook{grid-column:1/3}\n@media(max-width:520px){.one{grid-template-columns:minmax(0,1fr) minmax(0,1fr)}.one #nName{grid-column:1/-1}.one #nBook{grid-column:1/-1}.one #addOne{grid-column:1/-1}}\n.ro{background:var(--bg);border:1px solid var(--line);border-radius:8px;padding:10px 12px;white-space:pre-wrap;min-height:44px}\n<\/style>\n<\/head>\n<body>\n<header>\n  <div class=\"top\">\n    <div><p class=\"brand\">은계더(THE)최강학원<\/p><h1>주간 피드백 리뷰<\/h1><\/div>\n    <div class=\"wk\" id=\"wkBox\" hidden><button id=\"prevWk\" aria-label=\"지난주\">◀<\/button><b id=\"wkLabel\"><\/b><button id=\"nextWk\" aria-label=\"다음 주\">▶<\/button><\/div>\n  <\/div>\n  <div id=\"topMore\" hidden>\n    <div class=\"bar\" id=\"bar\"><\/div>\n    <div class=\"legend\" id=\"legend\"><\/div>\n    <nav id=\"filters\">\n      <button data-v=\"all\">전체<\/button>\n      <button data-v=\"todo\">작성할 것<\/button>\n      <button data-v=\"review\">검토 대기<\/button>\n      <button data-v=\"send\">발송 대기<\/button>\n      <select id=\"teacher\" aria-label=\"담임 선택\" hidden><option value=\"\">담임 전체<\/option><\/select>\n      <button data-v=\"mgr\" id=\"mgrBtn\" hidden>학생 관리<\/button>\n      <button id=\"refresh\">새로고침<\/button>\n    <\/nav>\n    <p class=\"who\" id=\"who\"><\/p>\n  <\/div>\n<\/header>\n<main id=\"main\">\n  <form class=\"login\" id=\"login\">\n    <h2>선생님을 고르고 접속코드를 넣어 주세요<\/h2>\n    <p class=\"muted\" style=\"margin:0\">접속코드는 원장님께 받은 번호예요. 이 기기에서는 다음부터 자동으로 들어옵니다.<\/p>\n    <label for=\"whoSel\">선생님<\/label>\n    <select id=\"whoSel\"><option value=\"\">불러오는 중…<\/option><\/select>\n    <label for=\"code\">접속코드<\/label>\n    <input id=\"code\" type=\"password\" inputmode=\"numeric\" autocomplete=\"off\" autocapitalize=\"characters\" spellcheck=\"false\">\n    <div class=\"row\"><button class=\"pri\" type=\"submit\" id=\"loginBtn\">들어가기<\/button><span class=\"muted\" id=\"loginMsg\"><\/span><\/div>\n  <\/form>\n<\/main>\n<div id=\"toast\" role=\"status\"><\/div>\n<script>\n{\nconst $=id=>document.getElementById(id);\nconst esc=s=>String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c]));\nconst ST={none:'작성 전',draft:'작성 중',review:'검토 요청',revise:'수정 요청',ok:'승인',sent:'발송 완료'};\nconst COL={none:'#8a93a6',draft:'#2b5fb8',review:'#b8901f',revise:'#c0392b',ok:'#2e7d4f',sent:'#4a3f8f'};\nconst ORDER=['none','draft','review','revise','ok','sent'];\nconst REC=[\n  ['progress','이번 주 진도·단원','예: 3-2 분수 — 분모가 같은 분수의 덧셈'],\n  ['good','잘한 점·관찰한 장면','예: 식을 세운 뒤 “왜 더했는지”를 자기 말로 설명함'],\n  ['issue','남은 실수·어려움, 어떻게 지도했는지','예: 단위분수 크기 비교에서 분모가 크면 큰 수라고 답함 → 색종이로 다시 확인'],\n  ['next','다음 수업에서 챙길 것','예: 오답 2번 풀이 다시 쓰기, 유사 문제로 확인'],\n  ['hw','숙제·태도 메모','선택']\n];\nconst TF=[...REC.map(r=>r[0]),'draft'];\nconst CLICHE=['체계적','맞춤','차별화','최선을 다','최고의','완벽','무조건','반드시','100%','놀라운','훌륭한 성장'];\nconst ymd=d=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;\nconst parse=s=>{const[y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)};\nconst monday=d=>{const x=new Date(d.getFullYear(),d.getMonth(),d.getDate());x.setDate(x.getDate()-(x.getDay()+6)%7);return x};\nconst md=d=>`${d.getMonth()+1}.${d.getDate()}`;\n\nconst LS={get:k=>{try{return localStorage.getItem(k)}catch(e){return null}},set:(k,v)=>{try{v==null?localStorage.removeItem(k):localStorage.setItem(k,v)}catch(e){}}};\nlet CODE=(()=>{const v=LS.get('fbCode');if(!v)return '';try{const o=JSON.parse(v);return o&&typeof o==='object'?o:v}catch(e){return v}})(),ME=null;\nlet S={wk:ymd(monday(new Date())),sel:null,view:'all',teacher:''};\nlet students=[],fb={},teacherList=[],loaded=false,editingSid=null,timer=null,q=Promise.resolve(),delArm=null,busy=false;\n\nconst API=String(window.FEEDBACK_API||'').trim();\nconst call=(a,p)=>{\n  if(window.google?.script?.run)return new Promise((res,rej)=>google.script.run.withSuccessHandler(res).withFailureHandler(e=>rej(e&&e.message?e:new Error(String(e)))).api(CODE,a,p||{}));\n  if(!/^https:\\/\\/script\\.google\\.com\\//.test(API))return Promise.reject(new Error('아직 구글 시트와 연결되지 않았어요. config.js에 연결 주소를 넣어 주세요.'));\n  return fetch(API,{method:'POST',headers:{'Content-Type':'text/plain;charset=utf-8'},body:JSON.stringify({code:CODE,action:a,p:p||{}})})\n    .catch(()=>{throw new Error('인터넷 연결을 확인해 주세요.')})\n    .then(r=>r.json()).then(r=>{if(r.err)throw new Error(r.err);return r.ok});\n};\nconst msg=e=>String(e?.message||e).replace(/^(Exception|Error):\\s*/,'');\nconst toast=t=>{const e=$('toast');e.textContent=t;e.classList.add('show');clearTimeout(toast.t);toast.t=setTimeout(()=>e.classList.remove('show'),2600)};\nconst st=sid=>fb[sid]?.status||'none';\nconst isOwner=()=>ME?.role==='원장';\n\nfunction scoped(){let l=students.slice().sort((a,b)=>((a.grade||'')+(a.cls||'')+a.name).localeCompare((b.grade||'')+(b.cls||'')+b.name,'ko'));return S.teacher?l.filter(s=>s.teacher===S.teacher):l}\n\nfunction renderHeader(){\n  const m=parse(S.wk),e=new Date(m);e.setDate(e.getDate()+6);\n  const thisWk=S.wk===ymd(monday(new Date()));\n  $('wkLabel').textContent=`${m.getFullYear()}년 ${md(m)}(월) ~ ${md(e)}(일)${thisWk?' · 이번 주':''}`;\n  const l=scoped(),n=l.length||1,c={};ORDER.forEach(k=>c[k]=0);l.forEach(s=>c[st(s.id)]++);\n  $('bar').innerHTML=ORDER.map(k=>c[k]?`<i style=\"width:${c[k]/n*100}%;background:${COL[k]}\" title=\"${ST[k]} ${c[k]}명\"><\/i>`:'').join('');\n  $('legend').innerHTML=ORDER.map(k=>`<span style=\"--c:${COL[k]}\">${ST[k]} ${c[k]}<\/span>`).join('')+`<span style=\"--c:transparent\">전체 ${l.length}명<\/span>`;\n  document.querySelectorAll('#filters button[data-v]').forEach(b=>b.setAttribute('aria-pressed',b.dataset.v===S.view));\n  const t=$('teacher'),opts='<option value=\"\">담임 전체<\/option>'+teacherList.map(x=>`<option${x===S.teacher?' selected':''}>${esc(x)}<\/option>`).join('');\n  if(t.innerHTML!==opts)t.innerHTML=opts;\n}\n\nfunction renderList(){\n  if(S.view==='mgr')return;\n  let l=scoped();\n  const f={todo:['none','draft','revise'],review:['review'],send:['ok']}[S.view];\n  if(f)l=l.filter(s=>f.includes(st(s.id)));\n  const box=$('list');if(!box)return;\n  if(!loaded){box.innerHTML='<p class=\"empty\">불러오는 중…<\/p>';return}\n  if(!students.length){box.innerHTML=isOwner()?'<p class=\"empty\">아직 학생이 없어요.<br><button class=\"pri\" id=\"goMgr\" style=\"margin-top:12px\">학생 등록하기<\/button><\/p>':'<p class=\"empty\">담당 학생이 없어요.<br>원장님께 학생 명단의 담임 이름을 확인해 달라고 해 주세요.<\/p>';return}\n  if(!l.length){box.innerHTML=`<p class=\"empty\">${S.view==='review'?'검토할 피드백이 없어요.':S.view==='send'?'발송 대기 중인 피드백이 없어요.':'모두 끝났어요.'}<\/p>`;return}\n  box.innerHTML=l.map(s=>{const k=st(s.id);return `<button class=\"item\" data-sid=\"${esc(s.id)}\" aria-current=\"${s.id===S.sel}\"><span><b>${esc(s.name)}<\/b><small>${esc([s.grade,s.teacher&&s.teacher+' 담임',s.book].filter(Boolean).join(' · '))}<\/small><\/span><span class=\"chip\" style=\"--c:${COL[k]}\">${ST[k]}<\/span><\/button>`}).join('');\n}\n\nconst student=()=>students.find(s=>s.id===S.sel);\n\nfunction renderEditor(){\n  const ed=$('ed'),s=student();if(!ed)return;\n  document.body.classList.toggle('has-sel',!!s&&S.view!=='mgr');\n  if(!s){editingSid=null;ed.innerHTML='<p class=\"empty\">왼쪽에서 학생을 고르면 이번 주 피드백을 쓰고 검토할 수 있어요.<\/p>';return}\n  editingSid=s.id;\n  const d=fb[s.id]||{};\n  ed.innerHTML=`\n  <button class=\"back\" id=\"back\">← 목록<\/button>\n  <h2>${esc(s.name)} <span class=\"muted\">${esc([s.grade,s.book].filter(Boolean).join(' · '))}<\/span><\/h2>\n  <div class=\"steps\" id=\"steps\"><\/div>\n  <div id=\"prevBox\"><\/div>\n  <h3>1. 수업 기록 <span class=\"muted\">선생님<\/span><\/h3>\n  <div class=\"grid2\">${REC.map(([k,t,p])=>`<div${k==='issue'||k==='good'?' style=\"grid-column:1/-1\"':''}><label for=\"f_${k}\">${t}<\/label><textarea id=\"f_${k}\" data-f=\"${k}\" rows=\"${k==='hw'||k==='progress'?2:3}\" placeholder=\"${esc(p)}\"><\/textarea><\/div>`).join('')}<\/div>\n  <h3>2. 학부모 카톡 문구<\/h3>\n  <div id=\"noteBox\"><\/div>\n  <label for=\"f_draft\">보낼 문구 <small id=\"len\"><\/small><\/label>\n  <textarea id=\"f_draft\" data-f=\"draft\" rows=\"9\" placeholder=\"수업 기록을 채운 뒤 ‘초안 만들기’를 누르거나 직접 써 주세요.\"><\/textarea>\n  <div class=\"row\"><button id=\"gen\" class=\"gold\"${ME.ai?'':' hidden'}>초안 만들기<\/button><button id=\"askReview\" class=\"pri\">원장 검토 요청<\/button><span class=\"muted\" id=\"genNote\"><\/span><\/div>\n  <ul class=\"checks\" id=\"checks\"><\/ul>\n  <h3>3. 원장 검토<\/h3>\n  ${isOwner()?`<label for=\"f_comment\">수정 요청 메모 <small>선생님께 남길 말<\/small><\/label>\n  <textarea id=\"f_comment\" data-f=\"comment\" rows=\"2\" placeholder=\"예: 둘째 문단은 수업 장면 하나만 남겨 주세요.\"><\/textarea>\n  <div class=\"row\"><button id=\"revise\" class=\"warn\">수정 요청<\/button><button id=\"approve\" class=\"pri\">승인<\/button><\/div>`\n  :`<p class=\"muted\" id=\"reviewInfo\" style=\"margin:10px 0 0\"><\/p>`}\n  <h3>4. 발송<\/h3>\n  <div class=\"row\"><button id=\"copy\" class=\"gold\">문구 복사<\/button><button id=\"sent\">발송 완료로 표시<\/button><button id=\"undo\">이전 단계로<\/button><span class=\"muted\" id=\"sentInfo\"><\/span><\/div>\n  <p class=\"muted\" id=\"saveInfo\" style=\"margin:14px 0 0\"><\/p>`;\n  for(const k of [...TF,'comment'])if($('f_'+k))$('f_'+k).value=d[k]||'';\n  patchEditor();loadPrev(s.id);\n}\n\nfunction patchEditor(){\n  const s=student();if(!s||editingSid!==s.id||!$('steps'))return;\n  const d=fb[s.id]||{},k=st(s.id);\n  for(const f of [...TF,'comment']){const e=$('f_'+f);if(e&&document.activeElement!==e&&!timer&&(d[f]||'')!==e.value)e.value=d[f]||''}\n  const flow=['draft','review','ok','sent'],idx=k==='revise'?0:flow.indexOf(k);\n  $('steps').innerHTML=['기록·초안','원장 검토','승인','발송 완료'].map((t,i)=>`<span class=\"${i===idx?'on':i<idx?'done':''}\">${i<idx?'✓ ':''}${t}<\/span>`).join('')+(k==='revise'?'<span class=\"on\" style=\"background:var(--red)\">수정 요청됨<\/span>':'');\n  $('noteBox').innerHTML=k==='revise'&&d.comment?`<div class=\"note\"><b>원장 수정 요청<\/b>\\n${esc(d.comment)}<\/div>`:'';\n  const has=!!$('f_draft').value.trim(),own=isOwner();\n  $('askReview').disabled=!has||['review','ok','sent'].includes(k);\n  if(own){$('revise').disabled=!has||k==='sent';$('approve').disabled=!has||k==='ok'||k==='sent'}\n  else $('reviewInfo').textContent={review:'원장님이 검토 중이에요.',revise:'수정 요청이 왔어요. 위 메모를 보고 고친 뒤 다시 검토를 요청해 주세요.',ok:'승인됐어요. 아래에서 복사해 보내 주세요.',sent:'발송까지 끝났어요.'}[k]||'문구를 다 쓰면 「원장 검토 요청」을 눌러 주세요.';\n  $('copy').disabled=!has;\n  $('sent').disabled=k!=='ok';\n  $('undo').disabled=k==='none'||k==='draft'||(!own&&(k==='ok'||k==='sent'));\n  $('sentInfo').textContent=k==='sent'&&d.sentAt?`${new Date(d.sentAt).toLocaleString('ko-KR',{month:'numeric',day:'numeric',hour:'numeric',minute:'2-digit'})} 발송`:k==='ok'?'승인됨 · 복사해서 보낸 뒤 표시해 주세요':'';\n  $('saveInfo').textContent=d.updatedAt?`마지막 저장 ${new Date(d.updatedAt).toLocaleString('ko-KR',{month:'numeric',day:'numeric',hour:'numeric',minute:'2-digit'})}${d.updatedBy?' · '+d.updatedBy:''}`:'';\n  checks();\n}\n\nfunction checks(){\n  const e=$('f_draft');if(!e)return;const t=e.value,s=student(),out=[];\n  $('len').textContent=t?`${t.length}자`:'';\n  if(!t.trim()){$('checks').innerHTML='';return}\n  const cl=CLICHE.filter(w=>t.includes(w));\n  out.push(cl.length?['bad',`어디서나 쓰는 말: ${cl.join(', ')} → 본 장면으로 바꿔 주세요`]:['good','상투적인 표현 없음']);\n  const rec=REC.map(r=>$('f_'+r[0]).value).join(' ');\n  const nums=[...new Set((t.match(/\\d+(\\.\\d+)?\\s*(점|개|문제|%|등|번)/g)||[]).filter(n=>!rec.includes(n.replace(/\\s/g,''))&&!rec.includes(n)))];\n  out.push(nums.length?['bad',`수업 기록에 없는 숫자: ${nums.join(', ')} → 사실인지 확인`]:['good','점수·개수는 기록과 일치']);\n  const others=students.filter(x=>x.id!==s.id&&x.name.length>1&&t.includes(x.name)).map(x=>x.name);\n  if(others.length)out.push(['bad',`다른 학생 이름이 들어 있어요: ${others.join(', ')}`]);\n  if(t.length>600)out.push(['bad','카톡으로 읽기엔 길어요 (600자 이하 권장)']);\n  else if(t.length<100)out.push(['bad','조금 짧아요. 관찰 한 가지와 다음 수업 내용을 넣어 주세요']);\n  else out.push(['good','길이 적당']);\n  $('checks').innerHTML=out.map(([c,x])=>`<li class=\"${c}\">${c==='good'?'✓':'!'} ${esc(x)}<\/li>`).join('');\n}\n\nasync function loadPrev(sid){\n  try{\n    const p=await call('prev',{sid,week:S.wk});\n    const box=$('prevBox');if(editingSid!==sid||!box)return;\n    box.innerHTML=p?`<div class=\"prev\"><b>지난 기록 (${esc(md(parse(p.week)))} 주)<\/b>${p.next?`\\n다음 수업에서 챙길 것: ${esc(p.next)}`:''}${p.issue?`\\n남은 어려움: ${esc(p.issue)}`:''}${!p.next&&!p.issue?'\\n기록 없음':''}<\/div>`:'';\n  }catch(e){}\n}\n\nfunction save(sid,patch){\n  const wk=S.wk;\n  const base=fb[sid]||{status:'none'};\n  fb[sid]={...base,...patch};\n  q=q.then(()=>call('save',{week:wk,sid,patch})).then(r=>{if(S.wk===wk&&r){fb[sid]=r;renderHeader();renderList();patchEditor()}})\n    .catch(e=>{toast('저장 실패: '+msg(e));refresh()});\n  renderHeader();renderList();\n  return q;\n}\nfunction fields(){const p={};for(const f of TF)p[f]=$('f_'+f).value;if(isOwner()&&$('f_comment'))p.comment=$('f_comment').value;return p}\nfunction collect(){const sid=editingSid;if(!sid||!$('f_draft'))return;timer=null;save(sid,fields());patchEditor()}\nfunction flush(){if(timer){clearTimeout(timer);collect()}}\n\nasync function generate(){\n  const s=student();if(!s)return;\n  if(!['good','issue','next'].some(f=>$('f_'+f).value.trim())){toast('잘한 점·어려움·다음 수업 중 하나는 적어 주세요');return}\n  const g=$('gen'),sid=s.id,d=fb[sid]||{};\n  g.disabled=true;$('genNote').textContent='쓰는 중… (20초쯤 걸려요)';\n  try{\n    const f={};REC.forEach(r=>f[r[0]]=$('f_'+r[0]).value);\n    const text=await call('draft',{sid,fields:f,comment:st(sid)==='revise'?(d.comment||''):'',current:$('f_draft').value});\n    if(editingSid===sid){$('f_draft').value=text;collect();$('genNote').textContent='초안이에요. 사실과 말투를 확인해 주세요.'}\n  }catch(e){if(editingSid===sid)$('genNote').textContent=msg(e)}\n  finally{if($('gen'))$('gen').disabled=false}\n}\n\nfunction setStatus(k){const s=student();if(!s)return;if(timer){clearTimeout(timer);timer=null}save(s.id,{...fields(),status:k});patchEditor()}\n\nconst GRADES=['초1','초2','초3','초4','초5','초6','중1','중2','중3','고1','고2','고3'];\nfunction renderMgr(){\n  document.body.classList.remove('has-sel');\n  const l=scoped(),keep={};\n  for(const k of ['bulk','nName','nGrade','nTeacher','nBook'])if($(k))keep[k]=$(k).value;\n  const lastG=keep.nGrade||LS.get('fbGrade')||'초5',lastT=keep.nTeacher||LS.get('fbTeacher')||'';\n  $('main').innerHTML=`<section class=\"mgr\">\n  <h2 style=\"margin:0 0 4px\">학생 관리<\/h2>\n  <div class=\"card\">\n    <h3>학생 한 명 추가<\/h3>\n    <form id=\"oneForm\" class=\"one\">\n      <input id=\"nName\" placeholder=\"이름\" aria-label=\"이름\" autocomplete=\"off\">\n      <select id=\"nGrade\" aria-label=\"학년\">${GRADES.map(g=>`<option${g===lastG?' selected':''}>${g}<\/option>`).join('')}<\/select>\n      <select id=\"nTeacher\" aria-label=\"담임\">${teacherList.map(t=>`<option${t===lastT?' selected':''}>${esc(t)}<\/option>`).join('')||'<option value=\"\">선생님 시트에 이름을 먼저 적어 주세요<\/option>'}<\/select>\n      <input id=\"nBook\" placeholder=\"지정교재 (예: 딱풀리는수학 5-2)\" aria-label=\"지정교재\" autocomplete=\"off\">\n      <button class=\"pri\" type=\"submit\" id=\"addOne\">추가<\/button>\n    <\/form>\n  <\/div>\n  <div class=\"card\">\n    <h3>여러 명 한 번에 붙여넣기<\/h3>\n    <textarea id=\"bulk\" rows=\"5\" aria-label=\"여러 명 붙여넣기\" placeholder=\"한 줄에 한 명: 이름,학년,담임,지정교재&#10;예) 김서아,초5,김미선,딱풀리는수학 5-2\"><\/textarea>\n    <div class=\"row\"><button class=\"pri\" id=\"addBulk\">한 번에 추가<\/button><\/div>\n  <\/div>\n  <p class=\"muted\">담임 이름은 「선생님」 시트의 이름과 똑같아야 그 선생님 화면에 보여요.<\/p>\n  ${students.length?`<table class=\"stack\"><thead><tr><th>이름<\/th><th>학년<\/th><th>담임<\/th><th>지정교재<\/th><th><\/th><\/tr><\/thead><tbody>\n  ${l.map(s=>`<tr><td data-l=\"이름\">${esc(s.name)}<\/td><td data-l=\"학년\">${esc(s.grade)}<\/td><td data-l=\"담임\">${esc(s.teacher)}${s.teacher&&!teacherList.includes(s.teacher)?' <span style=\"color:var(--red)\">(선생님 시트에 없음)<\/span>':''}<\/td><td data-l=\"지정교재\">${esc(s.book)}<\/td><td data-l=\"\"><button class=\"del\" data-sid=\"${esc(s.id)}\">삭제<\/button><\/td><\/tr>`).join('')}\n  <\/tbody><\/table>`:'<p class=\"empty\">등록된 학생이 없어요.<\/p>'}\n  <div class=\"row\"><button id=\"backMain\">피드백으로 돌아가기<\/button><\/div>\n  <p class=\"muted\">학생 정보를 고치려면 구글 시트의 「학생」 시트에서 바로 고쳐도 됩니다. 고친 뒤 새로고침을 눌러 주세요.<\/p>\n  <\/section>`;\n  for(const k in keep)if($(k)&&k!=='nGrade'&&k!=='nTeacher')$(k).value=keep[k];\n}\n\nfunction addRows(rows,btn,done){\n  if(!rows.length)return;btn.disabled=true;\n  call('addStudents',{rows}).then(n=>{done();toast(`${n}명 추가했어요`);refresh()}).catch(e=>toast(msg(e))).finally(()=>btn.disabled=false);\n}\n\nconst shell=()=>{$('main').innerHTML='<div class=\"list\" id=\"list\"><\/div><section class=\"ed\" id=\"ed\"><\/section>';editingSid=null};\n\nfunction renderAll(){\n  renderHeader();\n  if(S.view==='mgr'){renderMgr();return}\n  if(!$('list'))shell();\n  renderList();\n  if(editingSid!==S.sel||!$('f_draft'))renderEditor();else patchEditor();\n}\n\nasync function refresh(){\n  if(busy)return;busy=true;\n  try{\n    const r=await call('load',{week:S.wk});\n    students=r.students||[];teacherList=r.teachers||[];\n    const n=r.fb||{};\n    if(timer&&editingSid&&fb[editingSid])n[editingSid]={...n[editingSid],...fb[editingSid]};\n    fb=n;loaded=true;\n    if(S.sel&&!students.some(s=>s.id===S.sel))S.sel=null;\n    renderAll();\n  }catch(e){toast('불러오기 실패: '+msg(e));if(/접속코드/.test(msg(e)))logout()}\n  finally{busy=false}\n}\n\nfunction enter(){\n  $('wkBox').hidden=false;$('topMore').hidden=false;\n  $('teacher').hidden=!isOwner();$('mgrBtn').hidden=!isOwner();\n  $('who').innerHTML=`${esc(ME.name)} ${isOwner()?'원장님':'선생님'}으로 들어왔어요 <button id=\"logout\">나가기<\/button>`;\n  shell();loaded=false;renderAll();refresh();\n}\nfunction logout(){CODE='';ME=null;LS.set('fbCode',null);location.reload()}\n\nasync function login(cred){\n  CODE=cred;\n  $('loginMsg').textContent='확인 중…';$('loginBtn').disabled=true;\n  try{ME=await call('me');LS.set('fbCode',JSON.stringify(CODE));enter()}\n  catch(e){$('loginMsg').textContent=msg(e);LS.set('fbCode',null);CODE='';if(!$('whoSel').value)loadNames()}\n  finally{if($('loginBtn'))$('loginBtn').disabled=false}\n}\nasync function loadNames(){\n  const sel=$('whoSel');\n  try{\n    const list=await call('names');\n    sel.innerHTML='<option value=\"\">이름을 골라 주세요<\/option>'+list.map(n=>`<option>${esc(n)}<\/option>`).join('');\n    const last=LS.get('fbName');if(last&&list.includes(last))sel.value=last;\n  }catch(e){sel.innerHTML='<option value=\"\">목록을 못 불러왔어요<\/option>';$('loginMsg').textContent=msg(e)}\n}\n\n$('login').addEventListener('submit',e=>{e.preventDefault();\n  const name=$('whoSel').value,code=$('code').value.trim();\n  if(!name){$('loginMsg').textContent='선생님 이름을 골라 주세요.';$('whoSel').focus();return}\n  if(!code){$('loginMsg').textContent='접속코드를 넣어 주세요.';$('code').focus();return}\n  LS.set('fbName',name);login({name,code:code.toUpperCase()})});\n\ndocument.addEventListener('click',e=>{\n  const b=e.target.closest('button');if(!b||!ME)return;\n  if(b.closest('#filters')&&b.dataset.v){flush();const was=S.view;S.view=b.dataset.v;if(was==='mgr'&&S.view!=='mgr')shell();renderAll();return}\n  if(b.classList.contains('item')){flush();S.sel=b.dataset.sid;renderList();renderEditor();window.scrollTo({top:0});return}\n  if(b.classList.contains('del')){\n    if(delArm!==b.dataset.sid){delArm=b.dataset.sid;b.textContent='한 번 더 누르면 삭제';b.classList.add('warn');return}\n    delArm=null;call('deleteStudent',{sid:b.dataset.sid}).then(()=>{toast('삭제했어요');refresh()}).catch(e=>toast(msg(e)));return}\n  switch(b.id){\n    case 'prevWk':case 'nextWk':{flush();const d=parse(S.wk);d.setDate(d.getDate()+(b.id==='prevWk'?-7:7));S.wk=ymd(d);fb={};editingSid=null;loaded=false;renderAll();refresh();break}\n    case 'refresh':flush();refresh();break;\n    case 'logout':logout();break;\n    case 'back':flush();S.sel=null;renderList();renderEditor();break;\n    case 'goMgr':S.view='mgr';renderAll();break;\n    case 'backMain':S.view='all';shell();renderAll();break;\n    case 'gen':generate();break;\n    case 'askReview':setStatus('review');toast('검토를 요청했어요');break;\n    case 'revise':if(!$('f_comment').value.trim()){toast('수정 요청 메모를 먼저 적어 주세요');$('f_comment').focus();break}setStatus('revise');toast('수정을 요청했어요');break;\n    case 'approve':setStatus('ok');toast('승인했어요');break;\n    case 'sent':setStatus('sent');toast('발송 완료로 표시했어요');break;\n    case 'undo':{const k=st(editingSid);setStatus({review:'draft',revise:'draft',ok:'review',sent:'ok'}[k]||'draft');break}\n    case 'copy':{const t=$('f_draft').value;(navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(()=>toast('복사했어요. 카톡에 붙여 넣으세요')).catch(()=>{$('f_draft').select();try{document.execCommand('copy');toast('복사했어요')}catch(x){toast('선택된 문구를 직접 복사해 주세요')}});break}\n    case 'addBulk':{\n      const rows=$('bulk').value.split('\\n').map(l=>l.split(/[,\\t]/).map(x=>x.trim())).filter(a=>a[0]);\n      addRows(rows,b,()=>{$('bulk').value=''});break}\n  }\n});\ndocument.addEventListener('submit',e=>{\n  if(e.target.id!=='oneForm')return;e.preventDefault();\n  const name=$('nName').value.trim();if(!name){toast('이름을 적어 주세요');$('nName').focus();return}\n  LS.set('fbGrade',$('nGrade').value);LS.set('fbTeacher',$('nTeacher').value);\n  addRows([[name,$('nGrade').value,$('nTeacher').value,$('nBook').value.trim()]],$('addOne'),()=>{$('nName').value='';$('nBook').value='';$('nName').focus()});\n});\ndocument.addEventListener('input',e=>{\n  if(!e.target.dataset?.f)return;\n  clearTimeout(timer);timer=setTimeout(collect,900);\n  if(e.target.id==='f_draft'||REC.some(r=>'f_'+r[0]===e.target.id))checks();\n  if(e.target.id==='f_draft')$('askReview').disabled=!e.target.value.trim();\n});\ndocument.addEventListener('focusout',e=>{if(e.target.dataset?.f)flush()});\n$('teacher').addEventListener('change',e=>{S.teacher=e.target.value;renderAll()});\naddEventListener('beforeunload',e=>{if(timer){collect();e.preventDefault();e.returnValue=''}});\nsetInterval(()=>{if(ME&&!timer&&document.visibilityState==='visible')refresh()},60000);\n\nif(CODE)login(CODE);else loadNames();\n}\n<\/script>\n<\/body>\n<\/html>\n";
