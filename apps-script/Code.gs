/**
 * 은계더(THE)최강학원 · 주간 피드백 리뷰 (구글 시트 + Apps Script 웹앱)
 *
 * 시트 3개를 씁니다.
 *  - 선생님: 이름 | 역할(원장/선생님) | 접속코드
 *  - 학생:   id | 이름 | 학년 | 반 | 담임
 *  - 피드백: 학생·주차별 기록 한 줄
 *
 * 화면(index.html)은 GitHub Pages에 있고, 이 스크립트는 시트를 읽고 쓰는 연결 주소 역할만 합니다.
 * 선생님은 GitHub Pages 주소로 들어와 본인 접속코드를 넣고 사용합니다.
 * 선생님은 본인이 담임인 학생만 보고, 원장은 전체를 보고 승인·수정 요청을 합니다.
 */

const SH = { T: '선생님', S: '학생', F: '피드백' };
const HEAD = {
  '선생님': ['이름', '역할', '접속코드'],
  '학생': ['id', '이름', '학년', '반', '담임'],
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
  v.slice(1).forEach(function (r) { used[String(r[2])] = 1; });
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    if (v[i][0] && !v[i][2]) {
      let c;
      do { c = newCode_(); } while (used[c]);
      used[c] = 1;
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
  return ContentService.createTextOutput('은계더(THE)최강학원 피드백 리뷰 연결 주소입니다. 이 주소를 GitHub의 config.js에 넣어 주세요.');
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
  const a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += a.charAt(Math.floor(Math.random() * a.length));
  return s;
}
function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : String(v);
}

function auth_(code) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 30) throw new Error('접속 시도가 너무 많아요. 10분 뒤에 다시 해 주세요.');
  const c = String(code || '').trim().toUpperCase();
  if (c.length >= 6) {
    const v = sheet_(SH.T).getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][2]).trim().toUpperCase() === c && v[i][0]) {
        return { name: String(v[i][0]).trim(), role: String(v[i][1]).trim() === OWNER ? OWNER : '선생님' };
      }
    }
  }
  cache.put('fails', String(fails + 1), 600);
  throw new Error('접속코드가 맞지 않아요.');
}
function owner_(me) { if (me.role !== OWNER) throw new Error('원장만 할 수 있어요.'); }

function students_() {
  const v = sheet_(SH.S).getDataRange().getValues();
  return v.slice(1).filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { id: str_(r[0]), name: str_(r[1]), grade: str_(r[2]), cls: str_(r[3]), teacher: str_(r[4]).trim() };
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

function addStudents_(rows) {
  const sh = sheet_(SH.S);
  const out = rows.filter(function (r) { return r && String(r[0] || '').trim(); }).slice(0, 300).map(function (r) {
    return ['s' + Utilities.getUuid().slice(0, 8), String(r[0]).trim(), String(r[1] || '').trim(), String(r[2] || '').trim(), String(r[3] || '').trim()];
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, 5).setNumberFormat('@').setValues(out);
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
