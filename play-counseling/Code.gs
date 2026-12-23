/**
 * 숨결샘 놀이·부모상담 — Google Sheets + Apps Script 백엔드 (Code.gs)
 * ---------------------------------------------------------------------
 * 대상 시트: 숨결샘_놀이부모상담_DB
 *   - 탭 「신청내역」       : 부모님 사전 질문지·상담사 상태·피드백
 *   - 탭 「무료체크통계」    : 익명 무료 체크 결과 통계
 *
 * 웹 앱 배포 설정: 실행 주체 [나] · 액세스 권한 [모든 사용자]
 *   → 배포 후 나온 https://script.google.com/macros/s/.../exec 주소를
 *     PWA 상담사 설정의 "Apps Script 웹앱 URL"에 붙여넣으면 연결돼요.
 *
 * 보안 원칙
 *   - 상담사 비밀번호 원문은 어디에도 저장하지 않는다.
 *     랜덤 솔트(16바이트) + SHA-256 해시만 Script Properties에 저장한다.
 *   - 로그인 성공 시 12시간 만료 랜덤 세션 토큰을 CacheService에 저장하고,
 *     상담사 전용 요청(counselor_*)마다 토큰을 검증한다.
 *   - 부모님 조회(check_status)는 6자리 조회코드가 일치하는 1건의
 *     아이호칭·상태·피드백·점수만 돌려준다.
 *   - CORS preflight 없이 통신하도록 text/plain JSON 본문을 받는다.
 */

var SPREADSHEET_ID = '1s9cJMno-lA0WX-7tKw6fazHbNnCn21dYKNQF0j5cn5A';
var APP_SHEET = '신청내역';
var CHECK_SHEET = '무료체크통계';
var APP_HEADERS = ['접수ID', '조회코드', '접수일시', '아이호칭', '나이', '성별', '주_고민', '부모메모', '놀이태그', '놀이메모', '영상파일명', '온정점수', '일관성점수', '과보호점수', '스트레스점수', '무료체크유형', '상태', '상담사피드백', '업데이트일시'];
var CHECK_HEADERS = ['일시', '결과유형', '점수요약'];

var TZ = 'Asia/Seoul';
var STATUSES = ['received', 'analyzing', 'done'];
/* 무료 체크 결과 — parent-check.html과 통일된 '아이 놀이·행동 신호 × 나의 양육 반응' 기록 */
var CHECK_CHILD_LABEL = { volcano: '감정이 크게 터지는 아이', cautious: '조심스레 살피는 아이', tester: '경계를 시험하는 아이' };
var CHECK_PARENT_LABEL = { calmer: '먼저 진정하는 반응', partner: '함께 풀어보는 반응', guide: '기준을 세워 안내하는 반응', tired: '지침이 먼저 오는 반응 · 소진 신호' };
var CHECK_CHILD_SHORT = { volcano: '감정 폭발', cautious: '조심 살핌', tester: '경계 시험' };
var CHECK_PARENT_SHORT = { calmer: '먼저 진정', partner: '함께 풀기', guide: '기준 안내', tired: '지침·소진' };

var SESSION_ABS_TTL_SEC = 12 * 3600;   // 세션 절대 만료: 12시간
var SESSION_CACHE_MAX_SEC = 21600;     // CacheService 최대 보관 6시간 (사용할 때마다 남은 시간으로 갱신)
var LOGIN_MAX_FAIL = 8;                // 10분 안에 8회 실패하면 잠시 잠금
var LOGIN_FAIL_TTL_SEC = 600;

var PROP_SALT = 'COUNSELOR_PW_SALT';
var PROP_HASH = 'COUNSELOR_PW_HASH';
var PROP_EPOCH = 'COUNSELOR_PW_EPOCH';
var PROP_PW_UPDATED = 'COUNSELOR_PW_UPDATED';

/* =====================================================================
 *  진입점
 * ===================================================================== */

/** GET = 헬스체크 (브라우저에서 주소만 열어도 연결 여부를 확인할 수 있음) */
function doGet(e) {
  return jsonOut_(apiPing_());
}

/** POST = JSON 액션 라우터 (Content-Type: text/plain;charset=utf-8) */
function doPost(e) {
  var req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return jsonOut_({ ok: false, code: 'BAD_JSON', message: '요청 형식이 올바르지 않아요.' });
  }
  if (!req || typeof req !== 'object') {
    return jsonOut_({ ok: false, code: 'BAD_JSON', message: '요청 형식이 올바르지 않아요.' });
  }
  var action = String(req.action || '');
  try {
    switch (action) {
      case 'ping': return jsonOut_(apiPing_());
      case 'submit_check': return jsonOut_(apiSubmitCheck_(req));
      case 'submit_application': return jsonOut_(apiSubmitApplication_(req));
      case 'check_status': return jsonOut_(apiCheckStatus_(req));
      case 'setup_password': return jsonOut_(apiSetupPassword_(req));
      case 'counselor_login': return jsonOut_(apiCounselorLogin_(req));
      case 'counselor_logout': return jsonOut_(apiCounselorLogout_(req));
      case 'counselor_session': return jsonOut_(apiCounselorSession_(req));
      case 'counselor_list': return jsonOut_(apiCounselorList_(req));
      case 'counselor_update': return jsonOut_(apiCounselorUpdate_(req));
      case 'counselor_change_password': return jsonOut_(apiCounselorChangePassword_(req));
      default: return jsonOut_({ ok: false, code: 'UNKNOWN_ACTION', message: '알 수 없는 요청이에요.' });
    }
  } catch (err) {
    return jsonOut_({ ok: false, code: 'SERVER_ERROR', message: '처리 중 오류가 났어요. 잠시 뒤 다시 시도해 주세요.' });
  }
}

/* =====================================================================
 *  공통 도우미
 * ===================================================================== */

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function nowKst_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function ss_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/** 탭을 찾고, 없으면 만들고 헤더를 채운다 (자가 복구용) */
function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** 헤더 이름 → 0-based 열 번호 */
function headerIndex_(sh, headers) {
  var row = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length)).getValues()[0];
  var idx = {};
  headers.forEach(function (h, i) {
    idx[h] = i;
    for (var c = 0; c < row.length; c++) {
      if (String(row[c]).trim() === h) { idx[h] = c; break; }
    }
  });
  return idx;
}

/** Utilities.getUuid()(128비트 랜덤)를 이어 붙여 원하는 길이의 hex 문자열 생성 */
function randomHex_(bytes) {
  var out = '';
  while (out.length < bytes * 2) out += Utilities.getUuid().replace(/-/g, '');
  return out.substring(0, bytes * 2);
}

function sha256Hex_(text) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < raw.length; i++) {
    var b = raw[i] < 0 ? raw[i] + 256 : raw[i];
    hex += ('0' + b.toString(16)).slice(-2);
  }
  return hex;
}

function passwordHash_(password, salt) {
  return sha256Hex_(salt + ':' + password);
}

function safeEqual_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= (a.charCodeAt(i) ^ b.charCodeAt(i));
  return diff === 0;
}

function validatePassword_(pw) {
  if (typeof pw !== 'string' || pw.length === 0) return '비밀번호를 입력해 주세요.';
  if (pw.length < 4) return '비밀번호는 4자 이상이어야 해요.';
  if (pw.length > 64) return '비밀번호는 64자 이하로 정해 주세요.';
  if (pw.trim().length === 0) return '공백만으로는 정할 수 없어요.';
  return '';
}

function str_(v, max) {
  var s = (v == null) ? '' : String(v);
  s = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  if (max && s.length > max) s = s.substring(0, max);
  return s;
}

/** 날짜 칸 값 → 'yyyy-MM-dd HH:mm:ss' (시트가 날짜로 바꿔 저장한 Date도 KST 문자열로 되돌린다) */
function tsStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  return str_(v, 40);
}

function listStr_(v, max) {
  if (Array.isArray(v)) {
    return v.map(function (x) { return str_(x, 60); }).filter(Boolean).join(', ').substring(0, max || 300);
  }
  return str_(v, max || 300);
}

function scoreNum_(v) {
  var n = Number(v);
  if (!isFinite(n)) return 0;
  n = Math.round(n);
  if (n < 0) n = 0;
  if (n > 10) n = 10;
  return n;
}

/* ---------- 상담사 비밀번호 저장소 (Script Properties) ---------- */

function props_() { return PropertiesService.getScriptProperties(); }

function hasPassword_() {
  var p = props_();
  return !!(p.getProperty(PROP_HASH) && p.getProperty(PROP_SALT));
}

function currentEpoch_() {
  var v = props_().getProperty(PROP_EPOCH);
  return v ? Number(v) : 1;
}

function setPassword_(password) {
  var salt = randomHex_(16);              // 16바이트 랜덤 솔트
  var hash = passwordHash_(password, salt);
  var p = props_();
  p.setProperties({
    'COUNSELOR_PW_SALT': salt,
    'COUNSELOR_PW_HASH': hash,
    'COUNSELOR_PW_EPOCH': String(currentEpoch_() + 1),
    'COUNSELOR_PW_UPDATED': nowKst_()
  });
}

function verifyPassword_(password) {
  var p = props_();
  var salt = p.getProperty(PROP_SALT);
  var hash = p.getProperty(PROP_HASH);
  if (!salt || !hash) return false;
  return safeEqual_(passwordHash_(String(password), salt), hash);
}

/* ---------- 세션 토큰 (CacheService) ---------- */

function cache_() { return CacheService.getScriptCache(); }

function createSession_() {
  var token = randomHex_(32);             // 64자 hex 랜덤 토큰
  var now = Date.now();
  var exp = now + SESSION_ABS_TTL_SEC * 1000;
  var payload = JSON.stringify({ exp: exp, epoch: currentEpoch_(), iat: now });
  cache_().put('sess_' + token, payload, SESSION_CACHE_MAX_SEC);
  return { token: token, expiresAt: new Date(exp).toISOString() };
}

/** 유효하면 { exp, remainingSec } 반환, 아니면 null. 사용할 때마다 남은 시간으로 캐시 수명을 연장한다. */
function verifySession_(token) {
  if (typeof token !== 'string' || token.length < 32) return null;
  var raw = cache_().get('sess_' + token);
  if (!raw) return null;
  var p;
  try { p = JSON.parse(raw); } catch (err) { return null; }
  var now = Date.now();
  if (!p || !p.exp || p.exp <= now) { cache_().remove('sess_' + token); return null; }
  if (p.epoch !== currentEpoch_()) { cache_().remove('sess_' + token); return null; }
  var remainSec = Math.floor((p.exp - now) / 1000);
  var ttl = Math.min(remainSec, SESSION_CACHE_MAX_SEC);
  if (ttl > 0) cache_().put('sess_' + token, raw, ttl);
  return { exp: p.exp, remainingSec: remainSec };
}

function unauthorized_() {
  return { ok: false, code: 'UNAUTHORIZED', message: '잠금이 풀렸어요. 비밀번호를 다시 입력해 주세요.' };
}

function loginFailCount_() {
  var v = cache_().get('pw_fail');
  return v ? Number(v) : 0;
}

function bumpLoginFail_() {
  var n = loginFailCount_() + 1;
  cache_().put('pw_fail', String(n), LOGIN_FAIL_TTL_SEC);
  return n;
}

/* =====================================================================
 *  액션: ping
 * ===================================================================== */

function apiPing_() {
  return {
    ok: true,
    action: 'ping',
    service: '숨결샘 놀이·부모상담 API',
    version: '2.0',
    hasPassword: hasPassword_(),
    time: nowKst_()
  };
}

/* =====================================================================
 *  액션: submit_check (익명 무료 체크 통계)
 * ===================================================================== */

function apiSubmitCheck_(req) {
  req = req || {};
  var typeName = str_(req.resultType, 80);
  if (!typeName) {
    var cn = CHECK_CHILD_LABEL[req.child] || '';
    var pn = CHECK_PARENT_LABEL[req.parent] || '';
    typeName = [cn, pn].filter(Boolean).join(' / ');
  }
  var summary = '';
  var c = req.counts && req.counts.child;
  var p = req.counts && req.counts.parent;
  if (c && typeof c === 'object') {
    var cp = [];
    ['volcano', 'cautious', 'tester'].forEach(function (k) {
      if (c[k] != null) cp.push(CHECK_CHILD_SHORT[k] + ' ' + Math.floor(Number(c[k]) || 0));
    });
    if (cp.length) summary = '아이 ' + cp.join('·');
  }
  if (p && typeof p === 'object') {
    var pp = [];
    ['calmer', 'partner', 'guide', 'tired'].forEach(function (k) {
      if (p[k] != null) pp.push(CHECK_PARENT_SHORT[k] + ' ' + Math.floor(Number(p[k]) || 0));
    });
    if (pp.length) summary += (summary ? ' / ' : '') + '양육 ' + pp.join('·');
  }
  if (!summary) summary = str_(req.summary, 200);
  var sh = sheet_(CHECK_SHEET, CHECK_HEADERS);
  sh.appendRow([nowKst_(), typeName, summary]);
  return { ok: true, saved: true };
}

/* =====================================================================
 *  액션: submit_application (신청내역 저장 + 조회코드 발급)
 * ===================================================================== */

function newLookupCode_(usedSet) {
  for (var i = 0; i < 30; i++) {
    var n = (parseInt(randomHex_(8), 16) % 900000) + 100000;   // 100000~999999
    var code = String(n);
    if (!usedSet[code]) return code;
  }
  // 최후 수단
  return String(Math.floor(Math.random() * 900000) + 100000);
}

function newAppId_() {
  var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';             // 헷갈리는 0·O·1·I 제외
  var hex = randomHex_(8);
  var suffix = '';
  for (var i = 0; i < 4; i++) {
    var v = parseInt(hex.substr(i * 2, 2), 16) % alphabet.length;
    suffix += alphabet.charAt(v);
  }
  return 'A' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + suffix;
}

function apiSubmitApplication_(req) {
  var childName = str_(req.childName, 30) || '우리 아이';
  var age = str_(req.age, 20);
  var gender = str_(req.gender, 20);
  var concerns = listStr_(req.concerns, 300);
  var memo = str_(req.memo, 1000);
  var playTags = listStr_(req.playTags, 300);
  var playMemo = str_(req.playMemo, 1500);
  var videoName = str_(req.videoName, 200);
  var checkType = str_(req.checkType, 40);
  var sc = (req.scores && typeof req.scores === 'object') ? req.scores : req;
  var warm = scoreNum_(sc.warm), limit = scoreNum_(sc.limit), care = scoreNum_(sc.care), burn = scoreNum_(sc.burn);

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = sheet_(APP_SHEET, APP_HEADERS);
    var idx = headerIndex_(sh, APP_HEADERS);
    var last = sh.getLastRow();
    var codes = {};
    var ids = {};
    if (last > 1) {
      var rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), APP_HEADERS.length)).getValues();
      for (var r = 0; r < rows.length; r++) {
        var c = String(rows[r][idx['조회코드']] || '').trim();
        var a = String(rows[r][idx['접수ID']] || '').trim();
        if (c) codes[c] = true;
        if (a) ids[a] = true;
      }
    }
    var lookupCode = newLookupCode_(codes);
    var appId = newAppId_();
    while (ids[appId]) appId = newAppId_();
    var now = nowKst_();

    var row = [];
    row[idx['접수ID']] = appId;
    row[idx['조회코드']] = lookupCode;
    row[idx['접수일시']] = now;
    row[idx['아이호칭']] = childName;
    row[idx['나이']] = age;
    row[idx['성별']] = gender;
    row[idx['주_고민']] = concerns;
    row[idx['부모메모']] = memo;
    row[idx['놀이태그']] = playTags;
    row[idx['놀이메모']] = playMemo;
    row[idx['영상파일명']] = videoName;
    row[idx['온정점수']] = warm;
    row[idx['일관성점수']] = limit;
    row[idx['과보호점수']] = care;
    row[idx['스트레스점수']] = burn;
    row[idx['무료체크유형']] = checkType;
    row[idx['상태']] = 'received';
    row[idx['상담사피드백']] = '';
    row[idx['업데이트일시']] = now;
    for (var i = 0; i < row.length; i++) if (row[i] === undefined) row[i] = '';

    sh.appendRow(row);
    return { ok: true, saved: true, appId: appId, lookupCode: lookupCode, createdAt: now, status: 'received' };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* =====================================================================
 *  액션: check_status (부모님 조회 — 코드 일치 1건만)
 * ===================================================================== */

function apiCheckStatus_(req) {
  var code = String((req && req.lookupCode) || '').replace(/\D/g, '');
  if (code.length !== 6) {
    return { ok: false, code: 'INVALID_CODE', message: '6자리 숫자 조회코드를 입력해 주세요.' };
  }
  var missKey = 'miss_' + code;
  var misses = Number(cache_().get(missKey) || 0);
  if (misses >= 15) {
    return { ok: false, code: 'TOO_MANY', message: '시도가 많아요. 10분 뒤 다시 시도해 주세요.' };
  }

  var sh = sheet_(APP_SHEET, APP_HEADERS);
  var last = sh.getLastRow();
  if (last > 1) {
    var idx = headerIndex_(sh, APP_HEADERS);
    var rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), APP_HEADERS.length)).getValues();
    for (var r = rows.length - 1; r >= 0; r--) {              // 최신부터
      var row = rows[r];
      if (String(row[idx['조회코드']] || '').trim() === code) {
        return {
          ok: true,
          found: true,
          application: {
            lookupCode: code,
            childName: str_(row[idx['아이호칭']], 30),
            status: STATUSES.indexOf(String(row[idx['상태']])) >= 0 ? String(row[idx['상태']]) : 'received',
            feedback: str_(row[idx['상담사피드백']], 2000),
            updatedAt: tsStr_(row[idx['업데이트일시']]),
            createdAt: tsStr_(row[idx['접수일시']]),
            scores: {
              warm: scoreNum_(row[idx['온정점수']]),
              limit: scoreNum_(row[idx['일관성점수']]),
              care: scoreNum_(row[idx['과보호점수']]),
              burn: scoreNum_(row[idx['스트레스점수']])
            }
          }
        };
      }
    }
  }
  cache_().put(missKey, String(misses + 1), LOGIN_FAIL_TTL_SEC);
  return { ok: true, found: false };
}

/* =====================================================================
 *  액션: setup_password (최초 1회만 허용)
 * ===================================================================== */

function apiSetupPassword_(req) {
  if (hasPassword_()) {
    return { ok: false, code: 'ALREADY_SET', message: '이미 상담사 비밀번호가 설정되어 있어요.' };
  }
  var pw = req && req.password;
  var err = validatePassword_(pw);
  if (err) return { ok: false, code: 'WEAK_PASSWORD', message: err };
  if (req.passwordConfirm !== undefined && String(req.passwordConfirm) !== String(pw)) {
    return { ok: false, code: 'MISMATCH', message: '비밀번호 확인이 서로 달라요.' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (hasPassword_()) {
      return { ok: false, code: 'ALREADY_SET', message: '이미 상담사 비밀번호가 설정되어 있어요.' };
    }
    setPassword_(String(pw));
    var s = createSession_();
    return { ok: true, token: s.token, expiresAt: s.expiresAt };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* =====================================================================
 *  액션: counselor_login / logout / session
 * ===================================================================== */

function apiCounselorLogin_(req) {
  if (!hasPassword_()) {
    return { ok: false, code: 'NO_PASSWORD', message: '아직 상담사 비밀번호가 설정되지 않았어요.' };
  }
  if (loginFailCount_() >= LOGIN_MAX_FAIL) {
    return { ok: false, code: 'LOCKED_OUT', message: '시도가 많아 잠시 잠겼어요. 10분 뒤 다시 시도해 주세요.' };
  }
  var pw = req && req.password;
  if (typeof pw !== 'string' || !pw.length) {
    return { ok: false, code: 'EMPTY_PASSWORD', message: '비밀번호를 입력해 주세요.' };
  }
  if (!verifyPassword_(pw)) {
    var n = bumpLoginFail_();
    return {
      ok: false,
      code: 'WRONG_PASSWORD',
      message: '비밀번호가 올바르지 않아요.',
      attemptsLeft: Math.max(0, LOGIN_MAX_FAIL - n)
    };
  }
  cache_().remove('pw_fail');
  var s = createSession_();
  return { ok: true, token: s.token, expiresAt: s.expiresAt };
}

function apiCounselorLogout_(req) {
  var token = req && req.token;
  if (typeof token === 'string' && token.length >= 32) cache_().remove('sess_' + token);
  return { ok: true };
}

function apiCounselorSession_(req) {
  var v = verifySession_(req && req.token);
  if (!v) return { ok: true, valid: false, expiresAt: null };
  return { ok: true, valid: true, expiresAt: new Date(v.exp).toISOString() };
}

/* =====================================================================
 *  액션: counselor_list / counselor_update
 * ===================================================================== */

function rowToApp_(row, idx) {
  var splitList = function (s) {
    var t = str_(s, 400);
    return t ? t.split(/\s*,\s*/).filter(Boolean) : [];
  };
  return {
    appId: str_(row[idx['접수ID']], 40),
    lookupCode: str_(row[idx['조회코드']], 10),
    createdAt: tsStr_(row[idx['접수일시']]),
    childName: str_(row[idx['아이호칭']], 30),
    age: str_(row[idx['나이']], 20),
    gender: str_(row[idx['성별']], 20),
    concerns: splitList(row[idx['주_고민']]),
    memo: str_(row[idx['부모메모']], 1000),
    playTags: splitList(row[idx['놀이태그']]),
    playMemo: str_(row[idx['놀이메모']], 1500),
    videoName: str_(row[idx['영상파일명']], 200),
    scores: {
      warm: scoreNum_(row[idx['온정점수']]),
      limit: scoreNum_(row[idx['일관성점수']]),
      care: scoreNum_(row[idx['과보호점수']]),
      burn: scoreNum_(row[idx['스트레스점수']])
    },
    checkType: str_(row[idx['무료체크유형']], 40),
    status: STATUSES.indexOf(String(row[idx['상태']])) >= 0 ? String(row[idx['상태']]) : 'received',
    feedback: str_(row[idx['상담사피드백']], 2000),
    updatedAt: tsStr_(row[idx['업데이트일시']])
  };
}

function apiCounselorList_(req) {
  if (!verifySession_(req && req.token)) return unauthorized_();
  var sh = sheet_(APP_SHEET, APP_HEADERS);
  var idx = headerIndex_(sh, APP_HEADERS);
  var last = sh.getLastRow();
  var items = [];
  if (last > 1) {
    var rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), APP_HEADERS.length)).getValues();
    for (var r = rows.length - 1; r >= 0; r--) {             // 최신이 위로
      var app = rowToApp_(rows[r], idx);
      if (app.appId) items.push(app);
    }
  }
  items.sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); });
  return { ok: true, applications: items, count: items.length, serverTime: nowKst_() };
}

function apiCounselorUpdate_(req) {
  if (!verifySession_(req && req.token)) return unauthorized_();
  var appId = str_(req.appId, 40);
  if (!appId) return { ok: false, code: 'BAD_REQUEST', message: '어떤 신청인지 알 수 없어요.' };

  var hasStatus = req.status !== undefined && req.status !== null && req.status !== '';
  var hasFeedback = req.feedback !== undefined && req.feedback !== null;
  if (!hasStatus && !hasFeedback) {
    return { ok: false, code: 'BAD_REQUEST', message: '바꿀 내용이 없어요.' };
  }
  if (hasStatus && STATUSES.indexOf(String(req.status)) < 0) {
    return { ok: false, code: 'BAD_STATUS', message: '알 수 없는 상태예요.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sh = sheet_(APP_SHEET, APP_HEADERS);
    var idx = headerIndex_(sh, APP_HEADERS);
    var last = sh.getLastRow();
    if (last < 2) return { ok: false, code: 'NOT_FOUND', message: '신청을 찾지 못했어요.' };
    var rows = sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), APP_HEADERS.length)).getValues();
    var targetRow = -1;
    for (var r = 0; r < rows.length; r++) {
      if (String(rows[r][idx['접수ID']]).trim() === appId) { targetRow = r + 2; break; }
    }
    if (targetRow < 0) return { ok: false, code: 'NOT_FOUND', message: '신청을 찾지 못했어요.' };

    var now = nowKst_();
    if (hasStatus) sh.getRange(targetRow, idx['상태'] + 1).setValue(String(req.status));
    if (hasFeedback) sh.getRange(targetRow, idx['상담사피드백'] + 1).setValue(str_(req.feedback, 2000));
    sh.getRange(targetRow, idx['업데이트일시'] + 1).setValue(now);

    var fresh = sh.getRange(targetRow, 1, 1, Math.max(sh.getLastColumn(), APP_HEADERS.length)).getValues()[0];
    return { ok: true, application: rowToApp_(fresh, idx) };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* =====================================================================
 *  액션: counselor_change_password
 * ===================================================================== */

function apiCounselorChangePassword_(req) {
  var token = req && req.token;
  if (!verifySession_(token)) return unauthorized_();
  if (loginFailCount_() >= LOGIN_MAX_FAIL) {
    return { ok: false, code: 'LOCKED_OUT', message: '시도가 많아 잠시 잠겼어요. 10분 뒤 다시 시도해 주세요.' };
  }
  var cur = req.currentPassword;
  var next = req.newPassword;
  if (typeof cur !== 'string' || !verifyPassword_(cur)) {
    bumpLoginFail_();
    return { ok: false, code: 'WRONG_PASSWORD', message: '현재 비밀번호가 올바르지 않아요.' };
  }
  var err = validatePassword_(next);
  if (err) return { ok: false, code: 'WEAK_PASSWORD', message: err };
  if (String(next) === String(cur)) {
    return { ok: false, code: 'SAME_PASSWORD', message: '지금과 다른 비밀번호로 정해 주세요.' };
  }
  if (req.newPasswordConfirm !== undefined && String(req.newPasswordConfirm) !== String(next)) {
    return { ok: false, code: 'MISMATCH', message: '새 비밀번호 확인이 서로 달라요.' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    setPassword_(String(next));          // 솔트 새로 + 해시 교체 + epoch 증가 → 기존 세션 모두 무효
    cache_().remove('sess_' + token);
    cache_().remove('pw_fail');
    var s = createSession_();
    return { ok: true, token: s.token, expiresAt: s.expiresAt };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* =====================================================================
 *  (관리용 · 에디터에서 직접 실행) 비밀번호를 잊었을 때 초기화
 *  Apps Script 편집기에서 이 함수를 한 번 실행하면 비밀번호가 지워지고,
 *  앱의 상담사 화면에서 "첫 상담사 비밀번호 설정"을 다시 할 수 있어요.
 * ===================================================================== */

function resetCounselorPassword() {
  props_().deleteProperty(PROP_SALT);
  props_().deleteProperty(PROP_HASH);
  props_().setProperty(PROP_EPOCH, String(currentEpoch_() + 1));
  Logger.log('상담사 비밀번호가 초기화되었습니다. 앱에서 첫 비밀번호를 다시 설정하세요.');
}
