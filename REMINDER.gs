// ================================================================
// 미결재 리마인더 메일 (2026-12-15)
//
//  결재 차례가 왔는데 처리되지 않은 건을 결재자에게 다시 알린다.
//   - 하루 1회 도는 별도 시간 트리거(runApprovalReminder). 1분 주기 processQueueTrigger 와 무관하다.
//   - 대기 2영업일 경과 시 1회차, 이후 결재자별로 2영업일 간격. 결재자 1명당 1통(묶음).
//   - 2회차 이상 건이 실린 메일은 관리자(REMIND_ADMIN_CC)를 참조로 넣는다.
//   - 대상: 품의(REQ)·구매품의(PRC)·검수보고서(INSP)의 현재 단계 '대기' — 0단계(기안자 본인 결재) 포함.
//
//  ⚠ 지켜야 할 것
//   1) 락을 잡지 않는다. 시트는 읽기만 한다(홈 화면과 같은 방식). — 2026-08-04 전역 락 장애 재발 방지
//      트리거는 모두 같은 계정으로 돌아 사용자 락도 공유되므로 getUserLock 도 쓰지 않는다.
//   2) 시트에 쓰는 것은 시스템로그 요약 1행뿐이다. 회차·발송일은 스크립트 속성(REMIND_STATE)에 둔다.
//   3) 속성 키는 MAIL_BUF_ / AUDIT_BUF_ 로 시작하면 안 된다(기존 버퍼 처리가 오염 항목으로 보고 지운다).
//   4) 같은 메일이 두 번 나가면 안 된다 → 날짜 표식과 회차를 먼저 기록하고 그 다음에 보낸다.
//      발송이 실패해도 다시 보내지 않고 관리자에게 알린다.
//   5) 메일에 [승인]/[반려] 직접 링크를 넣지 않는다. 문서 링크는 홈 화면이 문서를 여는 주소와 같은 형식이고
//      idx 를 붙이지 않는다 → 뷰어가 서버 판정으로 실제 결재자에게만 승인·반려 버튼을 보여 준다(_remindDocUrl_).
//   6) 이 파일 최상위에는 리터럴 상수만 둔다(파일 로드 순서에 기대지 않는다).
// ================================================================

var REMIND_MODE_KEY      = 'REMIND_MODE';       // 'off' | 'dry'(관리자에게만 발송) | 'on'. 없으면 'dry'
var REMIND_LAST_RUN_KEY  = 'REMIND_LAST_RUN';   // 'yyyy-MM-dd|표식' — 같은 날 재호출 차단
var REMIND_STATE_KEY     = 'REMIND_STATE';      // 회차·결재자별 마지막 발송일 (JSON). 길면 REMIND_STATE_1.. 로 나눈다
var REMIND_HOLIDAYS_KEY  = 'REMIND_HOLIDAYS';   // 임시공휴일 추가: 'yyyy-MM-dd' 를 쉼표·공백·줄바꿈으로 구분
var REMIND_HANDLER       = 'runApprovalReminder';

var REMIND_FIRST_BIZDAYS = 2;                   // 대기 N영업일 경과 시 1회차
var REMIND_GAP_BIZDAYS   = 2;                   // 결재자별 발송 간격(영업일)
var REMIND_CC_FROM_ROUND = 2;                   // 이 회차부터 관리자 참조
var REMIND_ADMIN_CC      = 'davidkang@inlct.com';
var REMIND_MIN_HOUR      = 8;                   // 한국 시간 이 시각 전에는 실행하지 않는다(직접 호출 방어)
var REMIND_MIN_QUOTA     = 30;                  // 남은 메일 한도가 이보다 적으면 건너뛴다(결재 메일 우선)
var REMIND_STATE_CHUNK   = 8000;                // 스크립트 속성 값 한도 9KB
var REMIND_STATE_MAX_CHUNKS = 6;
var REMIND_PREVIEW_MAX   = 5;                   // reminderPreview 1회 최대 발송 통수

// 공휴일(평일에 걸리는 날만 의미가 있다). 임시공휴일·회사 휴무는 스크립트 속성 REMIND_HOLIDAYS 에 추가한다.
//  ⚠ 해마다 다음 해 목록을 추가할 것. 목록이 없으면 그 날도 영업일로 계산될 뿐 오류는 나지 않는다.
var REMIND_HOLIDAYS = [
  '2026-12-25',
  '2027-01-01',
  '2027-02-08', '2027-02-09',                 // 설 연휴(2/6~2/8) + 대체공휴일
  '2027-03-01',
  '2027-05-03',                               // 노동절(토) 대체공휴일 — 노동절·제헌절은 2026년부터 관공서 공휴일
  '2027-05-05',
  '2027-05-13',                               // 부처님오신날
  '2027-07-19',                               // 제헌절(토) 대체공휴일
  '2027-08-16',                               // 광복절(일) 대체공휴일
  '2027-09-14', '2027-09-15', '2027-09-16',   // 추석 연휴
  '2027-10-04',                               // 개천절(일) 대체공휴일
  '2027-10-11',                               // 한글날(토) 대체공휴일
  '2027-12-27',                               // 성탄절(토) 대체공휴일
  // ── 2028년: 월력요항 발표 전(2027년 중반 예정). 현행 규정으로 계산한 값 — 발표 후 대조할 것 ──
  '2028-01-26', '2028-01-27', '2028-01-28',   // 설 연휴
  '2028-03-01',
  '2028-04-12',                               // 제23대 국회의원 선거일
  '2028-05-01',                               // 노동절
  '2028-05-02',                               // 부처님오신날
  '2028-05-05',
  '2028-06-06',
  '2028-07-17',                               // 제헌절
  '2028-08-15',
  '2028-10-02', '2028-10-03', '2028-10-04',   // 추석 연휴 (10/3 개천절과 겹침)
  '2028-10-05',                               // 개천절 대체공휴일
  '2028-10-09',
  '2028-12-25',
];

// 메일 구역 — 순서가 곧 메일 안의 순서다
var REMIND_KINDS = [
  { key: 'req',  name: '품의 결재',        short: '품의',       color: '#1a6fc4', bg: '#eaf3fc',
    desc: '결재를 요청받은 <b>구매품의서(1차 품의)</b>입니다.',
    descText: '결재를 요청받은 구매품의서(1차 품의)입니다.' },
  { key: 'prc',  name: '구매품의 결재',    short: '구매품의',   color: '#0f8a7e', bg: '#e3f5f2',
    desc: '결재를 요청받은 <b>구매품의서(구매팀 작성)</b>입니다.',
    descText: '결재를 요청받은 구매품의서(구매팀 작성)입니다.' },
  { key: 'insp', name: '검수보고서 결재',  short: '검수보고서', color: '#7b4bb7', bg: '#f1eafa',
    desc: '결재를 요청받은 <b>검수보고서</b>입니다.',
    descText: '결재를 요청받은 검수보고서입니다.' },
  { key: 'self', name: '기안자 본인 결재', short: '본인 결재',  color: '#d9822b', bg: '#fdf1e3',
    desc: '<b>직접 올리신 문서</b>입니다. 기안자 본인 승인을 해야 다음 결재자에게 넘어갑니다.',
    descText: '직접 올리신 문서입니다. 기안자 본인 승인을 해야 다음 결재자에게 넘어갑니다.' },
];
var REMIND_TYPE_NAME = { REQ: '품의', PRC: '구매품의', INSP: '검수보고서' };
var REMIND_TYPE_MENU = { REQ: 'pending_req', PRC: 'pending_prc', INSP: 'pending_insp' };   // Procurement_Home APPROVAL_TREE 키

// ── 날짜 (한국 시간, UTC+9 고정 — _fastKstFormat_ 과 같은 방식) ─────────────

function _remindYmdOfMs_(ms) {
  var t = new Date(ms + 9 * 3600 * 1000);
  function p(n) { return (n < 10 ? '0' : '') + n; }
  return t.getUTCFullYear() + '-' + p(t.getUTCMonth() + 1) + '-' + p(t.getUTCDate());
}

function _remindKstHour_(ms) {
  return new Date(ms + 9 * 3600 * 1000).getUTCHours();
}

/** 시트 셀 값(Date 또는 문자열) → 'yyyy-MM-dd'. 알 수 없으면 '' */
function _remindYmdOfCell_(v) {
  if (v === null || v === undefined || v === '') return '';
  var ms = (v && typeof v.getTime === 'function') ? v.getTime() : new Date(v).getTime();
  if (isNaN(ms)) return '';
  return _remindYmdOfMs_(ms);
}

function _remindYmdToUtcMs_(ymd) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(ymd || ''));
  return m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : NaN;
}

function _remindHolidaySet_(props) {
  var set = {};
  REMIND_HOLIDAYS.forEach(function(d) { set[d] = true; });
  try {
    String(props.getProperty(REMIND_HOLIDAYS_KEY) || '').split(/[\s,;]+/).forEach(function(d) {
      if (/^\d{4}-\d{2}-\d{2}$/.test(d)) set[d] = true;
    });
  } catch (_) {}
  return set;
}

function _remindIsBizDay_(ymd, holidays) {
  var ms = _remindYmdToUtcMs_(ymd);
  if (isNaN(ms)) return false;
  var dow = new Date(ms).getUTCDay();   // 0=일, 6=토
  return dow !== 0 && dow !== 6 && !holidays[ymd];
}

/** fromYmd 다음 날부터 toYmd 까지(양 끝 중 to 만 포함)의 영업일 수. 월요일 요청 → 수요일이면 2 */
function _remindBizDaysBetween_(fromYmd, toYmd, holidays) {
  var a = _remindYmdToUtcMs_(fromYmd), b = _remindYmdToUtcMs_(toYmd);
  if (isNaN(a) || isNaN(b) || b <= a) return 0;
  var DAY = 24 * 3600 * 1000, n = 0, guard = 0;
  for (var t = a + DAY; t <= b && guard < 800; t += DAY, guard++) {
    if (_remindIsBizDay_(_remindYmdOfMs_(t - 9 * 3600 * 1000), holidays)) n++;
  }
  return n;
}

// ── 대기 건 수집 (락 없음 · 읽기 전용) ─────────────────────────────────────

/**
 * 품의서목록·검수보고서목록을 한 번씩 읽어 '현재 단계가 대기'인 건을 모은다.
 * @param {Spreadsheet=} ss
 * @returns {{items:Array, anomalies:Array}}
 *   item: { kind, docType, key, token, idx, docNo, subject, drafter, email, name, startYmd, needsSeen }
 */
function _remindCollect_(ss) {
  ss = ss || SpreadsheetApp.openById(CONFIG.SHEET_ID);
  var items = [], anomalies = [];

  function push(o, emailRaw) {
    var email = String(emailRaw || '').trim().toLowerCase();
    if (!o.token) { anomalies.push(o.docNo + ': 토큰 없음'); return; }
    if (email.indexOf('@') < 1) { anomalies.push(o.docNo + ': 결재자 이메일 없음(' + o.idx + '단계)'); return; }
    o.email = email;
    o.key = o.token + '|' + o.idx;
    o.kind = (o.idx === 0) ? 'self' : (o.docType === 'PRC' ? 'prc' : (o.docType === 'INSP' ? 'insp' : 'req'));
    items.push(o);
  }

  // 1) 품의서목록 (REQ · PRC)
  var mainSheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  var rows = mainSheet ? mainSheet.getDataRange().getValues() : [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!_canDecideStatus_(r[COL.STATUS])) continue;           // 검토중 / 재상신 / 결재중 (…) 만
    var apprCount = parseInt(r[COL.APPR_COUNT]);
    var curIdx    = parseInt(r[COL.APPR_IDX]);
    if (isNaN(apprCount) || isNaN(curIdx) || curIdx < 0 || curIdx >= apprCount) continue;
    if (String(r[reqApprCol(curIdx, 3)] || '') !== '대기') continue;

    var docType = String(r[COL.DOC_TYPE] || 'REQ');
    if (docType !== 'PRC') docType = 'REQ';
    var resub   = parseInt(r[COL.RESUB_COUNT]) || 0;
    // 대기 시작: 1단계 이상 = 이전 단계 처리일시 / 0단계 = 제출 시각.
    //  ⚠ 재상신은 SUBMIT_AT 을 갱신하지 않는다 → 재상신 후 0단계는 시트에 시작 시각이 없다(needsSeen).
    var startYmd = (curIdx >= 1) ? _remindYmdOfCell_(r[reqApprCol(curIdx - 1, 4)]) : '';
    var needsSeen = false;
    if (!startYmd) {
      // 재상신 건은 단계와 무관하게 SUBMIT_AT(최초 제출 시각)을 쓰지 않는다 — 대기일이 부풀려진다
      if (resub > 0) needsSeen = true;
      else startYmd = _remindYmdOfCell_(r[COL.SUBMIT_AT]);
      if (!startYmd) needsSeen = true;
    }
    push({
      docType: docType, token: String(r[COL.TOKEN] || ''), idx: curIdx,
      docNo: String(r[COL.DOC_NO] || ''), subject: String(r[COL.SUBJECT] || ''),
      drafter: String(r[COL.DRAFTER] || ''), name: String(r[reqApprCol(curIdx, 1)] || ''),
      startYmd: startYmd, needsSeen: needsSeen,
    }, r[reqApprCol(curIdx, 2)]);
  }

  // 2) 검수보고서목록 (INSP) — 재상신 때 SUBMIT_AT 이 갱신되므로 예외가 없다
  var irows = _readInspRows_(ss);
  for (var j = 1; j < irows.length; j++) {
    var q = irows[j];
    var ist = String(q[INSP_COL.STATUS] || '');
    if (!(ist === '검토중' || ist.indexOf('결재중') === 0)) continue;
    var iCount = Math.min(parseInt(q[INSP_COL.APPR_COUNT]), INSP_COL.MAX_APPROVERS);
    var iIdx   = parseInt(q[INSP_COL.APPR_IDX]);
    if (isNaN(iCount) || isNaN(iIdx) || iIdx < 0 || iIdx >= iCount) continue;
    if (String(q[inspApprCol(iIdx, 3)] || '') !== '대기') continue;

    var iStart = (iIdx >= 1) ? _remindYmdOfCell_(q[inspApprCol(iIdx - 1, 4)]) : '';
    if (!iStart) iStart = _remindYmdOfCell_(q[INSP_COL.SUBMIT_AT]);
    push({
      docType: 'INSP', token: String(q[INSP_COL.TOKEN] || ''), idx: iIdx,
      docNo: String(q[INSP_COL.DOC_NO] || ''), subject: String(q[INSP_COL.SUBJECT] || ''),
      drafter: String(q[INSP_COL.DRAFTER_NAME] || ''), name: String(q[inspApprCol(iIdx, 1)] || ''),
      startYmd: iStart, needsSeen: !iStart,
    }, q[inspApprCol(iIdx, 2)]);   // ⚠ 수신자는 결재 블록의 이메일. INSP_COL.DRAFTER(원 품의 기안자)가 아니다
  }

  return { items: items, anomalies: anomalies };
}

// ── 상태 보관 (스크립트 속성) ──────────────────────────────────────────────
//  { v:1, m:'on'|'dry', a:{ 이메일: 마지막 발송일 }, d:{ 'token|idx': { e:이메일, n:회차, s:최초 발견일 } } }
//  m 이 현재 모드와 다르면 버린다 → 시험 운영(dry) 기록이 실제 운영(on) 회차에 섞이지 않는다.

function _remindMode_(props) {
  var m = String(props.getProperty(REMIND_MODE_KEY) || 'dry').trim().toLowerCase();
  return (m === 'on' || m === 'dry') ? m : 'off';
}

/**
 * @returns {Object} 상태. 저장된 값이 깨져 읽지 못했으면 빈 상태에 corrupt:true 를 붙인다(호출부가 관리자에게 알린다).
 *  모드가 바뀐 경우(m 불일치)는 정상적인 초기화이며 corrupt 가 아니다.
 */
function _remindLoadState_(props, mode) {
  var empty = { v: 1, m: mode, a: {}, d: {} };
  var raw = null;
  try {
    raw = props.getProperty(REMIND_STATE_KEY);
    if (!raw) return empty;
    if (raw.charAt(0) === '#') {
      var head = /^#(\d+):([AB])$/.exec(raw);
      if (!head) throw new Error('머리 형식 오류');
      var parts = [];
      for (var i = 1; i <= Number(head[1]); i++) {
        var part = props.getProperty(REMIND_STATE_KEY + '_' + head[2] + '_' + i);
        if (part === null) throw new Error('조각 누락 ' + i);
        parts.push(part);
      }
      raw = parts.join('');
    }
    var st = JSON.parse(raw);
    if (!st || st.v !== 1 || typeof st.a !== 'object' || typeof st.d !== 'object' || !st.a || !st.d) throw new Error('구조 오류');
    if (st.m !== mode) return empty;
    return st;
  } catch (_) {
    empty.corrupt = true;
    return empty;
  }
}

/**
 * 길면 조각으로 나눠 저장한다. 조각은 세대(A/B)를 번갈아 쓰고 메인 키를 맨 마지막에 바꾼다
 *  → 쓰는 도중 실패해도 메인 키는 이전 세대를 가리키므로 직전 상태가 그대로 남는다.
 * @returns {boolean} 전부 저장했으면 true. 너무 커서 문서별 회차를 버렸으면 false
 */
function _remindSaveState_(props, state) {
  var clean = { v: 1, m: state.m, a: state.a, d: state.d };
  var json = JSON.stringify(clean), complete = true;
  if (Math.ceil(json.length / REMIND_STATE_CHUNK) > REMIND_STATE_MAX_CHUNKS) {
    // 회차는 버리되, 결재자별 마지막 발송일(간격 = 중복 방지)과 재상신 건의 최초 발견일은 남긴다
    var slim = {};
    Object.keys(clean.d).forEach(function(k) { if (clean.d[k].s) slim[k] = { e: clean.d[k].e, n: 0, s: clean.d[k].s }; });
    json = JSON.stringify({ v: 1, m: clean.m, a: clean.a, d: slim });
    complete = false;
  }
  var cur = /^#\d+:([AB])$/.exec(String(props.getProperty(REMIND_STATE_KEY) || ''));
  var gen = (cur && cur[1] === 'A') ? 'B' : 'A';
  var chunks = Math.ceil(json.length / REMIND_STATE_CHUNK);
  if (chunks <= 1) {
    props.setProperty(REMIND_STATE_KEY, json);
    chunks = 0;
  } else {
    for (var i = 1; i <= chunks; i++) {
      props.setProperty(REMIND_STATE_KEY + '_' + gen + '_' + i, json.substring((i - 1) * REMIND_STATE_CHUNK, i * REMIND_STATE_CHUNK));
    }
    props.setProperty(REMIND_STATE_KEY, '#' + chunks + ':' + gen);
  }
  // 안 쓰는 조각 정리 (실패해도 무해 — 메인 키가 가리키지 않는다)
  ['A', 'B'].forEach(function(g) {
    for (var k = (g === gen ? chunks + 1 : 1); k <= REMIND_STATE_MAX_CHUNKS; k++) {
      try {
        var key = REMIND_STATE_KEY + '_' + g + '_' + k;
        if (props.getProperty(key) !== null) props.deleteProperty(key);
      } catch (_) {}
    }
  });
  return complete;
}

// ── 발송 계획 ──────────────────────────────────────────────────────────────

/**
 * 결재자별로 묶어 오늘 보낼 메일과 다음 상태를 정한다. 순수 계산(읽기·쓰기 없음).
 * @param {Array} items  _remindCollect_ 결과
 * @param {Object} state _remindLoadState_ 결과
 * @param {string} today 'yyyy-MM-dd'
 * @param {Object} holidays
 * @param {boolean=} force 미리보기용 — 대기 일수·간격과 무관하게 모든 대기 건을 싣는다
 * @param {number=} budget 이번 실행에서 쓸 수 있는 수신자 수(참조 포함). 넘는 결재자는 기록 없이 다음 실행으로 넘긴다
 * @returns {{sends:Array, next:Object, deferred:number}}
 *   send: { email, name, due:[item+{waited,round}], recent:[item], ccAdmin }
 */
function _remindPlan_(items, state, today, holidays, force, budget) {
  if (typeof budget !== 'number') budget = Infinity;
  var deferred = 0;
  var byEmail = {}, order = [];
  var next = { v: 1, m: state.m, a: {}, d: {} };

  items.forEach(function(it) {
    var prev = state.d[it.key];
    if (prev && prev.e !== it.email) prev = null;        // 결재자 교체 → 회차 초기화
    var start = it.startYmd, seen = '';
    if (it.needsSeen) { seen = (prev && prev.s) || today; start = seen; }
    var o = {
      kind: it.kind, docType: it.docType, key: it.key, token: it.token, idx: it.idx,
      docNo: it.docNo, subject: it.subject, drafter: it.drafter, email: it.email, name: it.name,
      waited: _remindBizDaysBetween_(start, today, holidays),
      count: (prev && prev.n) || 0, seen: seen, round: 0,
    };
    if (!byEmail[it.email]) { byEmail[it.email] = []; order.push(it.email); }
    byEmail[it.email].push(o);
  });

  var sends = [];
  order.forEach(function(email) {
    var list = byEmail[email];
    var due = [], recent = [];
    list.forEach(function(o) { ((force || o.waited >= REMIND_FIRST_BIZDAYS) ? due : recent).push(o); });
    var last = state.a[email] || '';
    var gapOk = force || !last || _remindBizDaysBetween_(last, today, holidays) >= REMIND_GAP_BIZDAYS;
    var send = due.length > 0 && gapOk;
    var cc = false;
    if (send) {
      cc = due.some(function(o) { return o.count + 1 >= REMIND_CC_FROM_ROUND; }) &&
           email !== String(REMIND_ADMIN_CC).toLowerCase();
      var cost = cc ? 2 : 1;
      if (cost > budget) { send = false; deferred++; }   // 메일 한도 보호 — 회차·발송일을 올리지 않으므로 다음 실행에 그대로 나간다
      else budget -= cost;
    }

    if (send) {
      due.forEach(function(o) { o.round = o.count + 1; });
      // 오래 안내된 건이 위로
      due.sort(function(a, b) { return (b.round - a.round) || (b.waited - a.waited) || (a.docNo < b.docNo ? -1 : 1); });
      var name = '';
      list.forEach(function(o) { if (!name && o.name) name = o.name; });
      sends.push({ email: email, name: name, due: due, recent: recent, ccAdmin: cc });
      next.a[email] = today;
    } else if (last) {
      next.a[email] = last;
    }

    list.forEach(function(o) {
      var n = o.round || o.count;
      if (n > 0 || o.seen) {
        var rec = { e: email, n: n };
        if (o.seen) rec.s = o.seen;
        next.d[o.key] = rec;
      }
    });
  });

  return { sends: sends, next: next, deferred: deferred };
}

// ── 메일 조립 ──────────────────────────────────────────────────────────────

/**
 * 문서 링크 — 홈 화면이 결재 대기 목록에서 문서를 열 때 쓰는 주소와 같은 형식이다(idx 없음).
 *  REQ·PRC: Procurement_Home.html 의 '?action=view&token=…&docNo=…' / INSP: '?action=insp_view&token=…'
 *
 *  ⚠ idx 를 붙이지 말 것 (2026-12-15).
 *    품의 뷰어(Procurement_Viewer.html)는 URL 의 idx 를 초기값으로 쓰고, 서버가 '이 사람은 결재자가 아님'(-1)이라고
 *    답해도 그 값을 지우지 않는다. 그래서 idx 가 붙은 링크를 결재자가 아닌 사람(참조로 받은 관리자, 전달받은 사람)이
 *    열면 승인·반려 버튼이 보인다(눌러도 서버가 거부하지만 보여서는 안 된다).
 *    idx 가 없으면 뷰어는 서버 판정만 쓴다 → 실제 결재자에게만 버튼이 보인다. 결재자 본인은 서버가 대기 단계를 찾아 준다.
 */
function _remindDocUrl_(it) {
  if (it.docType === 'INSP') {
    return CONFIG.WEBAPP_URL + '?action=insp_view&token=' + encodeURIComponent(it.token);
  }
  return CONFIG.WEBAPP_URL + '?action=view&token=' + encodeURIComponent(it.token) +
         '&docNo=' + encodeURIComponent(it.docNo || '');
}

/** 홈 결재 대기함 링크 — Procurement_Home 의 ?menu= 딥링크(ALLOWED_INITIAL_MENUS) */
function _remindBoxUrl_(docType, isSelf) {
  return CONFIG.WEBAPP_URL + '?menu=' + REMIND_TYPE_MENU[docType] + (isSelf ? '_drafter' : '_approver');
}

function _remindSubject_(send, prefix) {
  var parts = [];
  REMIND_KINDS.forEach(function(K) {
    var n = send.due.filter(function(o) { return o.kind === K.key; }).length;
    if (n) parts.push(K.short + ' ' + n);
  });
  return (prefix || '') + '[결재 리마인더] 결재 대기 ' + send.due.length + '건 — ' + parts.join(' · ');
}

/**
 * @param {Object} send _remindPlan_ 의 send
 * @param {Object=} opt { prefix, banner }  banner: 시험 운영·미리보기 안내문(텍스트)
 * @returns {{subject:string, html:string, plain:string}}
 */
function _remindBuildMail_(send, opt) {
  opt = opt || {};
  var who = send.name || send.email;
  var subject = _remindSubject_(send, opt.prefix);

  var h = '<div style="font-family:\'Malgun Gothic\',Arial,sans-serif;max-width:600px;margin:0 auto;background:#ffffff;">'
    + '<div style="background:#1a6fc4;padding:22px 32px;">'
    + '<div style="color:#ffffff;font-size:18px;font-weight:700;letter-spacing:2px;">구매품의 시스템</div>'
    + '<div style="color:#d3e6f8;font-size:13px;margin-top:3px;">결재 리마인더</div></div>';
  var t = [];

  if (opt.banner) {
    h += '<div style="background:#333d49;color:#ffffff;font-size:12.5px;padding:9px 32px;">' + escapeHtml(opt.banner) + '</div>';
    t.push('※ ' + opt.banner, '');
  }
  if (send.ccAdmin) {
    h += '<div style="background:#fdf1e3;color:#8a4b0a;font-size:12.5px;padding:9px 32px;border-bottom:1px solid #f3d9b8;">'
      + '2회 이상 안내된 건이 있어 이 메일은 <b>시스템 관리자에게도 함께 발송</b>되었습니다.</div>';
    t.push('※ 2회 이상 안내된 건이 있어 이 메일은 시스템 관리자에게도 함께 발송되었습니다.', '');
  }

  h += '<div style="padding:26px 32px 8px;">'
    + '<p style="font-size:15px;color:#111111;margin:0 0 8px;"><b>' + escapeHtml(who) + '</b> 님,</p>'
    + '<p style="font-size:14px;color:#444444;margin:0 0 20px;line-height:1.7;">결재를 기다리는 문서가 <b>' + send.due.length + '건</b> 있습니다.<br>'
    + '아래에서 종류별로 확인하신 후 <b>[결재하기]</b>를 눌러 승인 또는 반려해 주세요.</p>';
  t.push(who + ' 님,', '', '결재를 기다리는 문서가 ' + send.due.length + '건 있습니다.',
         '아래 [결재하기] 링크로 문서를 열면 승인·반려 버튼이 있습니다.', '');

  REMIND_KINDS.forEach(function(K) {
    var list = send.due.filter(function(o) { return o.kind === K.key; });
    if (!list.length) return;
    var isSelf = (K.key === 'self');

    h += '<table role="presentation" style="width:100%;border-collapse:collapse;margin:0 0 18px;">'
      + '<tr><td style="border-left:4px solid ' + K.color + ';background:' + K.bg + ';padding:10px 14px;">'
      + '<div style="font-size:15px;font-weight:700;color:' + K.color + ';">' + K.name + ' · ' + list.length + '건</div>'
      + '<div style="font-size:12.5px;color:#555555;margin-top:2px;">' + K.desc + '</div></td></tr>';
    t.push('■ ' + K.name + ' (' + list.length + '건) — ' + K.descText);

    var types = [];
    list.forEach(function(o) {
      var url = _remindDocUrl_(o);
      var typeName = REMIND_TYPE_NAME[o.docType] || o.docType;
      if (types.indexOf(o.docType) < 0) types.push(o.docType);
      var late = o.round >= REMIND_CC_FROM_ROUND;
      h += '<tr><td style="padding:12px 14px;border:1px solid #e6e9ed;border-top:none;">'
        + '<table role="presentation" style="width:100%;border-collapse:collapse;"><tr>'
        + '<td style="vertical-align:top;">'
        + '<div style="font-size:13.5px;font-weight:700;color:#111111;">'
        + (isSelf ? '<span style="display:inline-block;background:#f0f0f0;color:#555555;font-size:11px;font-weight:700;padding:1px 6px;margin-right:6px;">' + escapeHtml(typeName) + '</span>' : '')
        + escapeHtml(o.docNo || '-') + '</div>'
        + '<div style="font-size:13.5px;color:#222222;margin-top:2px;">' + escapeHtml(o.subject || '-') + '</div>'
        + '<div style="font-size:12px;color:#777777;margin-top:5px;">기안자 ' + escapeHtml(o.drafter || '-') + ' &nbsp;·&nbsp; '
        + '<span style="color:' + (late ? '#c0392b' : '#444444') + ';font-weight:700;">대기 ' + o.waited + '영업일</span>'
        + ' &nbsp;·&nbsp; 안내 ' + o.round + '회차</div>'
        + '</td>'
        + '<td style="vertical-align:middle;text-align:right;white-space:nowrap;padding-left:10px;">'
        + '<a href="' + url + '" style="display:inline-block;background:' + K.color + ';color:#ffffff;font-size:12.5px;font-weight:700;padding:8px 12px;border-radius:5px;text-decoration:none;">결재하기</a>'
        + '</td></tr></table></td></tr>';
      t.push('  · ' + (isSelf ? '[' + typeName + '] ' : '') + (o.docNo || '-') + ' — ' + (o.subject || '-'),
             '    기안자 ' + (o.drafter || '-') + ' / 대기 ' + o.waited + '영업일 / 안내 ' + o.round + '회차',
             '    ▶ 결재하기: ' + url);
    });

    h += '<tr><td style="padding:10px 0 0;text-align:right;">';
    types.forEach(function(dt) {
      var boxUrl = _remindBoxUrl_(dt, isSelf);
      var boxName = (isSelf ? (REMIND_TYPE_NAME[dt] + ' 본인 결재') : K.name) + ' 대기함';
      h += '<a href="' + boxUrl + '" style="font-size:12.5px;color:' + K.color + ';font-weight:700;text-decoration:none;margin-left:14px;">' + boxName + ' 열기 →</a>';
      t.push('  ▶ ' + boxName + ': ' + boxUrl);
    });
    h += '</td></tr></table>';
    t.push('');
  });

  if (send.recent.length) {
    h += '<div style="border-top:1px solid #e0e0e0;margin:6px 0 14px;"></div>'
      + '<div style="font-size:12.5px;color:#777777;margin-bottom:6px;">최근 요청 (참고 · 아직 리마인더 대상이 아닙니다)</div>';
    t.push('최근 요청 (참고 · 아직 리마인더 대상이 아닙니다)');
    send.recent.forEach(function(o) {
      var line = '[' + (REMIND_TYPE_NAME[o.docType] || o.docType) + (o.kind === 'self' ? ' · 본인 결재' : '') + '] '
               + (o.docNo || '-') + ' — ' + (o.subject || '-') + ' (기안자 ' + (o.drafter || '-') + ')';
      h += '<div style="font-size:12.5px;color:#555555;padding:2px 0;">· ' + escapeHtml(line) + '</div>';
      t.push('  · ' + line);
    });
    t.push('');
  }

  h += '<p style="font-size:12px;color:#888888;margin:20px 0 0;line-height:1.7;">이 안내는 결재가 처리될 때까지 ' + REMIND_GAP_BIZDAYS + '영업일마다 발송됩니다.<br>'
    + '이미 처리하셨다면 이 메일은 무시하셔도 됩니다.</p>'
    + '</div>'
    + '<div style="background:#f0f0f0;padding:16px 32px;text-align:center;margin-top:20px;">'
    + '<p style="font-size:11px;color:#888888;margin:0;">— ' + escapeHtml(CONFIG.FROM_NAME) + ' · 이 메일은 자동 발송되었습니다.</p>'
    + '</div></div>';
  t.push('이 안내는 결재가 처리될 때까지 ' + REMIND_GAP_BIZDAYS + '영업일마다 발송됩니다.',
         '이미 처리하셨다면 이 메일은 무시하셔도 됩니다.', '', '— ' + CONFIG.FROM_NAME);

  return { subject: subject, html: h, plain: t.join('\n') };
}

// ── 발송 ───────────────────────────────────────────────────────────────────

/**
 * 참조(cc)를 붙일 수 있는 발송. 재시도·별칭 폴백은 sendEmailWithRetry 와 같은 방식이다.
 *  (sendEmailWithRetry 는 cc 인자가 없어 그대로 쓸 수 없다. 기존 함수는 건드리지 않는다.)
 * 전부 실패하면 throw.
 */
function _remindSend_(to, cc, mail) {
  var lastErr;
  for (var i = 0; i < CONFIG.EMAIL_RETRY_COUNT; i++) {
    try {
      var opts = { htmlBody: mail.html };
      if (cc) opts.cc = cc;
      GmailApp.sendEmail(to, mail.subject, mail.plain, _mailOptions(opts));
      return true;
    } catch (e) {
      lastErr = e;
      if (CONFIG.MAIL_FROM) {
        try {
          var plainOpts = { name: CONFIG.FROM_NAME, htmlBody: mail.html };
          if (cc) plainOpts.cc = cc;
          GmailApp.sendEmail(to, mail.subject, mail.plain, plainOpts);
          Logger.log('[리마인더] From 별칭 실패 → 기본 계정으로 발송함. 원인: ' + e);
          return true;
        } catch (_) {}
      }
      if (i < CONFIG.EMAIL_RETRY_COUNT - 1) Utilities.sleep(CONFIG.EMAIL_RETRY_DELAY_MS);
    }
  }
  throw new Error('리마인더 메일 발송 실패: ' + (lastErr && lastErr.toString()));
}

// ── 트리거 진입점 ──────────────────────────────────────────────────────────

/**
 * 하루 1회 시간 트리거. 설치: installReminderTrigger()
 *  ⚠ 공개 이름이라 도메인 사용자가 google.script.run 으로 직접 부를 수 있다. 방어:
 *    - 접속자 신원이 확인되고 관리자가 아니면 거부한다. 트리거 실행은 신원이 비어 있거나 트리거 소유자(관리자)다.
 *      (신원이 비어 있을 때 거부하면 트리거 자체가 막힐 수 있어 통과시킨다 — 그 경우는 아래 표식·시각 제한이 막는다)
 *    - 날짜 표식은 시트를 읽기 '전에' 찍는다 → 동시에 여러 번 불려도 통과할 틈이 거의 없다.
 * @returns {Object} 처리 요약 (로그·테스트용)
 */
function runApprovalReminder() {
  var t0 = Date.now();
  var out = { ok: true, skipped: '', mode: '', sent: 0, failed: 0, docs: 0 };
  try {
    var caller = getRequestUserEmail_();
    if (caller && !isAdminUser(caller)) { out.ok = false; out.skipped = 'denied'; return out; }

    var props = PropertiesService.getScriptProperties();
    var mode = _remindMode_(props);
    out.mode = mode;
    if (mode === 'off') { out.skipped = 'off'; return out; }

    var today = _remindYmdOfMs_(t0);
    var holidays = _remindHolidaySet_(props);
    if (!_remindIsBizDay_(today, holidays)) { out.skipped = 'holiday'; return out; }        // 시트를 열지 않는다
    if (_remindKstHour_(t0) < REMIND_MIN_HOUR) { out.skipped = 'too_early'; return out; }
    if (String(props.getProperty(REMIND_LAST_RUN_KEY) || '').indexOf(today + '|') === 0) { out.skipped = 'already_ran'; return out; }

    // 남은 메일 한도가 적으면 결재 메일을 우선한다. 한도 조회가 안 되면 그대로 진행한다.
    var quota = -1;
    try { quota = MailApp.getRemainingDailyQuota(); } catch (_) {}
    if (quota >= 0 && quota < REMIND_MIN_QUOTA) {
      out.skipped = 'low_quota';
      Logger.log('[리마인더] 남은 메일 한도 ' + quota + ' — 건너뜀');
      return out;
    }

    // ① 날짜 표식을 먼저 찍는다(같은 날 재호출 차단). 시트를 읽기 전이라 동시 호출이 끼어들 틈이 좁다.
    var mark = today + '|' + Utilities.getUuid();
    props.setProperty(REMIND_LAST_RUN_KEY, mark);
    if (props.getProperty(REMIND_LAST_RUN_KEY) !== mark) { out.skipped = 'lost_race'; return out; }   // 같은 순간 다른 호출이 선점

    var found, state, plan;
    try {
      found = _remindCollect_();
      state = _remindLoadState_(props, mode);
      // 발송 상한 = 남은 한도 − 결재 메일 몫. 한도를 모르면 제한하지 않는다.
      plan  = _remindPlan_(found.items, state, today, holidays, false, quota >= 0 ? quota - REMIND_MIN_QUOTA : Infinity);
    } catch (readErr) {
      // 아직 아무것도 보내지 않았다 → 표식을 되돌려 관리자가 같은 날 다시 실행할 수 있게 한다
      try { if (props.getProperty(REMIND_LAST_RUN_KEY) === mark) props.deleteProperty(REMIND_LAST_RUN_KEY); } catch (_) {}
      throw readErr;
    }

    // ② 회차·발송일 기록 — 이후 발송이 끊겨도 같은 메일이 다시 나가지 않는다.
    var stateComplete = _remindSaveState_(props, plan.next);

    // ③ 발송
    var failures = [];
    plan.sends.forEach(function(s) {
      var ccPlanned = s.ccAdmin ? REMIND_ADMIN_CC : '';
      var to = s.email, cc = ccPlanned, opt = {};
      if (mode === 'dry') {
        to = REMIND_ADMIN_CC; cc = '';
        opt.prefix = '[시험] ';
        opt.banner = '시험 운영 메일입니다. 실제로는 ' + s.email + ' 에게' + (ccPlanned ? ' (참조: ' + ccPlanned + ')' : '') + ' 발송될 내용입니다.';
      }
      try {
        _remindSend_(to, cc, _remindBuildMail_(s, opt));
        out.sent++;
        out.docs += s.due.length;
      } catch (e) {
        out.failed++;
        failures.push(s.email + ' (' + s.due.length + '건): ' + e);
      }
    });

    // ④ 기록·알림 (루프 밖에서 한 번만)
    if (plan.sends.length > 0) {
      writeAuditLog({
        eventType: AUDIT_EVENT.REMINDER_SENT,
        actor: '(system) reminder', actorRole: 'system',
        reason: '결재 리마인더 ' + out.sent + '통 / ' + out.docs + '건' + (out.failed ? ' / 실패 ' + out.failed + '통' : '') +
                (mode === 'dry' ? ' (시험 운영 — 관리자에게만 발송)' : ''),
        payload: {
          mode: mode, date: today,
          to: plan.sends.map(function(s) {
            return { email: s.email, docs: s.due.map(function(o) { return o.docNo + '#' + o.round; }), cc: s.ccAdmin };
          }),
          failed: failures.length, anomalies: found.anomalies.slice(0, 20),
        },
      });
    }
    if (failures.length) {
      notifyAdminError('[리마인더] 발송 실패 ' + failures.length + '통 — 중복 방지를 위해 다시 보내지 않습니다. 다음 주기에 발송됩니다.\n' + failures.join('\n'));
    }
    if (!stateComplete) {
      notifyAdminError('[리마인더] 상태 기록이 너무 커서 문서별 회차를 저장하지 못했습니다(대기 건 과다). 회차가 1회차로 표시되고 관리자 참조가 빠질 수 있습니다. 발송 간격은 유지됩니다.');
    }
    if (state.corrupt) {
      notifyAdminError('[리마인더] 저장된 상태를 읽지 못해 처음부터 다시 계산했습니다. 회차가 1회차로 돌아가고, 간격보다 일찍 발송된 결재자가 있을 수 있습니다.');
    }
    if (plan.deferred) {
      out.deferred = plan.deferred;
      notifyAdminError('[리마인더] 남은 메일 한도(' + quota + ')가 적어 결재자 ' + plan.deferred + '명의 리마인더를 다음 실행으로 넘겼습니다.');
    }
    if (found.anomalies.length) Logger.log('[리마인더] 건너뛴 행: ' + found.anomalies.join(' / '));
    return out;
  } catch (err) {
    out.ok = false;
    out.error = String(err);
    console.error('[리마인더] 처리 실패: ' + err + ' / ' + (err && err.stack || ''));
    try { notifyAdminError('[리마인더] 처리 실패: ' + err); } catch (_) {}
    return out;
  } finally {
    Logger.log('[리마인더] ' + (out.skipped ? '건너뜀(' + out.skipped + ')' : '발송 ' + out.sent + '통 / ' + out.docs + '건 / 실패 ' + out.failed) +
               ' / 모드 ' + out.mode + ' / 소요 ' + (Date.now() - t0) + 'ms');
  }
}

// ── 운영 도구 (편집기에서 관리자가 실행) ───────────────────────────────────

/** 일 1회(오전 9시대) 트리거 설치. 자기 이름의 트리거만 지우고 다시 만든다 — 큐 트리거는 건드리지 않는다. */
function installReminderTrigger() {
  assertAdminWithLog('REMINDER_TRIGGER_INSTALL');
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === REMIND_HANDLER) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger(REMIND_HANDLER).timeBased().everyDays(1).atHour(9).create();
  var mode = PropertiesService.getScriptProperties().getProperty(REMIND_MODE_KEY) || 'dry';
  Logger.log('[리마인더] 트리거 설치됨 (매일 9시대). 현재 모드: ' + mode);
  return { ok: true, mode: mode };
}

function uninstallReminderTrigger() {
  assertAdminWithLog('REMINDER_TRIGGER_UNINSTALL');
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === REMIND_HANDLER) { ScriptApp.deleteTrigger(t); n++; }
  });
  Logger.log('[리마인더] 트리거 제거: ' + n + '개');
  return { ok: true, removed: n };
}

/** 점검 — 모드·마지막 실행·트리거·오늘 기준 대상. 아무것도 보내지 않고 아무것도 쓰지 않는다. */
function reminderStatus() {
  assertAdminWithLog('REMINDER_STATUS');
  var props = PropertiesService.getScriptProperties();
  var mode = _remindMode_(props);
  var today = _remindYmdOfMs_(Date.now());
  var holidays = _remindHolidaySet_(props);
  var found = _remindCollect_();
  var state = _remindLoadState_(props, mode);
  var plan = _remindPlan_(found.items, state, today, holidays, false);
  var triggers = 0;
  ScriptApp.getProjectTriggers().forEach(function(t) { if (t.getHandlerFunction() === REMIND_HANDLER) triggers++; });
  var res = {
    mode: mode, today: today, bizDay: _remindIsBizDay_(today, holidays),
    lastRun: props.getProperty(REMIND_LAST_RUN_KEY) || '', triggers: triggers,
    pendingDocs: found.items.length, anomalies: found.anomalies,
    wouldSendToday: plan.sends.map(function(s) {
      return { to: s.email, cc: s.ccAdmin, docs: s.due.map(function(o) { return o.docNo + ' (대기 ' + o.waited + ', ' + o.round + '회차)'; }) };
    }),
    lastSentByApprover: state.a,
  };
  Logger.log('[리마인더] ' + JSON.stringify(res, null, 2));
  return res;
}

/**
 * 미리보기 — 지금 대기 중인 건으로 실제 메일을 만들어 관리자에게만 보낸다(최대 REMIND_PREVIEW_MAX 통).
 *  대기 일수·간격과 무관하게 모든 대기 건을 싣는다. 회차·날짜 표식은 기록하지 않는다.
 */
function reminderPreview() {
  assertAdminWithLog('REMINDER_PREVIEW');
  var props = PropertiesService.getScriptProperties();
  var mode = _remindMode_(props);
  var today = _remindYmdOfMs_(Date.now());
  var found = _remindCollect_();
  var plan = _remindPlan_(found.items, _remindLoadState_(props, mode), today, _remindHolidaySet_(props), true);
  var sent = 0;
  plan.sends.slice(0, REMIND_PREVIEW_MAX).forEach(function(s) {
    _remindSend_(REMIND_ADMIN_CC, '', _remindBuildMail_(s, {
      prefix: '[미리보기] ',
      banner: '미리보기 메일입니다. ' + s.email + ' 의 현재 결재 대기 건 전체입니다(실제 발송 조건과 무관).',
    }));
    sent++;
  });
  Logger.log('[리마인더] 미리보기 ' + sent + '통 발송 (대상 결재자 ' + plan.sends.length + '명, 대기 ' + found.items.length + '건)');
  return { ok: true, sent: sent, approvers: plan.sends.length, pendingDocs: found.items.length };
}
