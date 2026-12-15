/**
 * 미결재 리마인더(REMINDER.gs) — 로컬 검증 (배포 없이 실제 .gs 함수 호출)
 * (memory: gas-local-test-harness)
 *
 *  [L] 링크: 리마인더의 문서 링크가 기존 결재요청 메일의 '확인' 링크와 글자 단위로 같고,
 *      그 링크의 token·idx 를 실제 뷰어 함수에 넣으면 본인의 '대기' 단계로 열린다(승인·반려 버튼이 뜨는 조건).
 *      대기함 링크의 menu 키는 Procurement_Home.html 의 허용 목록에 있다. 승인/반려 직접 링크는 없다.
 *  [C] 주기: 2영업일 경과 1회차 → 결재자별 2영업일 간격, 2회차부터 관리자 참조, 주말·공휴일 제외.
 *  [S] 안전: 락 0회, 시트 쓰기 = 시스템로그 1행뿐, 같은 날 재실행 0통, 실패해도 재발송 없음.
 *  [H] 홈 결재 대기함과 대상 일치.
 *
 * 실행: node tests/reminder_test.js      WT_DIR=<폴더> 뮤테이션 검사용
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const SRC = path.join(__dirname, '..');
const WT_DIR = process.env.WT_DIR || SRC;
const readWT = f => fs.readFileSync(path.join(WT_DIR, f), 'utf8');

const RealDate = Date;
const kst = s => RealDate.parse(s + '+09:00');
const CLOCK = { now: kst('2026-12-16T09:20:00') };   // 수요일
class FakeDate extends RealDate {
  constructor(...a) { if (a.length === 0) super(CLOCK.now); else super(...a); }
  static now() { return CLOCK.now; }
}
const D = s => new FakeDate(kst(s));

class FakeRange {
  constructor(sheet, row, col, nRows, nCols) { Object.assign(this, { sheet, row, col, nRows, nCols }); }
  getValues() {
    const out = [];
    for (let r = 0; r < this.nRows; r++) { const row = []; for (let c = 0; c < this.nCols; c++) row.push(this.sheet._get(this.row + r, this.col + c)); out.push(row); }
    return out;
  }
  setValues(vals) { this.sheet.writes++; vals.forEach((rv, r) => rv.forEach((v, c) => this.sheet._set(this.row + r, this.col + c, v))); return this; }
  setValue(v) { this.sheet.writes++; this.sheet._set(this.row, this.col, v); return this; }
  getRow() { return this.row; } getColumn() { return this.col; }
  setFontWeight() { return this; } setBackground() { return this; } setDataValidation() { return this; }
  createTextFinder(text) {
    const self = this; const opts = { entire: false };
    const finder = {
      matchEntireCell(b) { opts.entire = b; return finder; }, matchCase() { return finder; },
      findNext() {
        for (let r = 0; r < self.nRows; r++) for (let c = 0; c < self.nCols; c++) {
          const v = String(self.sheet._get(self.row + r, self.col + c) ?? '');
          if (opts.entire ? v === String(text) : v.indexOf(String(text)) >= 0) return new FakeRange(self.sheet, self.row + r, self.col + c, 1, 1);
        }
        return null;
      },
    };
    return finder;
  }
}
class FakeSheet {
  constructor(name) { this.name = name; this.rows = []; this.writes = 0; this.appends = 0; }
  _get(r, c) { const row = this.rows[r - 1]; return row ? (row[c - 1] ?? '') : ''; }
  _set(r, c, v) { while (this.rows.length < r) this.rows.push([]); const row = this.rows[r - 1]; while (row.length < c) row.push(''); row[c - 1] = v; }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, r.length), 0); }
  appendRow(vals) { this.appends++; this.rows.push(vals.slice()); return this; }
  getRange(row, col, nRows = 1, nCols = 1) { return new FakeRange(this, row, col, nRows, nCols); }
  getDataRange() { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  setFrozenRows() { return this; } setColumnWidth() { return this; }
  createTextFinder(t) { return this.getDataRange().createTextFinder(t); }
}
class FakeSpreadsheet {
  constructor() { this.sheets = {}; }
  getSheetByName(n) { return this.sheets[n] || null; }
  insertSheet(n) { this.sheets[n] = new FakeSheet(n); return this.sheets[n]; }
  getSheets() { return Object.values(this.sheets); }
}

const ADMIN = 'davidkang@inlct.com';
const KIM = 'kim@inlct.com', LEE = 'lee@inlct.com', CHOI = 'choi@inlct.com', PARK = 'park@inlct.com';
const NAMES = { [KIM]: '김기안', [LEE]: '이결재', [CHOI]: '최결재', [PARK]: '박재상', [ADMIN]: '강관리' };

function makeEnv() {
  const state = {
    active: ADMIN, mails: [], adminErrors: [], props: new Map(), cache: new Map(), uuid: 0,
    locks: 0, opens: 0, gmailFail: 0, quota: 1000, triggers: [], deleted: [],
  };
  const ss = new FakeSpreadsheet();
  const propsObj = {
    getProperty: k => (state.props.has(k) ? state.props.get(k) : null),
    setProperty: (k, v) => { state.props.set(k, String(v)); return propsObj; },
    deleteProperty: k => { state.props.delete(k); return propsObj; },
    getKeys: () => Array.from(state.props.keys()),
    getProperties: () => Object.fromEntries(state.props),
  };
  const cacheObj = {
    get: k => { const e = state.cache.get(k); return e && e.exp > CLOCK.now ? e.v : null; },
    put: (k, v, ttl) => { state.cache.set(k, { v: String(v), exp: CLOCK.now + (ttl || 600) * 1000 }); },
    remove: k => { state.cache.delete(k); },
  };
  const lock = () => ({ waitLock() { state.locks++; }, tryLock() { state.locks++; return true; }, releaseLock() {}, hasLock: () => true });
  const sandbox = {
    console: { log() {}, info() {}, warn() {}, error() {} },
    Date: FakeDate, Logger: { log() {} },
    Session: { getActiveUser: () => ({ getEmail: () => state.active }), getEffectiveUser: () => ({ getEmail: () => ADMIN }), getScriptTimeZone: () => 'Asia/Seoul' },
    SpreadsheetApp: { openById: () => { state.opens++; return ss; }, flush() {} },
    DriveApp: { getFolderById: () => { throw new Error('no folder'); }, getFileById: () => ({ setTrashed() {} }) },
    Utilities: {
      getUuid: () => 'uuid-' + String(++state.uuid).padStart(8, '0'),
      newBlob: (content, type, name) => ({ content, type, name }),
      formatDate: (d, tz, fmt) => {
        const p = n => String(n).padStart(2, '0'); const t = new RealDate((d.getTime ? d.getTime() : d) + 9 * 3600e3);
        const ymd = `${t.getUTCFullYear()}-${p(t.getUTCMonth() + 1)}-${p(t.getUTCDate())}`;
        return fmt.indexOf('HH') >= 0 ? `${ymd} ${p(t.getUTCHours())}:${p(t.getUTCMinutes())}` : ymd;
      },
      sleep() {},
    },
    LockService: { getScriptLock: lock, getUserLock: lock, getDocumentLock: lock },
    PropertiesService: { getScriptProperties: () => propsObj },
    CacheService: { getScriptCache: () => cacheObj },
    GmailApp: {
      sendEmail: (to, subj, plain, opts) => {
        if (state.gmailFail > 0) { state.gmailFail--; throw new Error('Gmail 발송 실패 시뮬레이션'); }
        opts = opts || {};
        state.mails.push({ to, subj, plain, html: opts.htmlBody || '', cc: opts.cc || '', from: opts.from || '', name: opts.name || '' });
      },
    },
    MailApp: { sendEmail() {}, getRemainingDailyQuota: () => state.quota },
    HtmlService: { createTemplateFromFile: () => ({ evaluate: () => ({ setTitle() { return this; }, setXFrameOptionsMode() { return this; } }) }), createHtmlOutput: () => ({ setTitle() { return this; }, setXFrameOptionsMode() { return this; } }), XFrameOptionsMode: {} },
    ContentService: { createTextOutput: () => ({ setMimeType() { return this; } }), MimeType: {} },
    ScriptApp: {
      getProjectTriggers: () => state.triggers.slice(),
      deleteTrigger: t => { state.deleted.push(t.h); state.triggers = state.triggers.filter(x => x !== t); },
      newTrigger: h => {
        const spec = { h, getHandlerFunction: () => h };
        const b = { timeBased: () => b, everyDays: n => { spec.days = n; return b; }, everyMinutes: n => { spec.minutes = n; return b; }, atHour: n => { spec.hour = n; return b; }, create: () => { state.triggers.push(spec); return spec; } };
        return b;
      },
    },
    MimeType: { PDF: 'application/pdf', PLAIN_TEXT: 'text/plain' },
  };
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  ['Code.gs', 'INSP.gs', 'PO.gs', 'REMINDER.gs'].forEach(f => vm.runInContext(readWT(f), sandbox, { filename: f }));
  sandbox.__state = state;
  vm.runInContext(`notifyAdminError = function (m) { __state.adminErrors.push(String(m)); };`, sandbox);
  sandbox.CONFIG.ADMIN_EMAILS = [ADMIN];
  const env = {
    sb: sandbox, ss, state,
    as(u) { state.active = u; return env; },
    main: () => ss.getSheetByName(sandbox.CONFIG.SHEET_NAME),
    insp: () => ss.getSheetByName(sandbox.CONFIG.INSP_SHEET_NAME),
    audit: () => ss.getSheetByName(sandbox.CONFIG.AUDIT_SHEET_NAME),
    run(at) { if (at) CLOCK.now = kst(at); state.mails = []; state.active = ADMIN; return sandbox.runApprovalReminder(); },
    to: email => state.mails.filter(m => m.to === email),
    remState: () => JSON.parse(state.props.get('REMIND_STATE') || '{}'),
  };
  return env;
}

// ── 픽스처 ───────────────────────────────────────────────────────
//  12/14(월) 12/15(화) 12/16(수·기준일) 12/17(목) 12/18(금) / 12/25(금) 성탄절
function seed(env) {
  const sb = env.sb, C = sb.COL, I = sb.INSP_COL;
  const main = sb.getOrCreateSheet(env.ss, sb.CONFIG.SHEET_NAME);
  sb.ensureHeaders(main);
  // ap(이메일, 상태, 처리일시)
  const ap = (email, status, at) => ({ label: '결재자', name: NAMES[email.toLowerCase()], email, status: status || '대기', at: at ? D(at) : '' });
  function req(o) {
    const row = new Array(C.APPR_START).fill('');
    row[C.SUBMIT_AT] = D(o.submit || '2026-12-01T09:00:00');
    row[C.DOC_NO] = o.docNo; row[C.ISSUE_DATE] = D('2026-12-01T00:00:00');
    row[C.DRAFTER] = NAMES[(o.approvers[0].email || '').toLowerCase()] || '기안자'; row[C.DEPT] = '개발팀';
    row[C.SUBJECT] = o.subject || ('품목 ' + o.docNo + ' <A&B>'); row[C.PURPOSE] = '용도'; row[C.VENDOR_NAME] = '라인테크';
    row[C.ITEMS] = '1. 볼트 | M8 | 10개 | 1,000 KRW'; row[C.TOTAL_AMT] = 10000;
    row[C.STATUS] = o.status; row[C.TOKEN] = o.token; row[C.APPR_COUNT] = o.approvers.length; row[C.APPR_IDX] = o.idx;
    row[C.RESUB_COUNT] = o.resub || 0; row[C.ATTACH_LIST] = '[]'; row[C.MOVE_STATUS] = 'STAGING';
    row[C.DOC_TYPE] = o.docType || 'REQ'; row[C.PARENT_DOC_ID] = '';
    o.approvers.forEach(a => row.push(a.label, a.name, a.email, a.status, a.at, ''));
    main.appendRow(row);
  }
  // 이결재(LEE): 품의 1 + 구매품의 1 + 검수 1 + 본인 결재 1 (모두 2영업일 이상) + 최근 요청 1
  req({ docNo: 'TH-AP-26-101', token: 'tok-req',  status: '결재중 (결재자 1)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-14T10:00:00'), ap(LEE)] });
  req({ docNo: 'TO-PO-26-401', token: 'tok-prc',  status: '결재중 (결재자 1)', idx: 1, docType: 'PRC', approvers: [ap(KIM, '승인', '2026-12-11T10:00:00'), ap(LEE)] });
  req({ docNo: 'TH-AP-26-104', token: 'tok-self', status: '검토중', idx: 0, submit: '2026-12-14T17:30:00', approvers: [ap(LEE), ap(CHOI)] });
  req({ docNo: 'TH-AP-26-107', token: 'tok-new',  status: '결재중 (결재자 1)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-15T10:00:00'), ap(LEE)] });
  // 최결재(CHOI): 1영업일짜리만 → 수요일엔 미발송, 목요일에 1회차
  req({ docNo: 'TH-AP-26-108', token: 'tok-choi', status: '결재중 (결재자 1)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-15T16:00:00'), ap(CHOI)] });
  // 김기안(KIM): 구매품의 본인 결재, 시트 이메일 대소문자 섞임
  req({ docNo: 'TO-PO-26-402', token: 'tok-kim',  status: '검토중', idx: 0, docType: 'PRC', submit: '2026-12-10T09:00:00', approvers: [ap('Kim@INLCT.com'), ap(LEE)] });
  // 관리자 본인이 결재자
  req({ docNo: 'TH-AP-26-109', token: 'tok-adm',  status: '결재중 (결재자 1)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-10T10:00:00'), ap(ADMIN)] });
  // 박재상(PARK): 재상신 후 0단계 — SUBMIT_AT 은 옛 제출 시각 그대로
  req({ docNo: 'TH-AP-26-090', token: 'tok-resub', status: '재상신', idx: 0, resub: 1, submit: '2026-11-20T09:00:00', approvers: [ap(PARK), ap(LEE)] });
  // 제외돼야 하는 행
  req({ docNo: 'X-UPLOAD',  token: 'tok-x1', status: '업로드오류', idx: 0, approvers: [ap(CHOI), ap(LEE)] });
  req({ docNo: 'X-REJECT',  token: 'tok-x2', status: '반려', idx: 1, approvers: [ap(KIM, '승인', '2026-12-01T10:00:00'), ap(CHOI, '반려', '2026-12-02T10:00:00')] });
  req({ docNo: 'X-DISCARD', token: 'DISCARDED_x3', status: '폐기', idx: 1, approvers: [ap(KIM, '승인', '2026-12-01T10:00:00'), ap(CHOI)] });
  req({ docNo: 'X-FINAL',   token: 'tok-x4', status: '최종승인', idx: 2, approvers: [ap(KIM, '승인', '2026-12-01T10:00:00'), ap(CHOI, '승인', '2026-12-02T10:00:00')] });
  req({ docNo: 'X-NOEMAIL', token: 'tok-x5', status: '결재중 (결재자 1)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-01T10:00:00'), { label: '결재자', name: '무명', email: '', status: '대기', at: '' }] });

  const isheet = sb.ensureInspSheet();
  function insp(o) {
    const row = new Array(sb.INSP_TOTAL_COLS).fill('');
    row[I.SUBMIT_AT] = D(o.submit || '2026-12-01T09:00:00'); row[I.DOC_NO] = o.docNo; row[I.SEQ] = 1;
    row[I.PRC_TOKEN] = 'tok-prc'; row[I.REQ_TOKEN] = 'tok-req'; row[I.PO_NO] = 'TO-PO-26-401'; row[I.REQ_NO] = 'TH-AP-26-101';
    row[I.SUBJECT] = '검수 ' + o.docNo; row[I.VENDOR_NAME] = '라인테크'; row[I.DRAFTER] = 'origin@inlct.com'; row[I.DRAFTER_NAME] = '원기안';
    row[I.STATUS] = o.status; row[I.TOKEN] = o.token; row[I.APPR_COUNT] = o.approvers.length; row[I.APPR_IDX] = o.idx;
    row[I.RESUB_COUNT] = 0; row[I.PHOTO_LIST] = '[]'; row[I.MOVE_STATUS] = 'STAGING';
    o.approvers.forEach((a, k) => { const b = I.APPR_START + k * I.APPR_COLS; row[b] = a.label; row[b + 1] = a.name; row[b + 2] = a.email; row[b + 3] = a.status; row[b + 4] = a.at; });
    isheet.appendRow(row);
  }
  insp({ docNo: 'TH-AP-26-088-01', token: 'tok-insp', status: '결재중 (이결재)', idx: 1, approvers: [ap(KIM, '승인', '2026-12-14T11:00:00'), ap(LEE)] });
  insp({ docNo: 'X-INSP-REJ', token: 'tok-ix', status: '반려', idx: 1, approvers: [ap(KIM, '승인', '2026-12-01T11:00:00'), ap(LEE, '반려', '2026-12-02T11:00:00')] });
  sb.ensureAuditLogSheet();
  env.state.props.set('REMIND_MODE', 'on');
  return env;
}

let pass = 0, fail = 0; const failures = [];
function check(name, fn) {
  try {
    const r = fn();
    if (r === true) { pass++; console.log('  ✓ ' + name); }
    else { fail++; failures.push(name); console.log('  ✗ ' + name + '  → ' + (typeof r === 'string' ? r : JSON.stringify(r))); }
  } catch (e) { fail++; failures.push(name); console.log('  ✗ ' + name + '  → 예외: ' + (e && e.stack || e)); }
}
const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b) || ('기대 ' + JSON.stringify(b) + ' / 실제 ' + JSON.stringify(a));
const snap = env => JSON.stringify({ m: env.main().rows, i: env.insp().rows }, (k, v) => v);
const hrefs = html => Array.from(html.matchAll(/href="([^"]+)"/g)).map(m => m[1]);
const docsOf = (env, key) => { const d = env.remState().d || {}; return d[key]; };

// ════════════════════════════════════════════════════════════════
console.log('\n[1] 수요일(12/16) 첫 실행 — 실제 운영(on)');
const env = seed(makeEnv());
const before = snap(env);
const auditBefore = env.audit().rows.length;
const w0 = [env.main().writes, env.main().appends, env.insp().writes, env.insp().appends];
const r1 = env.run('2026-12-16T09:20:00');
const lee1 = env.to(LEE)[0];
check('실행 결과: 3통 발송(이결재·김기안·관리자), 실패 0', () => eq([r1.ok, r1.skipped, r1.sent, r1.failed], [true, '', 3, 0]));
check('수신자 = 이결재·김기안(소문자)·관리자 / 최결재(1영업일)·박재상(재상신 첫 발견) 없음',
  () => eq(env.state.mails.map(m => m.to).sort(), [ADMIN, KIM, LEE].sort()));
check('이결재 제목: 종류별 건수', () => eq(lee1.subj, '[결재 리마인더] 결재 대기 4건 — 품의 1 · 구매품의 1 · 검수보고서 1 · 본인 결재 1'));
check('김기안 제목: 본인 결재만', () => eq(env.to(KIM)[0].subj, '[결재 리마인더] 결재 대기 1건 — 본인 결재 1'));
check('1회차에는 참조 없음', () => env.state.mails.every(m => m.cc === '') || '참조가 붙음');
check('본문에 4구역 이름이 모두 있고 순서가 품의→구매품의→검수→본인', () => {
  const pos = ['품의 결재 · 1건', '구매품의 결재 · 1건', '검수보고서 결재 · 1건', '기안자 본인 결재 · 1건'].map(s => lee1.html.indexOf(s));
  return (pos.every(p => p >= 0) && pos.join() === pos.slice().sort((a, b) => a - b).join()) || pos;
});
check('본인 결재 구역: "직접 올리신 문서" 문구 + 문서 종류 배지', () => /직접 올리신 문서/.test(lee1.html) && /TH-AP-26-104/.test(lee1.html));
check('대기 일수·회차 표기 (월요일 17:30 제출 → 2영업일, 12/11 승인 → 3영업일)', () =>
  /TH-AP-26-104[\s\S]*?대기 2영업일[\s\S]*?안내 1회차/.test(lee1.html) && /TO-PO-26-401[\s\S]*?대기 3영업일/.test(lee1.html));
check('1영업일 건(TH-AP-26-107)은 "최근 요청"에만', () => {
  const i = lee1.html.indexOf('최근 요청'), j = lee1.html.indexOf('TH-AP-26-107');
  return (i > 0 && j > i) || [i, j];
});
check('제목·본문 HTML 이스케이프 (<A&B>)', () => lee1.html.indexOf('<A&B>') < 0 && lee1.html.indexOf('&lt;A&amp;B&gt;') > 0);
check('제외: 업로드오류·반려·폐기·최종승인·이메일 없는 행은 어느 메일에도 없음', () => {
  const all = env.state.mails.map(m => m.html + m.plain).join('');
  return !/X-UPLOAD|X-REJECT|X-DISCARD|X-FINAL|X-NOEMAIL|X-INSP-REJ/.test(all) || '제외 대상이 메일에 있음';
});
check('발신 옵션: 별칭·이름이 기존 메일과 같은 경로(_mailOptions)', () => eq([lee1.from, lee1.name], [env.sb.CONFIG.MAIL_FROM || '', env.sb.CONFIG.FROM_NAME]));

console.log('\n[S] 안전 — 락·시트 쓰기');
check('스크립트/사용자 락 호출 0회', () => eq(env.state.locks, 0));
check('품의서목록·검수보고서목록 값 불변', () => snap(env) === before || '시트가 바뀜');
check('두 시트에 쓰기 호출 0회 (setValue/setValues/appendRow)', () => eq([env.main().writes, env.main().appends, env.insp().writes, env.insp().appends], w0));
check('시스템로그 +1행, REMINDER_SENT / (system) reminder', () => {
  const rows = env.audit().rows; const last = rows[rows.length - 1].map(String).join('|');
  return (rows.length === auditBefore + 1 && /REMINDER_SENT/.test(last) && /\(system\) reminder/.test(last)) || last.slice(0, 300);
});
check('스크립트 속성: REMIND_ 키만 생김', () => {
  const keys = Array.from(env.state.props.keys()).filter(k => !/^REMIND_(MODE|LAST_RUN|STATE)$/.test(k));
  return keys.length === 0 || keys;
});
check('관리자 오류 알림 0건', () => eq(env.state.adminErrors.length, 0));

// ── [L] 링크 ─────────────────────────────────────────────────────
console.log('\n[L] 링크 — 메일에서 결재 화면으로');
(function linkChecks() {
  const sb = env.sb;
  const allMails = env.state.mails.slice();
  const WEB = sb.CONFIG.WEBAPP_URL;
  const q = u => Object.fromEntries(new URL(u).searchParams);
  const homeSrc = readWT('Procurement_Home.html'), viewerSrc = readWT('Procurement_Viewer.html');

  // 기대 링크 = 홈 화면이 결재 대기 목록에서 문서를 열 때 쓰는 주소(idx 없음)
  const eReq  = WEB + '?action=view&token=tok-req&docNo=TH-AP-26-101';
  const ePrc  = WEB + '?action=view&token=tok-prc&docNo=TO-PO-26-401';
  const eSelf = WEB + '?action=view&token=tok-self&docNo=TH-AP-26-104';
  const eKim  = WEB + '?action=view&token=tok-kim&docNo=TO-PO-26-402';
  const eInsp = WEB + '?action=insp_view&token=tok-insp';
  check('홈 화면이 같은 형식으로 문서를 여는지(대조 기준이 실제 코드에 있음)', () =>
    homeSrc.indexOf("WEBAPP_URL + '?action=view&token=' + encodeURIComponent(token) + '&docNo=' + encodeURIComponent(docNo)") > 0 &&
    homeSrc.indexOf("WEBAPP_URL + '?action=insp_view&token=' + encodeURIComponent(token)") > 0);
  const leeLinks = hrefs(lee1.html);
  check('품의: 리마인더 문서 링크 = 홈이 여는 주소 (글자 단위)', () => leeLinks.indexOf(eReq) >= 0 || { 기대: eReq, 실제: leeLinks });
  check('구매품의: 동일', () => leeLinks.indexOf(ePrc) >= 0 || { 기대: ePrc, 실제: leeLinks });
  check('본인 결재(0단계): 동일', () => leeLinks.indexOf(eSelf) >= 0 || { 기대: eSelf, 실제: leeLinks });
  check('검수보고서: 동일', () => leeLinks.indexOf(eInsp) >= 0 || { 기대: eInsp, 실제: leeLinks });
  check('구매품의 본인 결재(김기안): 동일', () => hrefs(env.to(KIM)[0].html).indexOf(eKim) >= 0 || hrefs(env.to(KIM)[0].html));
  check('텍스트 본문에도 같은 링크', () => [eReq, ePrc, eSelf, eInsp].every(u => lee1.plain.indexOf(u) >= 0) || '텍스트 본문에 링크 없음');
  check('버튼 이름은 "결재하기"', () => />결재하기<\/a>/.test(lee1.html) && lee1.html.indexOf('문서 열고 결재하기') < 0 && lee1.plain.indexOf('▶ 결재하기: ') > 0);
  check('승인/반려 직접 링크(action=approve) 없음 — 모든 메일', () => allMails.every(m => (m.html + m.plain).indexOf('action=approve') < 0) || 'action=approve 있음');
  check('문서 링크에 idx 가 없음 — 모든 메일 (결재자가 아닌 사람에게 버튼이 보이는 원인)', () => {
    const bad = [];
    allMails.forEach(m => hrefs(m.html).forEach(u => { if (q(u).idx !== undefined) bad.push(u); }));
    return (bad.length === 0 && allMails.every(m => !/[?&]idx=/.test(m.plain))) || bad;
  });

  // 품의 뷰어(Procurement_Viewer.html)의 버튼 표시 판정을 그대로 옮긴 것 — 원본이 바뀌면 아래 대조가 실패한다
  check('뷰어의 버튼 판정 코드가 이 테스트가 옮긴 내용과 같음', () =>
    viewerSrc.indexOf("var IDX      = parseInt('<?= approverIndex ?>'); if(isNaN(IDX)) IDX = -1;") > 0 &&
    viewerSrc.indexOf("if(typeof d.myApproverIdx === 'number') IDX = d.myApproverIdx;") > 0 &&
    viewerSrc.indexOf("if(!TOKEN || !me){") > 0 && viewerSrc.indexOf("if(me.status !== '대기'){") > 0);
  // legacyViewer: 2026-12-15 수정 전 뷰어(서버가 -1 을 줘도 URL idx 를 유지) — 아직 배포 전인 운영 버전의 동작
  function reqViewerShowsButtons(url, who, legacyViewer) {
    const p = q(url);
    if (p.action !== 'view') return '품의 뷰어 링크가 아님: ' + url;
    // doGet: idx 파라미터가 숫자일 때만 approverIndex, 없으면 '' → 화면의 IDX 는 -1
    const hint = (p.idx !== undefined && p.idx !== '' && !isNaN(p.idx)) ? parseInt(p.idx) : '';
    let IDX = parseInt(hint); if (isNaN(IDX)) IDX = -1;
    env.as(who);
    const res = sb.getRequisitionForViewer(p.token, hint);
    env.as(ADMIN);
    if (!res.ok) throw new Error(res.message);
    const d = res.data;
    if (legacyViewer ? (typeof d.myApproverIdx === 'number' && d.myApproverIdx >= 0) : (typeof d.myApproverIdx === 'number')) IDX = d.myApproverIdx;
    const me = d.approvers[IDX];
    if (d.status === '폐기' || d.status === '최종승인' || d.status === '반려') return false;
    if (!p.token || !me) return false;
    if (me.status !== '대기') return false;
    if (!(d.status === '검토중' || d.status.indexOf('결재중') === 0 || d.status === '재상신')) return false;
    for (let i = 0; i < IDX; i++) if (d.approvers[i] && d.approvers[i].status !== '승인') return false;
    return true;
  }
  check('실제 결재자(이결재): 품의·구매품의·본인 결재 링크 → 승인·반려 버튼 보임', () =>
    eq([eReq, ePrc, eSelf].map(u => reqViewerShowsButtons(u, LEE)), [true, true, true]));
  check('실제 결재자(김기안, 시트 이메일 대소문자 섞임): 본인 결재 링크 → 버튼 보임', () => eq(reqViewerShowsButtons(eKim, KIM), true));
  check('결재자가 아닌 관리자: 같은 링크 → 버튼 안 보임', () =>
    eq([eReq, ePrc, eSelf, eKim].map(u => reqViewerShowsButtons(u, ADMIN)), [false, false, false, false]));
  check('결재선에 있지만 차례가 아닌 사람(김기안 = 0단계 승인 완료): 버튼 안 보임', () => eq(reqViewerShowsButtons(eReq, KIM), false));
  check('결재선의 다음 단계 사람(최결재, 본인 결재 대기 중인 문서): 버튼 안 보임', () => eq(reqViewerShowsButtons(eSelf, CHOI), false));
  check('[원인 재현] 수정 전 뷰어: idx 가 붙은 링크를 결재자가 아닌 관리자가 열면 버튼이 보였다', () =>
    eq(reqViewerShowsButtons(eReq + '&idx=1', ADMIN, true), true));
  check('수정 전 뷰어(현재 운영 버전)에서도 리마인더 링크(idx 없음)는 결재자에게만 버튼', () =>
    eq([reqViewerShowsButtons(eReq, LEE, true), reqViewerShowsButtons(eReq, ADMIN, true), reqViewerShowsButtons(eSelf, LEE, true), reqViewerShowsButtons(eSelf, ADMIN, true)], [true, false, true, false]));
  check('[근본 수정] 새 뷰어: idx 가 붙은 기존 결재요청 메일 링크도 결재자가 아니면 버튼 안 보임, 결재자는 그대로 보임', () =>
    eq([reqViewerShowsButtons(eReq + '&idx=1', ADMIN), reqViewerShowsButtons(eReq + '&idx=1', CHOI), reqViewerShowsButtons(eReq + '&idx=1', LEE),
        reqViewerShowsButtons(eSelf + '&idx=0', ADMIN), reqViewerShowsButtons(eSelf + '&idx=0', LEE)], [false, false, true, false, true]));
  check('[근본 수정] 새 뷰어: idx 가 어긋난 링크(0단계 번호)를 실제 결재자(1단계)가 열어도 버튼 보임', () =>
    eq(reqViewerShowsButtons(eReq + '&idx=0', LEE), true));
  // 화면 테스트(tests/html_viewer_idx_test.py)용 픽스처 — 실제 서버 함수가 만든 응답
  if (process.env.DUMP_FIXTURES) {
    const view = (token, who, hint) => { env.as(who); const r = sb.getRequisitionForViewer(token, hint); env.as(ADMIN); return r; };
    fs.writeFileSync(process.env.DUMP_FIXTURES, JSON.stringify({
      approver:      view('tok-req', LEE, 1),      // 실제 결재자 (1단계 대기)
      approverNoIdx: view('tok-req', LEE, ''),
      approverWrong: view('tok-req', LEE, 0),      // idx 가 어긋난 링크
      outsider:      view('tok-req', ADMIN, 1),    // 결재선에 없는 사람 + idx 붙은 링크
      outsiderNoIdx: view('tok-req', ADMIN, ''),
      prevStage:     view('tok-req', KIM, 1),      // 앞 단계 승인 완료자
      selfDrafter:   view('tok-self', LEE, 0),     // 본인 결재(0단계 대기)
      selfNext:      view('tok-self', CHOI, 0),    // 그 문서의 다음 단계 결재자(아직 차례 아님)
      selfOutsider:  view('tok-self', ADMIN, 0),
      prcApprover:   view('tok-prc', LEE, 1),      // 구매품의(PRC) — 실제 결재자
      prcOutsider:   view('tok-prc', ADMIN, 1),    // 구매품의(PRC) — 결재선에 없는 사람
    }, null, 1));
  }
  function inspViewerShowsButtons(url, who) {
    const p = q(url);
    env.as(who);
    const d = sb.getInspViewerDataForClient(p.token, p.idx === undefined ? null : p.idx);
    env.as(ADMIN);
    if (!d.ok) throw new Error(d.message);
    // Procurement_INSP_Viewer.html: MY_IDX = res.myApproverIdx(숫자 아니면 -1), 버튼 조건 MY_IDX>=0 && MY_IDX===cur
    const my = (typeof d.myApproverIdx === 'number') ? d.myApproverIdx : -1;
    const cur = (d.curIdx !== undefined) ? d.curIdx : d.apprIdx;
    if (d.status === '최종승인(INSP)' || d.status === '반려') return false;
    return my >= 0 && my === cur;
  }
  check('검수보고서 링크: 실제 결재자(이결재)는 버튼 보임 / 관리자·앞 단계 승인자(김기안)는 안 보임', () =>
    eq([inspViewerShowsButtons(eInsp, LEE), inspViewerShowsButtons(eInsp, ADMIN), inspViewerShowsButtons(eInsp, KIM)], [true, false, false]));
  check('서버 방어: 결재자가 아닌 관리자가 승인 요청을 보내도 거부되고 시트는 그대로', () => {
    const snap0 = snap(env);
    env.as(ADMIN);
    const r1 = sb.processDecisionFromClient({ token: 'tok-req', decision: 'approve', comment: '' });
    const r2 = sb.processInspDecisionFromClient({ token: 'tok-insp', decision: 'approve', comment: '' });
    return (r1.ok === false && r2.ok === false && snap(env) === snap0) || [r1, r2];
  });
  env.state.locks = 0;   // 위 결재 시도가 잡은 락은 리마인더와 무관

  // 대기함 링크: Procurement_Home.html 의 딥링크 허용 목록과 대조
  const home = readWT('Procurement_Home.html');
  const tree = Array.from(home.matchAll(/\{\s*key:'(pending_[a-z]+)'/g)).map(m => m[1]);
  const allowed = [];
  tree.forEach(k => allowed.push(k, k + '_drafter', k + '_approver'));
  check('홈 결재 트리 키 3개를 HTML 에서 읽음', () => eq(tree, ['pending_req', 'pending_prc', 'pending_insp']));
  check('홈이 ?menu= 를 받는 경로가 그대로 있음(doGet initialMenu · boot 화이트리스트)', () =>
    /initialMenu:\s*e\.parameter\.menu/.test(readWT('Code.gs')) && /ALLOWED_INITIAL_MENUS[^\n]*apprAllMenuKeys\(\)/.test(home));
  check('모든 대기함 링크의 menu 키가 허용 목록에 있음', () => {
    const bad = [];
    allMails.forEach(m => hrefs(m.html).forEach(u => { const p = q(u); if (p.menu !== undefined && allowed.indexOf(p.menu) < 0) bad.push(u); }));
    return bad.length === 0 || bad;
  });
  check('이결재 메일의 대기함 링크 = 종류별 4개(결재자 3 + 본인 1)', () => {
    const menus = hrefs(lee1.html).map(u => q(u).menu).filter(Boolean).sort();
    return eq(menus, ['pending_insp_approver', 'pending_prc_approver', 'pending_req_approver', 'pending_req_drafter']);
  });
  check('김기안(구매품의 본인 결재) 대기함 링크 = pending_prc_drafter', () =>
    eq(hrefs(env.to(KIM)[0].html).map(u => q(u).menu).filter(Boolean), ['pending_prc_drafter']));
  check('모든 링크가 웹앱 주소로 시작하고, 문서 링크·대기함 링크 둘 중 하나', () => {
    const bad = [];
    allMails.forEach(m => hrefs(m.html).forEach(u => {
      const p = q(u);
      const ok = u.indexOf(sb.CONFIG.WEBAPP_URL + '?') === 0 && ((p.action === 'view' && p.token && p.docNo) || (p.action === 'insp_view' && p.token) || p.menu);
      if (!ok) bad.push(u);
    }));
    return bad.length === 0 || bad;
  });
  check('링크에 undefined/null/빈 token 없음', () => allMails.every(m => !/undefined|null|token=&/.test(hrefs(m.html).join(' '))) || '깨진 링크');
  env.state.mails = allMails;
})();

// ── [H] 홈 결재 대기함과 일치 ────────────────────────────────────
console.log('\n[H] 홈 결재 대기함과 대상 일치');
(function homeChecks() {
  const sb = env.sb;
  const found = sb._remindCollect_();
  [LEE, KIM, CHOI, PARK, ADMIN].forEach(who => {
    check(NAMES[who] + ': 리마인더 수집 = 홈 myPending + myInspPending', () => {
      env.as(who);
      const h = sb.getHomeDataForClient();
      env.as(ADMIN);
      if (!h.ok) return h.message;
      const homeKeys = (h.myPending || []).map(x => x.token + '|' + x.stageIdx)
        .concat((h.myInspPending || []).map(x => x.token + '|' + (x.stageIdx !== undefined ? x.stageIdx : x.curIdx))).sort();
      const mine = found.items.filter(x => x.email === who).map(x => x.key).sort();
      return eq(mine, homeKeys);
    });
  });
  check('이메일 없는 행은 건너뛰고 anomalies 에 남김', () => found.anomalies.length === 1 && /X-NOEMAIL/.test(found.anomalies[0]) || found.anomalies);
})();

// ── [C] 주기 ─────────────────────────────────────────────────────
console.log('\n[C] 주기');
const stWed = env.remState();
check('상태: 이결재 마지막 발송일 12/16, 4건 1회차, 재상신 건은 최초 발견일만', () =>
  eq([stWed.m, stWed.a[LEE], docsOf(env, 'tok-req|1'), docsOf(env, 'tok-new|1') === undefined, docsOf(env, 'tok-resub|0')],
     ['on', '2026-12-16', { e: LEE, n: 1 }, true, { e: PARK, n: 0, s: '2026-12-16' }]));
check('같은 날 다시 호출 → 0통 (already_ran)', () => { const r = env.run('2026-12-16T11:00:00'); return eq([r.skipped, env.state.mails.length], ['already_ran', 0]); });
check('목요일(12/17): 이결재 간격 1영업일 → 미발송 / 최결재 2영업일 → 1회차', () => {
  const r = env.run('2026-12-17T09:10:00');
  return eq([r.sent, env.state.mails.map(m => m.to), env.state.mails[0] && env.state.mails[0].cc], [1, [CHOI], '']);
});
let fri;
check('금요일(12/18): 이결재 2회차 + 관리자 참조, 12/15 건은 1회차로 합류', () => {
  fri = env.run('2026-12-18T09:40:00');
  const m = env.to(LEE)[0];
  return (m && m.cc === ADMIN && /2회 이상 안내된 건이 있어/.test(m.html) &&
          /TH-AP-26-101[\s\S]*?대기 4영업일[\s\S]*?안내 2회차/.test(m.html) && /TH-AP-26-107[\s\S]*?대기 3영업일[\s\S]*?안내 1회차/.test(m.html) &&
          m.subj === '[결재 리마인더] 결재 대기 5건 — 품의 2 · 구매품의 1 · 검수보고서 1 · 본인 결재 1') || (m && [m.cc, m.subj]);
});
check('금요일: 김기안 2회차 참조 O / 관리자 본인 2회차는 참조 X / 박재상(재상신) 이제 1회차 참조 X / 최결재 미발송', () =>
  eq([env.to(KIM)[0].cc, env.to(ADMIN).filter(m => m.subj.indexOf('[결재 리마인더]') === 0)[0].cc, env.to(PARK)[0].cc, /대기 2영업일/.test(env.to(PARK)[0].html), env.to(CHOI).length],
     [ADMIN, '', '', true, 0]));
check('금요일 2회차 건이 위에 정렬(1회차 건보다 먼저)', () => { const h = env.to(LEE)[0].html; return h.indexOf('TH-AP-26-101') < h.indexOf('TH-AP-26-107'); });
check('토요일(12/19): 휴무 — 시트를 열지 않고 종료', () => {
  const o = env.state.opens; const r = env.run('2026-12-19T09:10:00');
  return eq([r.skipped, env.state.opens - o, env.state.mails.length], ['holiday', 0, 0]);
});
check('월요일(12/21): 이결재 간격 1영업일 → 미발송, 최결재 2영업일 → 2회차 참조', () => {
  const r = env.run('2026-12-21T09:10:00');
  return eq([env.to(LEE).length, env.to(CHOI).length && env.to(CHOI)[0].cc], [0, ADMIN]);
});
check('결재 처리된 건은 다음 실행에서 빠지고 기록도 지워짐', () => {
  const C = env.sb.COL, row = env.main().rows.find(r => r[C.TOKEN] === 'tok-req');
  row[env.sb.reqApprCol(1, 3)] = '승인'; row[C.APPR_IDX] = 2; row[C.STATUS] = '최종승인';
  env.run('2026-12-22T09:10:00');
  const m = env.to(LEE)[0];
  return (m && m.html.indexOf('TH-AP-26-101') < 0 && docsOf(env, 'tok-req|1') === undefined && /안내 3회차/.test(m.html)) || (m && m.subj);
});
check('결재자 교체(이결재 → 최결재): 새 결재자는 회차가 1부터, 그 건 때문에 참조가 붙지 않음', () => {
  const C = env.sb.COL, row = env.main().rows.find(r => r[C.TOKEN] === 'tok-prc');
  row[env.sb.reqApprCol(1, 1)] = '최결재'; row[env.sb.reqApprCol(1, 2)] = CHOI;
  // 최결재의 기존 건(TH-AP-26-108)을 결재 처리해 교체 건만 남긴다
  const r2 = env.main().rows.find(r => r[C.TOKEN] === 'tok-choi'); r2[env.sb.reqApprCol(1, 3)] = '승인'; r2[C.APPR_IDX] = 2; r2[C.STATUS] = '최종승인';
  env.run('2026-12-23T09:10:00');
  const m = env.to(CHOI)[0];
  return (m && m.cc === '' && /TO-PO-26-401[\s\S]*?안내 1회차/.test(m.html)) || (m ? [m.cc, m.subj] : '메일 없음');
});
check('성탄절(12/25 금): 공휴일 — 미실행', () => eq(env.run('2026-12-25T09:10:00').skipped, 'holiday'));
check('영업일 계산: 12/24(목)→12/28(월) = 1, 12/14(월)→12/16(수) = 2, 금→월 = 1, 같은 날 = 0', () => {
  const sb = env.sb, h = sb._remindHolidaySet_({ getProperty: () => '' });
  return eq([sb._remindBizDaysBetween_('2026-12-24', '2026-12-28', h), sb._remindBizDaysBetween_('2026-12-14', '2026-12-16', h),
             sb._remindBizDaysBetween_('2026-12-18', '2026-12-21', h), sb._remindBizDaysBetween_('2026-12-16', '2026-12-16', h)], [1, 2, 1, 0]);
});
check('임시공휴일(REMIND_HOLIDAYS 속성) 반영', () => {
  env.state.props.set('REMIND_HOLIDAYS', '2026-12-28, 2026-12-29');
  const r = env.run('2026-12-28T09:10:00'); env.state.props.delete('REMIND_HOLIDAYS');
  return eq(r.skipped, 'holiday');
});
check('공휴일 목록: 전부 평일이고 중복 없음, 2027 노동절·제헌절 대체공휴일(5/3·7/19)과 2028 총선일 포함', () => {
  const sb = env.sb, list = sb.REMIND_HOLIDAYS, h = sb._remindHolidaySet_({ getProperty: () => '' });
  const weekend = list.filter(d => { const w = new RealDate(d + 'T00:00:00Z').getUTCDay(); return w === 0 || w === 6; });
  const need = ['2027-05-03', '2027-07-19', '2028-04-12', '2028-10-05'].filter(d => sb._remindIsBizDay_(d, h));
  return (weekend.length === 0 && new Set(list).size === list.length && need.length === 0) || { weekend, need };
});
check('한국 날짜 경계: UTC 로는 전날인 08:59 KST 도 오늘로 계산', () => eq(env.sb._remindYmdOfMs_(kst('2026-12-16T08:59:00')), '2026-12-16'));

// ── [M] 모드·방어 ────────────────────────────────────────────────
console.log('\n[M] 모드·방어');
check('오전 8시 전 호출 거부', () => eq(env.run('2026-12-29T07:30:00').skipped, 'too_early'));
check('남은 메일 한도 부족 → 건너뜀(날짜 표식도 남기지 않음)', () => {
  env.state.quota = 5; const r = env.run('2026-12-29T09:10:00'); env.state.quota = 1000;
  return eq([r.skipped, String(env.state.props.get('REMIND_LAST_RUN')).indexOf('2026-12-29')], ['low_quota', -1]);
});
check('REMIND_MODE=off → 아무것도 안 함', () => {
  env.state.props.set('REMIND_MODE', 'off'); const o = env.state.opens; const r = env.run('2026-12-29T09:10:00'); env.state.props.set('REMIND_MODE', 'on');
  return eq([r.skipped, env.state.opens - o], ['off', 0]);
});
check('발송 실패: 실패 집계 + 관리자 알림 1회, 같은 날 재실행해도 재발송 없음', () => {
  env.state.adminErrors = []; env.state.gmailFail = 9999;
  const r = env.run('2026-12-29T09:10:00'); env.state.gmailFail = 0;
  const r2 = env.run('2026-12-29T09:30:00');
  return (r.failed > 0 && r.sent === 0 && env.state.adminErrors.length === 1 && r2.skipped === 'already_ran' && env.state.mails.length === 0) || [r, env.state.adminErrors.length, r2.skipped];
});

console.log('\n[D] 시험 운영(dry)');
const dry = seed(makeEnv());
dry.state.props.delete('REMIND_MODE');   // 값이 없으면 dry
const dBefore = snap(dry);
const rd = dry.run('2026-12-16T09:20:00');
check('기본 모드 = dry, 3통 모두 관리자에게만, 참조 없음', () => eq([rd.mode, dry.state.mails.map(m => m.to + '/' + m.cc)], ['dry', [ADMIN + '/', ADMIN + '/', ADMIN + '/']]));
check('제목에 [시험], 본문에 원래 수신자 표시', () => dry.state.mails.every(m => m.subj.indexOf('[시험] [결재 리마인더]') === 0) && dry.state.mails.some(m => m.html.indexOf('실제로는 ' + LEE + ' 에게') > 0));
check('dry 에서도 시트 불변·락 0회', () => snap(dry) === dBefore && dry.state.locks === 0);
check('dry 금요일: 2회차 메일에 "참조 예정" 표시, 실제 참조는 없음', () => {
  dry.run('2026-12-18T09:20:00');
  const m = dry.state.mails.find(x => x.html.indexOf('실제로는 ' + LEE) > 0);
  return (m && m.cc === '' && m.html.indexOf('(참조: ' + ADMIN + ')') > 0) || (m && m.cc);
});
check('on 으로 전환하면 dry 기록을 버리고 1회차부터', () => {
  dry.state.props.set('REMIND_MODE', 'on');
  dry.run('2026-12-21T09:20:00');
  const m = dry.to(LEE)[0];
  return (m && m.cc === '' && !/안내 [2-9]회차/.test(m.html) && dry.remState().m === 'on') || (m ? m.cc : '메일 없음');
});

console.log('\n[T] 트리거·운영 도구');
const t = seed(makeEnv());
t.state.triggers.push({ h: 'processQueueTrigger', getHandlerFunction: () => 'processQueueTrigger' });
check('설치: 일 1회 9시, 큐 트리거는 그대로', () => {
  t.sb.installReminderTrigger(); t.sb.installReminderTrigger();   // 두 번 해도 1개
  const mine = t.state.triggers.filter(x => x.h === 'runApprovalReminder');
  return eq([mine.length, mine[0].days, mine[0].hour, t.state.triggers.filter(x => x.h === 'processQueueTrigger').length, t.state.deleted], [1, 1, 9, 1, ['runApprovalReminder']]);
});
check('제거: 자기 트리거만', () => { t.sb.uninstallReminderTrigger(); return eq(t.state.triggers.map(x => x.h), ['processQueueTrigger']); });
check('기존 큐 트리거 설치 함수가 리마인더 트리거를 지우지 않음', () => {
  t.sb.installReminderTrigger(); t.sb.installQueueTrigger();
  return eq(t.state.triggers.map(x => x.h).sort(), ['processQueueTrigger', 'runApprovalReminder']);
});
check('비관리자는 설치·제거·점검·미리보기 불가', () => {
  t.as(LEE);
  const res = ['installReminderTrigger', 'uninstallReminderTrigger', 'reminderStatus', 'reminderPreview'].map(f => { try { t.sb[f](); return 'ran'; } catch (e) { return 'denied'; } });
  t.as(ADMIN);
  return eq(res, ['denied', 'denied', 'denied', 'denied']);
});
check('reminderStatus: 보내지 않고 쓰지 않음', () => {
  CLOCK.now = kst('2026-12-16T09:20:00');
  const p = JSON.stringify(Array.from(t.state.props)); t.state.mails = [];
  const s = t.sb.reminderStatus();
  return (t.state.mails.length === 0 && JSON.stringify(Array.from(t.state.props)) === p && s.wouldSendToday.length === 3 && s.triggers === 1) || s;
});
check('reminderPreview: 관리자에게만, [미리보기], 상태·날짜 표식 기록 없음, 최대 5통', () => {
  t.state.mails = [];
  const r = t.sb.reminderPreview();
  return (r.sent === 5 && t.state.mails.every(m => m.to === ADMIN && m.cc === '' && m.subj.indexOf('[미리보기] ') === 0) &&
          !t.state.props.has('REMIND_STATE') && !t.state.props.has('REMIND_LAST_RUN')) || [r, Array.from(t.state.props.keys())];
});
check('상태가 길면 나눠 저장하고 그대로 복원', () => {
  const sb = t.sb, big = { v: 1, m: 'on', a: { 'a@inlct.com': '2026-12-16' }, d: {} };
  for (let i = 0; i < 300; i++) big.d['00000000-0000-0000-0000-' + String(i).padStart(12, '0') + '|1'] = { e: 'someone@inlct.com', n: 2 };
  const P = sb.PropertiesService.getScriptProperties();
  const ok = sb._remindSaveState_(P, big);
  const back = sb._remindLoadState_(P, 'on');
  const chunked = String(t.state.props.get('REMIND_STATE')).charAt(0) === '#';
  sb._remindSaveState_(P, { v: 1, m: 'on', a: {}, d: {} });
  const leftovers = Array.from(t.state.props.keys()).filter(k => /^REMIND_STATE_/.test(k));
  return (ok && chunked && JSON.stringify(back) === JSON.stringify(big) && leftovers.length === 0 &&
          Array.from(t.state.props.values()).every(v => v.length <= 9000)) || [ok, chunked, leftovers];
});
check('속성 키가 기존 버퍼 접두사와 겹치지 않음', () => {
  const src = readWT('REMINDER.gs');
  return !/['"](MAIL_BUF_|AUDIT_BUF_)/.test(src) && !/deleteAllProperties|LockService|withLock\(/.test(src.replace(/\/\/[^\n]*/g, ''));
});

// ── [R] 코드 리뷰 반영분 ─────────────────────────────────────────
console.log('\n[R] 코드 리뷰 반영분');
(function reviewFixes() {
  const mk = () => { const e = seed(makeEnv()); CLOCK.now = kst('2026-12-16T09:20:00'); return e; };
  check('비관리자가 runApprovalReminder 를 직접 호출 → 거부, 메일·표식·시트 열기 없음', () => {
    const e = mk(); const o = e.state.opens; e.state.active = LEE;
    const r = e.sb.runApprovalReminder();
    return eq([r.skipped, e.state.mails.length, e.state.props.has('REMIND_LAST_RUN'), e.state.opens - o], ['denied', 0, false, 0]);
  });
  check('신원이 비어 있는 실행(트리거)은 통과', () => {
    const e = mk(); e.state.active = '';
    const r = e.sb.runApprovalReminder();
    return eq([r.skipped, r.sent], ['', 3]);
  });
  check("REMIND_MODE 에 공백·대문자(' ON ')가 섞여도 on 으로 인식", () => {
    const e = mk(); e.state.props.set('REMIND_MODE', ' ON ');
    const r = e.run('2026-12-16T09:20:00');
    return eq([r.mode, e.to(LEE).length], ['on', 1]);
  });
  check('알 수 없는 모드 값은 off', () => { const e = mk(); e.state.props.set('REMIND_MODE', 'yes'); return eq(e.run('2026-12-16T09:20:00').skipped, 'off'); });
  check('메일 한도 상한: 남은 한도 32 → 2통만 발송, 1명은 기록 없이 이월 + 관리자 알림', () => {
    const e = mk(); e.state.quota = 32;
    const r = e.run('2026-12-16T09:20:00');
    const sentTo = e.state.mails.map(m => m.to), st = e.remState();
    const left = [LEE, KIM, ADMIN].filter(x => sentTo.indexOf(x) < 0);
    if (!(r.sent === 2 && r.deferred === 1 && left.length === 1 && st.a[left[0]] === undefined && e.state.adminErrors.length === 1)) return [r, left, st.a];
    // 이월된 결재자는 다음 영업일에 1회차로 받는다
    e.state.quota = 1000; e.run('2026-12-17T09:20:00');
    const m = e.to(left[0])[0];
    return (m && !/안내 [2-9]회차/.test(m.html)) || '이월분이 다음 날 발송되지 않음';
  });
  check('시트 읽기 실패 → 표식을 되돌리고 관리자 알림, 발송 없음. 같은 날 다시 실행하면 정상 발송', () => {
    const e = mk(); const orig = e.sb._remindCollect_;
    e.sb._remindCollect_ = () => { throw new Error('시트 읽기 장애'); };
    const r = e.run('2026-12-16T09:20:00'); e.sb._remindCollect_ = orig;
    const mid = [r.ok, e.state.mails.length, e.state.props.has('REMIND_LAST_RUN'), e.state.adminErrors.length];
    const again = e.run('2026-12-16T09:40:00');
    return eq([mid, again.sent], [[false, 0, false, 1], 3]);
  });
  const big = n => { const o = { v: 1, m: 'on', a: { 'a@inlct.com': '2026-12-1' + n }, d: {} }; for (let i = 0; i < 300; i++) o.d['00000000-0000-0000-0000-' + String(i).padStart(12, '0') + '|1'] = { e: 'someone@inlct.com', n }; return o; };
  check('상태 조각 쓰기 도중 실패 → 직전 상태가 그대로 읽힘(메인 키는 마지막에 바뀐다)', () => {
    const e = mk(), sb = e.sb, P = sb.PropertiesService.getScriptProperties();
    sb._remindSaveState_(P, big(1));
    let calls = 0; const realSet = P.setProperty;
    P.setProperty = (k, v) => { if (++calls === 2) throw new Error('쓰기 장애'); return realSet(k, v); };
    let threw = false; try { sb._remindSaveState_(P, big(2)); } catch (_) { threw = true; }
    P.setProperty = realSet;
    const back = sb._remindLoadState_(P, 'on');
    if (!(threw && !back.corrupt && JSON.stringify(back) === JSON.stringify(big(1)))) return [threw, back.corrupt, back.a];
    sb._remindSaveState_(P, big(3));   // 이후 정상 저장도 그대로 동작
    return JSON.stringify(sb._remindLoadState_(P, 'on')) === JSON.stringify(big(3)) || '재저장 실패';
  });
  check('깨진 상태 → 빈 상태로 진행하되 관리자에게 알림', () => {
    const e = mk(); e.state.props.set('REMIND_STATE', '#3:A');   // 조각 없음
    const r = e.run('2026-12-16T09:20:00');
    return (r.sent === 3 && e.state.adminErrors.some(x => /저장된 상태를 읽지 못해/.test(x))) || [r, e.state.adminErrors];
  });
  check('모드 전환으로 인한 초기화는 "깨짐"으로 알리지 않음', () => {
    const e = mk(); e.state.props.set('REMIND_STATE', JSON.stringify({ v: 1, m: 'dry', a: {}, d: {} }));
    e.run('2026-12-16T09:20:00');
    return eq(e.state.adminErrors.length, 0);
  });
  check('상태가 6조각을 넘으면 회차는 버리되 발송일·재상신 최초 발견일은 남김', () => {
    const e = mk(), sb = e.sb, P = sb.PropertiesService.getScriptProperties();
    const huge = { v: 1, m: 'on', a: { 'a@inlct.com': '2026-12-16' }, d: { 'keep|0': { e: 'p@inlct.com', n: 0, s: '2026-12-10' } } };
    for (let i = 0; i < 900; i++) huge.d['00000000-0000-0000-0000-' + String(i).padStart(12, '0') + '|1'] = { e: 'someone@inlct.com', n: 2 };
    const complete = sb._remindSaveState_(P, huge), back = sb._remindLoadState_(P, 'on');
    return eq([complete, back.a, back.d], [false, huge.a, { 'keep|0': { e: 'p@inlct.com', n: 0, s: '2026-12-10' } }]);
  });
  check('재상신 건이 1단계 이상인데 이전 처리일이 비어 있으면 옛 제출 시각을 쓰지 않음(최초 발견일 기준)', () => {
    const e = mk(), C = e.sb.COL, row = e.main().rows.find(r => r[C.TOKEN] === 'tok-choi');
    row[C.RESUB_COUNT] = 1; row[e.sb.reqApprCol(0, 4)] = ''; row[C.SUBMIT_AT] = D('2026-11-01T09:00:00');
    const it = e.sb._remindCollect_().items.find(x => x.token === 'tok-choi');
    e.run('2026-12-16T09:20:00');
    return eq([it.needsSeen, it.startYmd, e.to(CHOI).length], [true, '', 0]);
  });
})();

console.log('\n════════════════════════════════════════');
console.log('통과 ' + pass + ' / 실패 ' + fail);
if (fail) { console.log('실패 항목:\n - ' + failures.join('\n - ')); process.exit(1); }
