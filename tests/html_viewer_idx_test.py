"""
화면(HTML) 검증 — 품의 뷰어(Procurement_Viewer.html)의 승인·반려 버튼 표시 (2026-12-15)
(memory: html-ui-playwright-harness, approval-reminder)

문제: 뷰어가 URL 의 idx 를 초기값으로 쓰고, 서버가 myApproverIdx = -1(결재선에 없는 사람)을 줘도 지우지 않았다.
      → idx 가 붙은 결재요청 메일 링크를 결재자가 아닌 사람이 열면 승인·반려 버튼이 보였다.
수정: 서버 판정을 -1 까지 그대로 받는다.

방식: 이전 코드(BASE_REF, 기본 23cc6b7 = 수정 직전)와 작업 트리의 같은 화면을 같은 서버 응답으로 띄운다.
  ① 실제 결재자: 두 버전의 화면·버튼·서버로 가는 결재 페이로드가 같아야 한다(회귀 없음).
  ② 결재자가 아닌 사람: 이전 코드는 버튼이 보이고(문제 재현), 수정본은 보이지 않아야 한다.

픽스처: 서버 하네스가 실제 getRequisitionForViewer 로 만든 응답
  DUMP_FIXTURES=<경로> node tests/reminder_test.js
실행:
  insp-renderer/.venv/Scripts/python.exe tests/html_viewer_idx_test.py <fixtures.json>
"""
import json
import os
import pathlib
import re
import subprocess
import sys

from playwright.sync_api import sync_playwright

SRC = pathlib.Path(__file__).resolve().parent.parent
FIX = json.loads(pathlib.Path(sys.argv[1]).read_text(encoding='utf-8'))
BASE_REF = os.environ.get('BASE_REF', '23cc6b7')
BASE = 'http://t.local'
WEBAPP = BASE + '/exec'
NAME = 'Procurement_Viewer.html'

passed, failed, failures = 0, 0, []


def check(name, cond, detail=''):
    global passed, failed
    if cond is True:
        passed += 1
        print('  ✓ ' + name)
    else:
        failed += 1
        failures.append(name)
        print('  ✗ ' + name + ('  → ' + str(detail)[:600] if detail != '' else ''))


def source(rev):
    if rev == 'NEW':
        return (SRC / NAME).read_text(encoding='utf-8')
    return subprocess.run(['git', 'show', BASE_REF + ':' + NAME], cwd=SRC, capture_output=True,
                          encoding='utf-8', check=True).stdout


STUB = """<script>
window.__calls = []; window.__resp = %s;
(function () {
  function runner(succ, fail) {
    return new Proxy({}, { get: function (_, prop) {
      if (prop === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (prop === 'withFailureHandler') return function (f) { return runner(succ, f); };
      if (prop === 'withUserObject') return function () { return runner(succ, fail); };
      return function () {
        var args = Array.prototype.slice.call(arguments);
        window.__calls.push({ fn: prop, args: JSON.parse(JSON.stringify(args)) });
        var r = window.__resp[prop];
        setTimeout(function () {
          if (!r) return;
          var v = JSON.parse(JSON.stringify(r.value));
          if (r.mode === 'fail') { if (fail) fail(v); } else { if (succ) succ(v); }
        }, 0);
      };
    } });
  }
  window.google = { script: { run: runner(null, null) } };
})();
</script>"""


class Page:
    def __init__(self, browser, rev, idx, resp):
        self.ctx = browser.new_context(viewport={'width': 1400, 'height': 1000})
        self.page = self.ctx.new_page()
        self.page.set_default_timeout(8000)
        self.dialogs, self.errors = [], []
        self.page.on('dialog', lambda d: (self.dialogs.append(d.type + ':' + d.message), d.dismiss()))
        self.page.on('pageerror', lambda e: self.errors.append(str(e)))
        # doGet 과 같은 규칙: idx 가 없으면 approverIndex 는 빈 문자열
        tvars = {'token': 'tok-any', 'decision': '', 'approverIndex': '' if idx is None else str(idx), 'webappUrl': WEBAPP}
        html = re.sub(r'<\?!?=\s*(\w+)\s*\?>', lambda m: str(tvars.get(m.group(1), '')), source(rev))
        html = html.replace('<head>', '<head>' + (STUB % json.dumps({'getRequisitionForViewer': {'mode': 'ok', 'value': resp}}, ensure_ascii=False)), 1)

        def handler(route):
            if route.request.url.startswith(BASE + '/page'):
                route.fulfill(status=200, content_type='text/html; charset=utf-8', body=html)
            else:
                route.fulfill(status=200, content_type='text/html; charset=utf-8', body='<html><body>NAV</body></html>')
        self.page.route(BASE + '/**', handler)
        self.page.goto(BASE + '/page')
        self.page.wait_for_function("document.getElementById('action-bar') && document.getElementById('action-bar').style.display === 'flex'")

    def shown(self, sel):
        return self.page.evaluate("s => { const e = document.querySelector(s); return !!e && getComputedStyle(e).display !== 'none'; }", sel)

    def buttons(self):
        return [self.shown('#approve-btn'), self.shown('#reject-btn')]

    def notice(self):
        return self.page.evaluate("() => { const e = document.getElementById('info-notice'); return (e && getComputedStyle(e).display !== 'none') ? e.textContent.trim() : ''; }")

    def doc_html(self):
        return self.page.evaluate("() => document.getElementById('doc-wrap').innerHTML")

    def calls(self, fn):
        return [c for c in self.page.evaluate('window.__calls') if c['fn'] == fn]

    def close(self):
        self.ctx.close()


# (설명, 픽스처 키, URL idx, 이전 코드 버튼, 수정본 버튼)
CASES = [
    ('실제 결재자 · 결재요청 메일 링크(idx=1)',            'approver',      1,    True,  True),
    ('실제 결재자 · 홈/리마인더 링크(idx 없음)',           'approverNoIdx', None, True,  True),
    ('실제 결재자 · idx 가 어긋난 링크(idx=0)',            'approverWrong', 0,    True,  True),
    ('본인 결재(0단계) 기안자 · idx=0',                    'selfDrafter',   0,    True,  True),
    ('결재선에 없는 사람 · 결재요청 메일 링크(idx=1)',      'outsider',      1,    True,  False),   # ← 문제였던 경우
    ('결재선에 없는 사람 · 본인 결재 문서 링크(idx=0)',     'selfOutsider',  0,    True,  False),   # ← 문제였던 경우
    ('결재선에 없는 사람 · 홈/리마인더 링크(idx 없음)',     'outsiderNoIdx', None, False, False),
    ('앞 단계 승인 완료자 · idx=1',                        'prevStage',     1,    False, False),
    ('다음 단계 결재자(아직 차례 아님) · idx=0',            'selfNext',      0,    False, False),
    ('구매품의(PRC) · 실제 결재자 · idx=1',                 'prcApprover',   1,    True,  True),
    ('구매품의(PRC) · 결재선에 없는 사람 · idx=1',          'prcOutsider',   1,    True,  False),
]

with sync_playwright() as pw:
    browser = pw.chromium.launch()
    print('\n[1] 승인·반려 버튼 표시 — 이전 코드(' + BASE_REF + ') 대 수정본')
    for name, key, idx, want_old, want_new in CASES:
        old, new = Page(browser, 'BASE', idx, FIX[key]), Page(browser, 'NEW', idx, FIX[key])
        ob, nb = old.buttons(), new.buttons()
        check(name + ' — 이전 코드: ' + ('보임' if want_old else '안 보임'), ob == [want_old, want_old], ob)
        check(name + ' — 수정본: ' + ('보임' if want_new else '안 보임'), nb == [want_new, want_new], nb)
        if want_old == want_new:
            check(name + ' — 화면(본문·결재 현황·안내문)이 이전 코드와 같음',
                  old.doc_html() == new.doc_html() and old.notice() == new.notice(), [old.notice(), new.notice()])
        check(name + ' — 화면 오류·브라우저 대화상자 없음', new.errors == [] and new.dialogs == [], [new.errors, new.dialogs])
        old.close(); new.close()

    print('\n[2] 실제 결재자의 결재 요청이 이전 코드와 같은 내용으로 서버에 간다')
    for key, idx in [('approver', 1), ('approverNoIdx', None), ('approverWrong', 0), ('selfDrafter', 0)]:
        sent = []
        for rev in ('BASE', 'NEW'):
            p = Page(browser, rev, idx, FIX[key])
            p.page.evaluate("window.__resp.processDecisionFromClient = { mode: 'ok', value: { ok: true } }")
            p.page.click('#approve-btn')
            p.page.fill('#pm-reason', '확인했습니다')
            p.page.click('#pm-ok-btn')
            p.page.wait_for_function("window.__calls.filter(c => c.fn === 'processDecisionFromClient').length >= 1")
            sent.append(p.calls('processDecisionFromClient')[0]['args'])
            p.close()
        check(key + ' — 승인 페이로드 동일', sent[0] == sent[1], sent)
        check(key + ' — idx 는 서버가 판정한 단계', sent[1][0]['idx'] == FIX[key]['data']['myApproverIdx'], sent[1])

    print('\n[3] 결재선에 없는 사람에게는 누를 버튼 자체가 없다(수정본)')
    p = Page(browser, 'NEW', 1, FIX['outsider'])
    check('승인·반려 버튼이 화면에 보이지 않음', p.buttons() == [False, False], p.buttons())
    check('문서 본문·결재 현황은 그대로 열람 가능', 'TH-AP-26-101' in p.doc_html() and '이결재' in p.doc_html())
    check('서버로 결재 요청이 나가지 않음', p.calls('processDecisionFromClient') == [])
    p.close()
    browser.close()

print('\n' + '=' * 40)
print('통과 %d / 실패 %d   (기준 %s)' % (passed, failed, BASE_REF))
if failed:
    print('실패 항목:\n - ' + '\n - '.join(failures))
    sys.exit(1)
