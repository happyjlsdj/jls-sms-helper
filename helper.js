/* JLS 단어시험/과제 문자 도우미
   - iMS Teacher(반출석/반수업/반과제 등)에서 실행: 그 반 명단으로 점수를 입력하고 [iMS 문자창 열기]로 넘깁니다.
   - iMS 문자메시지 > 보내기 화면에서 실행: 반을 고르면 명단이 뜨고, iMS Teacher에서 입력한 내용을 불러와 발송합니다.
   - 과제등급, 미완료과제, 시험 점수를 입력하면 엑셀 매크로(CreateMessageSheet)와 같은 규칙으로 문자가 만들어집니다.
   - 전체 문자를 확인한 뒤 [발송]을 누르면 학생마다 각자의 문자가 한 명씩 발송됩니다.
   - 입력 내용과 시험 설정은 이 컴퓨터의 브라우저에 저장됩니다.
   - 채점도우미 연동 비밀번호는 행정실에서 받아 PC마다 처음 한 번 넣습니다(이 컴퓨터 크롬에 저장).
   - [채점 결과 불러오기]: 채점도우미(행정실 AI 채점)에서 오늘 이 반(iMS 반 이름 끝 3F-1)의 승인된 단어시험 점수를 받아 시험1 칸에 넣습니다. 반을 열면 반 이름·명단·선생님을 채점도우미에 알립니다.
   - [내신] 탭: 구글 시트(만점표·학교표)를 읽어 학생마다 시험범위 단원별 점수를 입력하고 내신 문구로 문자를 만듭니다. 저장 공간(jlsNs:)은 일반 탭과 따로입니다.
   주의: 북마클릿으로 변환되므로 한 줄 주석은 쓰지 않습니다. */
(function () {
  var VER = 'v12.18l';
  if (window.__smsHelper) {
    var old = window.__smsHelper;
    if (old.ver === VER || old.busy && old.busy()) { old.show(); return; }
    if (old.close) { old.close(); }
    else { alert('도우미 새 버전(' + VER + ')이 있습니다. 열려 있는 도우미 창의 ✕를 눌러 닫은 뒤 북마크를 다시 눌러 주세요. (이번 한 번만)'); old.show(); return; }
  }
  var IMS = 'https://ims.gojls.com', IMST = 'https://imst.gojls.com';
  /* 채점도우미 서버 주소. 이 컴퓨터에서만 바꾸려면 localStorage jlsCjUrl */
  var CJ_URL = 'https://chaejeom-doumi.chaejeom-doumi.workers.dev';
  var CJ = String((function () { try { return localStorage.getItem('jlsCjUrl') || CJ_URL; } catch (e) { return CJ_URL; } })() || '').replace(/\/+$/, '');
  var MODE = location.origin === IMS ? 'ims' : (location.origin === IMST ? 'imst' : '');
  if (!MODE) { alert('iMS Teacher(반출석 등) 또는 iMS 문자메시지 화면에서 실행해 주세요.'); return; }

  /* 같은 화면이 여러 번 열려 있으면(문자 보내기 탭을 두 번 연 경우 등) 지금 보이는 것을 고릅니다. */
  var Q = function (s) {
    if (!(window.Ext && Ext.ComponentQuery)) { return null; }
    var a = Ext.ComponentQuery.query(s);
    for (var i = 0; i < a.length; i++) { try { if (!a[i].isDestroyed && a[i].isVisible && a[i].isVisible(true)) { return a[i]; } } catch (e) {} }
    return a[a.length - 1] || null;
  };
  var getGrid = function () { return Q('grid[itemId=msg002_01_grid]'); };
  var getCtrl = function () { var g = getGrid(); return g && g.lookupController(); };
  var getSmsTa = function () { return Q('textarea[itemId=msg002_01_smsMsg]'); };
  if (MODE === 'ims' && (!getGrid() || !getSmsTa())) { alert('iMS에서는 문자메시지 > [보내기] 화면을 연 다음 실행해 주세요.'); return; }
  if (MODE === 'imst' && !window.common_ajax) { alert('iMS Teacher 화면이 다 열린 다음 다시 실행해 주세요.'); return; }
  /* 사용 지점 제한: 지점 이름에 '동작'이 들어 있는 지점만 (예: 동작어학CHESS관, 동작어학ACE관).
     iMS: 위쪽 지점 선택 칸(combobox itemId=dept)의 지점 이름(deptNm) 목록, 없으면 다른 목록의 deptNm·'…관' 글자.
     iMS Teacher: 선생님 선택 칸(#select_teacher) '동작어학ACE관 Alice', 없으면 지점 선택 칸(#select_branch), 없으면 화면의 다른 선택 칸 글자 중 '…관'.
     지점 이름을 하나도 못 읽으면 막지 않습니다(일부 PC·계정은 선택 칸이 없음). */
  var deptBlocked = (function () {
    var main = [], extra = [], isBr = function (t) { return /관(\s|$)/.test(t); };
    try {
      if (MODE === 'ims') {
        var dc = Q('combobox[itemId=dept]');
        if (dc && dc.getStore()) { dc.getStore().getRange().forEach(function (r) { var n = String(r.get('deptNm') || '').trim(); if (n) { main.push(n); } }); }
        if (!main.length && window.Ext) {
          Ext.ComponentQuery.query('combobox').forEach(function (c) { var t = String(c.getRawValue ? c.getRawValue() : '').trim(); if (isBr(t)) { extra.push(t); } });
          if (Ext.data && Ext.data.StoreManager) { Ext.data.StoreManager.each(function (st) { try { st.getRange().slice(0, 50).forEach(function (r) { var n = r.get && r.get('deptNm'); if (n) { extra.push(String(n)); } }); } catch (e) {} }); }
        }
      } else {
        var st = document.getElementById('select_teacher'), me = String(window.param_sel_emp_seq || ''), all = [], mine = [];
        if (st) { Array.prototype.forEach.call(st.options, function (o) { if (!o.value) { return; } all.push(o.text); if (me && o.value.split('|')[1] === me) { mine.push(o.text); } }); }
        main = mine.length ? mine : all;
        var sb = document.getElementById('select_branch');
        if (!main.length && sb) { Array.prototype.forEach.call(sb.options, function (o) { if (o.value) { main.push(o.text); } }); }
      }
      if (!main.length) { Array.prototype.forEach.call(document.querySelectorAll('select option, .select2-selection__rendered'), function (e) { var t = String(e.textContent || '').trim(); if (isBr(t)) { extra.push(t); } }); }
    } catch (e) {}
    if (main.length) { return main.some(function (d) { return d.indexOf('동작') < 0; }); }
    return extra.length > 0 && !extra.some(function (d) { return d.indexOf('동작') >= 0; });
  })();
  if (deptBlocked) { alert('문자도우미는 동작 지점에서만 사용할 수 있어요.'); return; }

  var DEF = {
    A: '[JLS_①] ⓐ ② 과제 및 성취도 결과입니다.\n\n[과제] : 오늘 모든 과제가 완벽하게 완료되어 과제점수 A++입니다. 칭찬 듬~뿍 해주세요^^\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n모두 통과입니다! 많이 칭찬해주세요^^',
    B: '[JLS_①] ⓐ ② 과제 및 성취도 결과입니다.\n\n[과제] : 오늘 모든 과제가 완벽하게 완료되어 과제점수 A++입니다. 칭찬 듬~뿍 해주세요^^\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n⑪ 미통과로 남아서 추가학습 후 재시험보고 하원할 예정입니다. 바로 하원해야 하는 경우는 학원으로 연락부탁드립니다.',
    C: '[JLS_①] ⓐ ② 과제 및 성취도 결과입니다.\n\n[과제] : 오늘 다른 과제는 모두 완료되었는데 [⑫] 과제가 완료되지 않아 과제점수 ⑬입니다. 오늘 완료되지 않은 과제는 다음시간까지 완료해 오기로 했습니다. 다음시간에 다시 한 번 확인하겠습니다.\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n⑪ 미통과로 남아서 추가학습 후 재시험보고 하원할 예정입니다. 바로 하원해야하는 경우는 학원으로 연락부탁드립니다.',
    D: '[JLS_①] ⓐ ② 과제 및 성취도 결과입니다.\n\n[과제] : 오늘 다른 과제는 모두 완료되었는데 [⑫] 과제가 완료되지 않아 과제점수 ⑬입니다. 오늘 완료되지 않은 과제는 다음시간까지 완료해 오기로 했습니다. 다음시간에 다시 한 번 확인하겠습니다.\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n모두 통과입니다! 많이 칭찬해주세요^^',
    E: '[JLS_①] ⓐ ② 오늘 모든 과제가 완벽하게 완료되어 과제점수 A++입니다. 칭찬 듬~뿍 해주세요^^',
    F: '[JLS_①] ⓐ ② 오늘 다른 과제는 모두 완료되었는데 [⑫] 과제가 완료되지 않아 과제점수 ⑬입니다. 오늘 완료되지 않은 과제는 다음시간까지 완료해 오기로 했습니다. 다음시간에 다시 한 번 확인하겠습니다.',
    G: '[JLS_①] ⓐ ② 성취도 결과입니다.\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n오늘 오답 설명까지 마무리 했습니다. 감사합니다:)',
    H: '[JLS_①] ⓐ ② 성취도 결과입니다.\n\n[③] : [점수: ④점]/[평균: ⑤점]/[만점: ⑥점]\n[⑦] : [점수: ⑧점]/[평균: ⑨점]/[만점: ⑩점]\n\n오늘 오답 설명까지 마무리 했습니다. 감사합니다:)'
  };
  var TPL_LABEL = { A: '과제(o), 시험(o)', B: '과제(o), 시험(x)', C: '과제(x), 시험(x)', D: '과제(x), 시험(o)', E: '단어시험없는날 - 과제(o)', F: '단어시험없는날 - 과제(x)', G: '숙제없는날 - 시험(o)', H: '숙제없는날 - 시험(x)' };
  var ITEMS = ['단어', '영영풀이', '예문', '문법', '대화문', '본문', '기타지문', '모어리딩', '직접입력'], ITEM_SH = ['단어', '영영', '예문', '문법', '대화문', '본문', '기타', '모어', '직접'];
  var SHEET_ID = '1tgmZpIiFNYb7wfe5VtaXq-8xheOYqtJIbS-wgxV2oIo', MJ_GID = '2093075466';
  function isOff(v) { var s = String(v === undefined || v === null ? '' : v).trim(); return /^[-–—]+$/.test(s) || /^[xX×]$/.test(s) || s === '없음' || (s !== '' && !isNaN(parseFloat(s)) && parseFloat(s) === 0); }
  function csvTable(t) {
    var rows = [], row = [], f = '', q = false, i, ch;
    for (i = 0; i < t.length; i++) {
      ch = t.charAt(i);
      if (q) { if (ch === '"') { if (t.charAt(i + 1) === '"') { f += '"'; i++; } else { q = false; } } else { f += ch; } }
      else if (ch === '"') { q = true; }
      else if (ch === ',') { row.push(f); f = ''; }
      else if (ch === '\n') { row.push(f); rows.push(row); row = []; f = ''; }
      else if (ch !== '\r') { f += ch; }
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    var h = -1;
    rows.forEach(function (r, j) { if (h < 0) { var s = r.map(function (x) { return x.replace(/\s+/g, ''); }); if (s.indexOf('학년') >= 0 && s.indexOf('출판사') >= 0) { h = j; } } });
    if (h < 0) { return null; }
    return { cols: rows[h].map(function (l) { return { label: l }; }), rows: rows.slice(h + 1).map(function (r) { return { c: r.map(function (v) { return v === '' ? null : { v: v }; }) }; }) };
  }
  var NSDEF = (function () {
    var L3 = '③ : [점수:④점]/[만점:⑤점]', HO = '[과제] : 오늘 모든 과제가 완벽하게 완료되어 과제점수 A++입니다.';
    var HX = '[과제] : 오늘 [㉛] 과제가 완료되지 않아 과제점수 ㉜입니다. 오늘 완료되지 않은 과제는 다음시간까지 완료해 오기로 했습니다. 내신기간에는 과제를 꼭 완료해야 개별오답 풀이가 차질 없이 진행됩니다. 효과적인 내신진행을 위해 과제를 꼭 완료할 수 있도록 지도하겠습니다. 가정에서도 과제에 좀 더 신경쓸 수 있도록 격려 말씀 부탁드립니다.';
    var OK = '시험 모두 통과입니다!\n많이 칭찬해주세요^^', NO = '⑮ 미통과로 다음시간에 일찍 등원해서 재시험 볼 예정입니다. 감사합니다:)';
    var H1 = '[JLS_①] ⓐ ② 내신 성취도 결과입니다.', H2 = '[JLS_①] ⓐ ② 내신 과제 및 성취도 결과입니다.', H3 = '[JLS_①] ⓐ ② 내신 과제 결과입니다.';
    return { A: H1 + '\n' + HO + '\n\n' + L3 + '\n\n' + OK, B: H1 + '\n' + HO + '\n\n' + L3 + '\n\n' + NO, C: H2 + '\n\n' + HX + '\n\n' + L3 + '\n\n' + NO, D: H2 + '\n\n' + HX + '\n\n' + L3 + '\n\n' + OK,
      E: H3 + '\n\n' + HO, F: H3 + '\n\n' + HX, G: H1 + '\n\n' + L3 + '\n\n' + OK, H: H1 + '\n\n' + L3 + '\n\n' + NO };
  })();
  var NLS = 'jlsNs:';
  function nsLoad(k, d) { try { var v = localStorage.getItem(NLS + k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function nsSave(k, v) { try { localStorage.setItem(NLS + k, JSON.stringify(v)); } catch (e) {} }

  var LS = 'jlsSms:';
  function load(k, d) { try { var v = localStorage.getItem(LS + k); return v ? JSON.parse(v) : d; } catch (e) { return d; } }
  function save(k, v) { try { localStorage.setItem(LS + k, JSON.stringify(v)); } catch (e) {} }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function dateStr(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  var TODAY = dateStr(new Date());
  var msgDate = TODAY, dateTouched = false;

  (function prune() {
    var limit = dateStr(new Date(Date.now() - 14 * 864e5));
    try {
      Object.keys(localStorage).forEach(function (k) {
        var m = k.match(/^jls(?:Sms|Ns):day:(\d{4}-\d{2}-\d{2}):/);
        if (m && m[1] < limit) { localStorage.removeItem(k); }
      });
    } catch (e) {}
  })();

  var cfg = load('cfg', { teacher: '', tpl: {} });
  if (!cfg.tpl) { cfg.tpl = {}; }
  if (!cfg.tBy) { cfg.tBy = {}; }
  var empNm = String(window.param_sel_emp_nm || '').trim(), empSeq = MODE === 'imst' ? String(window.param_sel_emp_seq || '') : '';
  if (MODE === 'ims') { try { var lu = window.AppUtil && AppUtil.getLoginUser && AppUtil.getLoginUser(); if (lu && lu.empSeq) { empSeq = String(lu.empSeq); empNm = String(lu.empNm || '').trim(); } } catch (e) {} }
  var acct = empSeq ? 'e' + empSeq : (cfg.lastAcct || '');
  if (empSeq) { cfg.acctNm = cfg.acctNm || {}; if (empNm) { cfg.acctNm[acct] = empNm; } cfg.lastAcct = acct; save('cfg', cfg); }
  function myTpl() {
    if (!acct) { return cfg.tpl; }
    cfg.tplBy = cfg.tplBy || {};
    if (!cfg.tplBy[acct]) { cfg.tplBy[acct] = Object.keys(cfg.tplBy).length ? {} : (cfg.tpl || {}); save('cfg', cfg); }
    return cfg.tplBy[acct];
  }
  function applyTeacher(loginNm) {
    var man = acct ? String(cfg.tBy[acct] || '').trim() : '';
    var nm = man || String(loginNm || '').trim() || (acct ? String((cfg.acctNm || {})[acct] || '').trim() : '');
    if (!nm || nm === cfg.teacher) { return; }
    cfg.teacher = nm; save('cfg', cfg);
    var ti = box && box.querySelector ? box.querySelector('[data-k="teacher"]') : null;
    if (ti) { ti.value = nm; }
    if (typeof refresh === 'function' && ti) { try { refresh(); } catch (e) {} }
  }
  applyTeacher(empNm);
  function fillTeacher(nm) {
    nm = String(nm || '').trim();
    if (nm && acct) { cfg.acctNm = cfg.acctNm || {}; if (cfg.acctNm[acct] !== nm) { cfg.acctNm[acct] = nm; save('cfg', cfg); } }
    applyTeacher(nm);
  }
  function setAcct(id, nm) {
    if (!id) { return; }
    if (nm) { cfg.acctNm = cfg.acctNm || {}; cfg.acctNm[id] = String(nm).trim(); }
    if (id === acct) { applyTeacher(nm); return; }
    acct = id; cfg.lastAcct = id;
    myTpl(); save('cfg', cfg);
    applyTeacher(nm);
    if (typeof refresh === 'function' && $('tbody')) { if (rightMode === 'tpl') { $('tplBtn').onclick(); } else { refresh(); } }
  }
  function tpl(k) { return myTpl()[k] || DEF[k]; }

  var rows = [], grows = [], nrows = [];
  var nsMode = false, nsKey = '', nsSetKey = '', nsSet = {}, nday = { rows: {} }, schMap = {}, undoSnap = null, nsUnit = '', nsUnitSet = false, nsCls = null, sheetErr = '', mjIdx = {};
  var sheet = nsLoad('sheet', {}), nsTplAll = nsLoad('tpl', {});
  var setKey = '', dayKey = '', sets = {}, day = { rows: {}, noHw: false };
  var focusIdx = -1;
  var rightMode = 'one';
  var sending = false, stopFlag = false;

  function isEmpty(v) { return v === undefined || v === null || String(v).trim() === ''; }
  function num(v) { var n = parseFloat(v); return isNaN(n) ? 0 : n; }
  function round1(x) { return Math.sign(x) * Math.round(Math.abs(x) * 10) / 10; }
  function fmtAvg(v) { return v === Math.floor(v) ? String(v) : v.toFixed(1); }
  function average(key) {
    var s = 0, c = 0;
    rows.forEach(function (r) { var v = r[key]; if (!isEmpty(v) && !isNaN(parseFloat(v))) { s += parseFloat(v); c++; } });
    return c ? round1(s / c) : 0;
  }
  function shortName(n) {
    var s = n.trim().slice(1);
    var ch = s.charCodeAt(s.length - 1);
    if (ch >= 0xAC00 && ch <= 0xD7A3 && (ch - 0xAC00) % 28 !== 0) { s += '이'; }
    return s;
  }
  function delLine(t, start) { return t.split('\n').filter(function (l) { return l.indexOf(start) !== 0; }).join('\n'); }
  function rep(t, a, b) { return t.split(a).join(b === undefined || b === null ? '' : String(b)); }
  function autoRetest(max) {
    if (isEmpty(max) || isNaN(parseFloat(max))) { return ''; }
    return String(Math.floor(parseFloat(max) * 0.9 + 1e-9) - 1);
  }
  function oldRetest(max) {
    if (isEmpty(max) || isNaN(parseFloat(max))) { return ''; }
    return String(Math.ceil(parseFloat(max) * 0.9 - 1e-9) - 1);
  }
  function bytes(s) { var b = 0; for (var i = 0; i < s.length; i++) { b += s.charCodeAt(i) > 127 ? 2 : 1; } return b; }

  function undoneCount(s) { return String(s || '').split(/[,，、·\/;+\n]+/).filter(function (x) { return x.trim(); }).length; }
  function autoGrade(r) { if (r.abs) { return ''; } return 'ABCDEF'.charAt(Math.min(undoneCount(r.undone), 5)); }

  var STAY_RE = /미통과로 남아서 추가학습 후 재시험보고 하원할 예정입니다\.\s*바로 하원해야\s?하는 경우는 학원으로 연락부탁드립니다\./;
  var NEXT_MSG = '미통과로 다음 시간 수업 전에 등원해서 재시험 보도록 하겠습니다.';
  function classPeriod(nm) { var m = String(nm || '').replace(/\([^)]*\)/g, '').trim().match(/-(\d+)$/); return m ? +m[1] : 0; }
  function latePeriod(nm) { var p = classPeriod(nm); return p === 4 || p === 6; }

  function build(r, avgE, avgF) {
    var e = day.noTest ? '' : r.s1, f = day.noTest ? '' : r.s2, g = (r.grade || '').trim().toUpperCase();
    if (!g) { g = autoGrade(r); }
    var eEmpty = isEmpty(e), fEmpty = isEmpty(f);
    var eBelow = !eEmpty && num(e) <= num(sets.r1);
    var fBelow = !fEmpty && num(f) <= num(sets.r2);
    var k = null;
    if (day.noHw && day.noTest) { return { msg: '', why: '숙제·시험 없음' }; }
    var need2 = !isEmpty(sets.t2) || !isEmpty(sets.m2);
    var need1 = !isEmpty(sets.t1) || !isEmpty(sets.m1) || !need2;
    if (!day.noTest && ((need1 && eEmpty) || (need2 && fEmpty))) { return { msg: '', why: '점수 미입력' }; }
    if (day.noHw) {
      if (eEmpty && fEmpty) { return { msg: '', why: '점수 없음' }; }
      k = (eBelow || fBelow) ? 'H' : 'G';
    } else if (g === 'A') {
      k = (eEmpty && fEmpty) ? 'E' : ((!eBelow && !fBelow) ? 'A' : 'B');
    } else if (/^[B-F]$/.test(g)) {
      k = (eEmpty && fEmpty) ? 'F' : ((eBelow || fBelow) ? 'C' : 'D');
    } else {
      return { msg: '', why: g ? '과제등급은 A~F' : '과제등급 없음' };
    }
    var t = tpl(k);
    if (latePeriod(r.clsNm)) { t = t.replace(STAY_RE, NEXT_MSG); }
    if (eEmpty) { t = delLine(t, '[③]'); }
    if (fEmpty) { t = delLine(t, '[⑦]'); }
    var m = rep(t, '①', cfg.teacher);
    m = rep(m, '②', shortName(r.name));
    m = rep(m, '③', sets.t1);
    m = rep(m, '④', e);
    m = rep(m, '⑤', fmtAvg(avgE));
    m = rep(m, '⑥', sets.m1);
    m = rep(m, '⑦', sets.t2);
    m = rep(m, '⑧', f);
    m = rep(m, '⑨', fmtAvg(avgF));
    m = rep(m, '⑩', sets.m2);
    var fail = '';
    if (eBelow && fBelow) { fail = '[' + (sets.t1 || '') + '], [' + (sets.t2 || '') + ']'; }
    else if (eBelow) { fail = '[' + (sets.t1 || '') + ']'; }
    else if (fBelow) { fail = '[' + (sets.t2 || '') + ']'; }
    m = rep(m, '⑪', fail);
    m = rep(m, '⑫', r.undone);
    m = rep(m, 'ⓐ', msgDate);
    m = rep(m, '⑬', g);
    return { msg: m, why: '', tplKey: k };
  }

  function isParentMode() {
    var rd = getCtrl().getView().down('#msg002_01_rd');
    var v = rd && rd.getValue();
    return !v || String(v.psRadio) === '1';
  }

  var css = '#__jsh{position:fixed;top:64px;left:50%;transform:translateX(-50%);width:min(1120px,97vw);height:min(86vh,800px);z-index:2147483000;background:#fff;border:4px solid #85B7EB;border-radius:8px;box-shadow:0 6px 28px rgba(0,0,0,.3);font:13px/1.45 "Malgun Gothic",sans-serif;color:#222;display:flex;flex-direction:column}' +
    '#__jsh.min{height:auto;width:360px}#__jsh.min .jb{display:none}' +
    '#__jsh .jh{background:#DCEBF9;color:#185FA5;user-select:none;-webkit-user-select:none;caret-color:transparent;padding:6px 10px;display:flex;align-items:center;gap:10px;cursor:move;border-radius:5px 5px 0 0}' +
    '#__jsh .jh .ttl{display:inline-flex;align-items:center;gap:6px;background:#fff;color:#185FA5;border-radius:6px;padding:2px 10px 2px 7px;flex:none}#__jsh .jh .smi{display:inline-flex;align-items:center}' +
    '#__jsh .jh .smi svg{display:block;shape-rendering:geometricPrecision}#__jsh .jh .smi .wg{transform-box:view-box;transform-origin:50% 60%;animation:jsh-wig 3.2s ease-in-out 1s infinite}' +
    '#__jsh .jh .smi .el,#__jsh .jh .smi .er{transform-box:fill-box;transform-origin:center;animation:jsh-blk 3.2s ease-in-out 1s infinite}' +
    '@keyframes jsh-wig{0%,70%,100%{transform:rotate(0)}78%{transform:rotate(-10deg)}86%{transform:rotate(8deg)}93%{transform:rotate(-3deg)}}' +
    '@keyframes jsh-blk{0%,44%,52%,100%{transform:scaleY(1)}48%{transform:scaleY(.15)}}' +
    '@media (prefers-reduced-motion:reduce){#__jsh .jh .smi .wg,#__jsh .jh .smi .wg *{animation:none}}' +
    '#__jsh .jh b{font-size:14px}#__jsh .jh .sp{flex:1}#__jsh .jh span.x{cursor:pointer;padding:0 4px;font-size:15px}' +
    '#__jsh .jb{flex:1;display:flex;min-height:0}#__jsh .jl{flex:1.35;display:flex;flex-direction:column;border-right:1px solid #eee;min-width:0}#__jsh .jr{flex:1;display:flex;flex-direction:column;min-width:0}' +
    '#__jsh .sec{padding:6px 10px;border-bottom:1px solid #f0f0f0}#__jsh input[type=text]{border:1px solid #ccc;border-radius:3px;padding:3px 5px;font:inherit;box-sizing:border-box}' +
    '#__jsh input.bad{border-color:#d33;background:#fff0f0}#__jsh td input.fl{color:#d33!important;font-weight:bold;border-color:#e88;background:#fff0f0}#__jsh button,#__jsh .jb button{font-family:"Malgun Gothic","맑은 고딕",sans-serif!important;font-weight:600!important;font-size:13px!important;cursor:pointer;border:1px solid #b9b9b9!important;background:#fff!important;color:#222!important;border-radius:4px;padding:4px 10px!important;opacity:1!important;text-shadow:none!important;box-shadow:none!important;height:auto!important;line-height:1.4!important}#__jsh button:hover{background:#f2f2f2!important}#__jsh button::before,#__jsh button::after{content:none!important;display:none!important}' +
    '#__jsh button.pri{background:#DCEBF9!important;border-color:#B5D4F4!important;color:#185FA5!important;font-weight:bold!important}#__jsh button:disabled{opacity:.5!important;cursor:default}' +
    '#__jsh .tw{flex:1;overflow:auto}#__jsh table{border-collapse:collapse;width:100%}#__jsh th{position:sticky;top:0;background:#fafafa;font-weight:normal;color:#666;border-bottom:1px solid #ddd;padding:4px;text-align:left;z-index:1}' +
    '#__jsh td{border-bottom:1px solid #f2f2f2;padding:2px 4px}#__jsh tr.f td{background:#fff6e5}#__jsh tr.ex td{color:#aaa}#__jsh tr.sn td{color:#aaa}#__jsh tr.sn input[type=text]{color:#999}#__jsh tr.ex input[type=text]{color:#999}#__jsh input[data-c=grade]::placeholder{color:#222!important;-webkit-text-fill-color:#222!important;opacity:1!important}#__jsh tr.ex input[data-c=grade]::placeholder,#__jsh tr.ab input[data-c=grade]::placeholder{color:#999!important;-webkit-text-fill-color:#999!important}#__jsh tr.ab td{background:#ececec;color:#999}#__jsh tr.ab input[type=text]{background:#f6f6f6;color:#666}#__jsh td input{width:100%}' +
    '#__jsh .st{font-size:12px;white-space:nowrap}#__jsh .pv{flex:1;overflow:auto;padding:10px;white-space:pre-wrap;word-break:break-all}' +
    '#__jsh .card{border:1px solid #eee;border-radius:6px;padding:8px;margin-bottom:8px;white-space:pre-wrap}#__jsh .card h4{margin:0 0 4px;font-size:13px}' +
    '#__jsh .ft{padding:8px 10px;border-top:1px solid #eee;display:flex;gap:6px;align-items:center}#__jsh .muted{color:#888;font-size:12px}' +
    '#__jsh .tg{display:grid;grid-template-columns:auto 1fr auto 60px auto 60px;gap:4px 6px;align-items:center}' +
    '#__jsh.ns{width:min(1320px,98vw);height:min(90vh,880px)}#__jsh.ns .jb{flex-direction:column}#__jsh.ns .jl{flex:1.8;border-right:0;border-bottom:3px solid #eee}#__jsh.ns .jr{flex:1;min-height:170px}#__jsh.ns textarea[data-k=edit]{min-height:130px!important}' +
    '#__jsh .tabs{display:inline-flex;gap:2px;background:rgba(24,95,165,.10);border-radius:4px;padding:2px}#__jsh .tabs span{padding:0 12px;border-radius:3px;cursor:pointer}#__jsh .tabs span.on{background:#fff;color:#185FA5;font-weight:bold;box-shadow:inset 0 -2px 0 #85B7EB}#__jsh.ns{border-color:#F09595}#__jsh.ns .jh{background:#FBE3E3;color:#A32D2D}#__jsh.ns .jh .ttl{color:#A32D2D}#__jsh.ns .tabs{background:rgba(163,45,45,.10)}#__jsh.ns .tabs span.on{color:#A32D2D;box-shadow:inset 0 -2px 0 #F09595}#__jsh.ns button.pri{background:#FBE3E3!important;border-color:#F7C1C1!important;color:#A32D2D!important}#__jsh.ns .chip.on{background:#FBE3E3;color:#A32D2D;border-color:#F7C1C1}' +
    '#__jsh .nt td{padding:1px 3px}#__jsh .nt td.u{font-weight:bold;white-space:nowrap}#__jsh .nt input.sc{width:62px;text-align:center;padding:2px 20px 2px 4px}#__jsh .nt input.sc::placeholder{color:#c8c8c8;opacity:1}#__jsh .nt input.sc.off{background:#dcdcdc;border-color:#d0d0d0;color:#999;cursor:not-allowed}#__jsh .nt .scw{position:relative;display:inline-block}#__jsh .nt .mx{position:absolute;right:4px;top:50%;transform:translateY(-50%);font-size:10px;color:#b5b5b5;font-style:normal;pointer-events:none}#__jsh .nt tr.top td{border-top:1px solid #bbb}#__jsh .nt tr.f td{background:#fff}#__jsh .nt tr.f td.cb,#__jsh .nt tr.f td.nm{background:#5b6abf;color:#fff;font-weight:bold}#__jsh .nt select{font:inherit;max-width:120px;padding:1px}#__jsh .nt .pb{font-size:11px;color:#555}#__jsh .nt .ic{cursor:pointer;padding:0 3px;color:#aaa}#__jsh .nt .ic:hover{color:#d33}#__jsh .nt .ad{cursor:pointer;color:#2a6fd6;padding:0 3px}' +
    '#__jsh .cjp{cursor:pointer;margin-left:3px}#__jsh .cjp:hover{filter:brightness(.8)}#__jsh .ns0{color:#d33;font-size:11px;margin-left:3px}' +
    '#__jsh .chip{display:inline-block;padding:0 10px;border:1px solid #ccc;border-radius:10px;cursor:pointer;margin-right:3px}#__jsh .chip.on{background:#DCEBF9;color:#185FA5;border-color:#B5D4F4}';
  var styleEl = document.createElement('style'); styleEl.textContent = css; document.head.appendChild(styleEl);

  var box = document.createElement('div'); box.id = '__jsh';
  box.innerHTML =
    '<div class="jh" data-k="head"><span class="ttl"><span class="smi" aria-hidden="true"><svg width="20" height="20" viewBox="0 0 32 32"><g class="wg"><circle class="el" cx="9.5" cy="9" r="4.6" fill="#0071bc"/><circle class="er" cx="22.5" cy="9" r="4.6" fill="#f7a21b"/><path d="M4.2 17.5 Q16 33 27.8 17.5" fill="none" stroke="#e8175d" stroke-width="5.4" stroke-linecap="round"/></g></svg></span><b>정규 과제·성취도 문자도우미</b></span><span style="font-size:11px;opacity:.85">' + VER + '</span><span class="tabs"><span data-k="tabG" class="on">일반</span><span data-k="tabN">내신</span></span><span data-k="cls"></span><span data-k="note" style="background:#fff;color:#2e9e44;border-radius:3px;padding:0 6px;font-size:12px"></span><span class="sp"></span>' +
    '<span class="x" data-k="logBtn" title="발송 기록 보기·다운로드">📋 기록</span><span class="x" data-k="tplBtn" title="문구 수정">✎ 문구</span><span class="x" data-k="min" title="접기">—</span><span class="x" data-k="close" title="닫기">✕</span></div>' +
    '<div class="jb">' +
      '<div class="jl">' +
        '<div class="sec" style="display:flex;gap:12px;align-items:center;flex-wrap:wrap">' +
          '<label>선생님 <input type="text" data-k="teacher" style="width:90px"></label>' +
          '<label>날짜 <input type="date" data-k="msgDate" value="' + TODAY + '" style="font:inherit;padding:2px 4px"></label>' +
          '<span data-k="genChk" style="display:inline-flex;flex-direction:column;line-height:1.5"><label><input type="checkbox" data-k="noHw"> 숙제없음</label><label><input type="checkbox" data-k="noTest"> 시험없음</label></span>' +
          '<span data-k="nsChk" style="display:none;flex-direction:column;line-height:1.5"><label><input type="checkbox" data-k="nsNoHw"> 숙제없음</label><label><input type="checkbox" data-k="nsNoTest"> 시험없음</label></span>' +
          '<span style="flex:1"></span><button data-k="undoBtn" style="display:none" title="리셋하기 전 입력으로 되돌립니다">↶ 되돌리기</button><button data-k="resetBtn" title="지금 보이는 반·날짜의 학생 입력(과제·미완료과제·점수·직접 고친 문자)을 모두 지웁니다">↺ 리셋</button>' +
          '<span class="muted" data-k="genHelp" style="flex-basis:100%">과제칸을 비우면 미완료과제 수로 자동 등급 → 0개 A · 1개 B · 2개 C · 3개 D. 미완료과제는 쉼표로 구분, 과제칸에 직접 쓰면 그 값을 씁니다.</span>' +
          '<span class="muted" data-k="nsHelp" style="flex-basis:100%;display:none">점수 칸의 회색 글자(/30)가 만점표의 만점입니다. 실제 만점이 다르거나 만점표가 비어 있으면 <b>20/25</b>처럼 점수/만점으로 쓰세요. 만점의 90%(소수점 버림) 미만은 빨간색(재시험)입니다. <b>직접</b> 칸은 제목을 바꿀 수 있고 18/20처럼 만점을 함께 씁니다. 과제칸을 비우면 미완료과제 수로 자동 등급.</span>' +
        '</div>' +
        '<div data-k="gen" style="flex:1;display:flex;flex-direction:column;min-height:0">' +
        '<div class="sec"><div class="tg">' +
          '<span>시험1</span><input type="text" data-s="t1" placeholder="시험 이름 (예: Lesson 5)"><span>만점</span><input type="text" data-s="m1"><span>재시험 ≤</span><input type="text" data-s="r1">' +
          '<span>시험2</span><input type="text" data-s="t2" placeholder="없으면 비워 두세요"><span>만점</span><input type="text" data-s="m2"><span>재시험 ≤</span><input type="text" data-s="r2">' +
        '</div><div class="muted" style="margin-top:3px">재시험: 점수가 이 값 <b>이하</b>이면 미통과입니다. 만점을 넣으면 <b>만점의 90%(소수점 버림) 미만</b>으로 자동 계산되고(10점→8점 이하, 24점→20점 이하), 직접 고칠 수도 있습니다. 시험1 설정은 반마다 기억해서 다음 시간에도 그대로 쓰고, 시험2 설정은 날이 바뀌면 비워지고, 학생별 과제·점수는 날짜마다 따로 저장됩니다.</div>' +
          '<div style="display:flex;gap:8px;align-items:center;margin-top:5px"><button data-k="cjLoad" title="행정실에서 AI로 채점·승인한 오늘 이 반의 단어시험 점수를 시험1 칸에 넣습니다">📥 채점 결과 불러오기</button><span class="muted" data-k="cjInfo"></span><span style="flex:1"></span><button data-k="cjNotify" title="이 PC 크롬에서 채점 완료 알림을 받습니다 (PC마다 한 번)">🔔 알림 받기</button></div></div>' +
        '<div class="tw"><table><thead><tr><th style="width:26px"><input type="checkbox" data-k="selAll" title="전체 선택"></th><th style="width:70px">이름</th><th style="width:44px">과제</th><th>미완료과제</th><th style="width:56px">시험1</th><th style="width:56px">시험2</th><th style="width:96px">상태</th></tr></thead><tbody data-k="tbody"></tbody></table>' +
        '<div data-k="empty" class="muted" style="padding:20px;text-align:center"></div></div>' +
        '</div>' +
        '<div data-k="nsp" style="flex:1;display:none;flex-direction:column;min-height:0">' +
          '<div class="sec"><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap"><span class="muted">단원 보기</span><span data-k="nsChips"></span><span style="flex:1"></span>' +
          '<label title="학교를 모르거나 학교표에 없는 학생에게 쓰는 시험범위">학교표에 없는 학생 범위 <input type="text" data-k="nsDefRange" style="width:90px" placeholder="예: 7-8과"></label><button data-k="nsReload">↻ 만점표 다시 읽기</button></div>' +
          '<div class="muted" data-k="nsSheet" style="margin-top:3px"></div></div>' +
          '<div class="tw"><table class="nt"><thead><tr><th style="width:22px"><input type="checkbox" data-k="nsAll" title="전체 선택"></th><th>이름</th><th>학교·출판사</th><th style="width:44px;min-width:44px">과제</th><th style="min-width:90px">미완료과제</th><th>단원</th>' +
          ITEM_SH.map(function (s) { return s === '직접' ? '<th style="text-align:center"><input type="text" data-k="nsCname" placeholder="직접입력" title="이 칸의 시험 이름(문자에 이 이름으로 나갑니다)" style="width:66px;text-align:center;font-weight:bold"></th>' : '<th style="text-align:center">' + s + '</th>'; }).join('') + '<th style="width:90px">상태</th></tr></thead><tbody data-k="ntb"></tbody></table>' +
          '<div data-k="nsEmpty" class="muted" style="padding:20px;text-align:center"></div></div>' +
        '</div>' +
      '</div>' +
      '<div class="jr">' +
        '<div class="sec" style="display:flex;gap:6px;align-items:center"><button data-k="vOne">학생별 보기</button><button data-k="vAll">전체 문자 보기</button><span class="sp" style="flex:1"></span><span class="muted" data-k="info"></span></div>' +
        '<div class="pv" data-k="pv"></div>' +
        '<div class="ft"><span data-k="cnt" class="muted"></span><span style="flex:1"></span><button class="pri" data-k="send">발송</button></div>' +
      '</div>' +
    '</div>';
  document.body.appendChild(box);
  var $ = function (k) { return box.querySelector('[data-k=' + k + ']'); };
  var esc = function (s) { return String(s === undefined || s === null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };

  (function drag() {
    var h = $('head'), sx, sy, ox, oy, on = false;
    h.addEventListener('mousedown', function (e) {
      if (e.target.classList.contains('x') || e.target.closest('.tabs')) { return; }
      on = true; sx = e.clientX; sy = e.clientY;
      var r = box.getBoundingClientRect(); ox = r.left; oy = r.top;
      box.style.transform = 'none'; box.style.left = ox + 'px'; box.style.top = oy + 'px';
      e.preventDefault();
    });
    document.addEventListener('mousemove', function (e) { if (!on) { return; } box.style.left = (ox + e.clientX - sx) + 'px'; box.style.top = Math.max(0, oy + e.clientY - sy) + 'px'; });
    document.addEventListener('mouseup', function () { on = false; });
  })();

  function stashSt(r) {
    r.st = r.st || {};
    if (r.status || r.sel === true || r.sel === false) { r.st[msgDate] = { sel: r.sel, status: r.status, reason: r.reason }; } else { delete r.st[msgDate]; }
  }
  function saveDay() { if (nsMode) { saveNs(); } else { saveGen(); } }
  function saveGen() {
    var o = { noHw: day.noHw, noTest: day.noTest, msgDate: msgDate, rows: {} };
    grows.forEach(function (r) { stashSt(r); o.rows[r.key] = { name: r.name, abs: !!r.abs, grade: r.grade, undone: r.undone, s1: r.s1, s2: r.s2, custom: r.custom || '', st: r.st, sel: r.sel, status: r.status, reason: r.reason, cj: r.cj || null, nosub: !!r.nosub }; });
    day = o;
    if (dayKey) { save(dayKey, o); }
  }
  function saveSets() { if (setKey) { save(setKey, sets); } }

  var boundStore = null;
  function bindStore() {
    var st = getGrid().getStore();
    if (boundStore === st) { return; }
    if (boundStore) { boundStore.un('load', onStoreLoad); }
    st.on('load', onStoreLoad);
    boundStore = st;
  }
  function onStoreLoad() { if (!sending) { setTimeout(reload, 50); } }

  var curCls = '', imported = {}, loadFail = false;
  function imstClass() { return window.param_sel_cls_seq ? String(window.param_sel_cls_seq) : ''; }
  function imstStudents(cls) {
    try {
      var r = JSON.parse(common_ajax.inter('/service/class/attend/info', 'json', false, 'POST', { clsSeq: cls, baseDt: msgDate, liveClassYn: '0' }));
      if (!r.header || !r.header.isSuccessful) { loadFail = true; return []; }
      var a = JSON.parse(r.data)[0].attendlist || [];
      if (a.length && a[0].loginUserNm) { fillTeacher(a[0].loginUserNm); }
      return a.map(function (x) { return { key: String(x.userSeq || x.userNm), name: (x.userNm || '').trim(), rec: null, clsNm: x.clsNm || '', abs: x.gtAttendType === 'CLB001', school: String(x.schoolNm || x.schNm || x.userSchoolNm || '').trim() }; });
    } catch (e) { loadFail = true; return []; }
  }
  function liveAbsent(key) {
    var radios = document.querySelectorAll('input[name="attendance_' + key + '"]');
    if (!radios.length) { return null; }
    var on = document.querySelector('input[name="attendance_' + key + '"]:checked');
    return on ? on.value === 'CLB001' : null;
  }
  var attMap = {};
  function applyAttend() {
    var changed = false;
    grows.concat(nrows).forEach(function (r) {
      var a = attMap[r.key] === 'CLB001';
      if (a !== !!r.abs) { r.abs = a; changed = true; }
    });
    if (changed) { saveGen(); saveNs(); refresh(); }
  }
  function imsAttend(clsVal) {
    attMap = {};
    var recs = getGrid().getStore().getRange();
    var dept = recs.length ? String(recs[0].get('receiverDeptSeq') || '') : '';
    if (!dept || !clsVal || !window.Ext || !Ext.Ajax) { return; }
    var dt = msgDate, ymd = dt.replace(/-/g, ''), list = clsVal.split(','), left = list.length, okN = 0, map = {};
    var done = function () { left--; if (left === 0 && curCls === clsVal) { applySchools(); if (okN === list.length && msgDate === dt) { attMap = map; applyAttend(); } } };
    list.forEach(function (cs) {
      Ext.Ajax.request({ url: '/acv001/acv001/selectClsStudent', method: 'POST', params: { deptSeq: dept, clsSeq: cs, baseDt: ymd, gtStatsType: '1K1005' },
        success: function (res) {
          try { (JSON.parse(res.responseText).data || []).forEach(function (x) { if (x.userSeq && x.gtAttendType) { map[String(x.userSeq)] = x.gtAttendType; } if (x.userSeq && x.schoolNm) { schMap[String(x.userSeq)] = String(x.schoolNm).trim(); } if (x.loginUserSeq && !empSeq) { setAcct('u' + x.loginUserSeq, x.loginUserNm); } }); okN++; } catch (e) {}
          done();
        },
        failure: done });
    });
  }
  function syncAbsent() {
    if (MODE !== 'imst' || msgDate !== TODAY) { return; }
    var changed = false;
    grows.concat(nrows).forEach(function (r) { var v = liveAbsent(r.key); if (v !== null && v !== r.abs) { r.abs = v; changed = true; } });
    if (changed) { saveGen(); saveNs(); refresh(); }
  }

  function reload() {
    var studs = [], clsVal = '';
    if (MODE === 'ims') {
      var grid = getGrid();
      if (!grid) { return; }
      bindStore();
      clsVal = (getCtrl().getView().down('#msg002_01_cb_class').getValue() || []).join(',');
      studs = grid.getStore().getRange().map(function (rec) {
        return { key: String(rec.get('receiverSeq') || rec.get('receiverNm')), name: (rec.get('receiverNm') || '').trim(), rec: rec, clsNm: rec.get('clsNm') || '', abs: null };
      });
    } else {
      clsVal = imstClass();
      loadFail = false;
      studs = clsVal ? imstStudents(clsVal) : [];
      var menuEl = clsVal && document.querySelector('[id^="clsseq_' + clsVal + '_"]');
      var menuNm = menuEl ? (menuEl.innerText || '').split('\n')[0].trim() : '';
      studs.forEach(function (s) { if (!s.clsNm) { s.clsNm = menuNm; } });
    }
    curCls = clsVal;
    var names = {};
    studs.forEach(function (s) { names[s.clsNm] = 1; });
    var clsNames = Object.keys(names).filter(Boolean);
    $('cls').textContent = clsNames.length ? '· ' + clsNames.join(', ') : '';
    $('note').textContent = '';
    setKey = clsNames.length ? 'set:' + clsNames.map(function (n) { return n.replace(/\(\d+월\)/, '').trim(); }).join('+') : '';
    if (!dateTouched) { msgDate = TODAY; }
    dayKey = clsVal ? 'day:' + msgDate + ':' + clsVal : '';
    if (MODE === 'imst' && clsVal) { save('cur:' + clsVal, msgDate); }
    if (clsVal && setKey) { var cm = load('clsmap', {}); if (cm[clsVal] !== setKey) { cm[clsVal] = setKey; save('clsmap', cm); } }
    sets = setKey ? load(setKey, {}) : {};
    if (setKey && sets.day !== TODAY) {
      if (sets.day) { delete sets.t2; delete sets.m2; delete sets.r2; }
      sets.day = TODAY; saveSets();
    }
    var mig = false;
    ['1', '2'].forEach(function (n) {
      var m = sets['m' + n], r = sets['r' + n];
      if (isEmpty(m)) { return; }
      if (isEmpty(r)) { sets['r' + n] = autoRetest(m); }
      else if (!sets.rv2 && String(r) === oldRetest(m) && oldRetest(m) !== autoRetest(m)) { sets['r' + n] = autoRetest(m); mig = true; }
    });
    if (setKey && !sets.rv2) { sets.rv2 = 1; mig = true; }
    if (mig && setKey) { saveSets(); }
    day = dayKey ? load(dayKey, { rows: {}, noHw: false, noTest: false }) : { rows: {}, noHw: false, noTest: false };
    box.querySelectorAll('[data-s]').forEach(function (inp) { inp.value = sets[inp.getAttribute('data-s')] || ''; });
    $('noHw').checked = !!day.noHw;
    $('noTest').checked = !!day.noTest;
    box.querySelectorAll('[data-s]').forEach(function (inp) { inp.disabled = !!day.noTest; });
    var savedDate = day.msgDate || msgDate;
    $('msgDate').value = msgDate;
    $('msgDate').style.background = msgDate === TODAY ? '' : '#fff3cd';
    grows = studs.map(function (s) {
      var d = (day.rows || {})[s.key] || {};
      var abs = MODE === 'imst' ? (msgDate === TODAY && liveAbsent(s.key) !== null ? liveAbsent(s.key) : !!s.abs) : !!d.abs;
      var st = d.st || {};
      if (!d.st && (d.status || d.sel === true || d.sel === false)) { st[savedDate] = { sel: d.sel, status: d.status, reason: d.reason }; }
      var c = st[msgDate] || {};
      return { key: s.key, rec: s.rec, name: s.name, clsNm: s.clsNm, abs: abs, grade: d.grade || '', undone: d.undone || '', s1: d.s1 || '', s2: d.s2 || '', custom: d.custom || '', st: st, sel: c.sel, status: c.status || '', reason: c.reason || '', msg: '', why: '', cj: d.cj || null, nosub: !!d.nosub };
    });
    loadNs(studs, clsVal);
    cjRegister(studs);
    rows = nsMode ? nrows : grows;
    focusIdx = rows.length ? 0 : -1;
    renderTable();
    refresh();
    if (rightMode === 'log') { logPick = ''; showLog(); }
    if (MODE === 'ims') { imsAttend(clsVal); }
    if (MODE === 'ims' && clsVal && window.opener && !imported[clsVal]) {
      try { window.opener.postMessage({ type: 'jlsSmsReq', clsSeq: clsVal }, IMST); } catch (e) {}
    }
  }

  function fillSets() { box.querySelectorAll('[data-s]').forEach(function (inp) { inp.value = sets[inp.getAttribute('data-s')] || ''; inp.disabled = !!day.noTest; }); }

  function importData(d) {
    imported[curCls] = true;
    if (d.cfg) {
      var dm = d.cfg.tBy && d.cfg.lastAcct ? String(d.cfg.tBy[d.cfg.lastAcct] || '').trim() : '';
      if (acct) { if (dm) { cfg.tBy[acct] = dm; } }
      else if (d.cfg.teacher) { cfg.teacher = d.cfg.teacher; }
      save('cfg', cfg); applyTeacher(d.cfg.teacher); $('teacher').value = cfg.teacher || '';
    }
    var dt = (d.day && d.day.msgDate) || (d.nsDay && d.nsDay.msgDate) || '';
    if (dt && dt !== msgDate) { saveGen(); saveNs(); msgDate = dt; dateTouched = dt !== TODAY; reload(); }
    if (d.sets) { sets = d.sets; saveSets(); }
    var n = 0;
    if (d.day) {
      day.noHw = !!d.day.noHw; day.noTest = !!d.day.noTest;
      var src = d.day.rows || {}, byName = {};
      Object.keys(src).forEach(function (k) { var s = src[k]; if (s && s.name) { (byName[s.name] = byName[s.name] || []).push(s); } });
      grows.forEach(function (r) {
        var s = src[r.key] || ((byName[r.name] || []).length === 1 ? byName[r.name][0] : null);
        if (!s) { return; }
        r.grade = s.grade || ''; r.undone = s.undone || ''; r.s1 = s.s1 || ''; r.s2 = s.s2 || ''; r.custom = s.custom || ''; r.abs = !!s.abs; r.cj = s.cj || null; r.nosub = !!s.nosub;
        if (s.sel === false) { r.sel = false; }
        n++;
      });
    }
    $('noHw').checked = !!day.noHw; $('noTest').checked = !!day.noTest;
    $('msgDate').value = msgDate; $('msgDate').style.background = msgDate === TODAY ? '' : '#fff3cd';
    grows.forEach(function (r) { var t = attMap[r.key]; if (t) { r.abs = t === 'CLB001'; } });
    var nn = d.nsDay ? importNs(d.nsDay) : 0;
    if (d.nsSet) { nsSet = d.nsSet; if (nsSetKey) { nsSave(nsSetKey, nsSet); } $('nsDefRange').value = nsSet.defRange || ''; nrows.forEach(nsAssign); sortNs(); }
    fillSets(); saveGen(); saveNs();
    if (d.tab === 'ns' && !nsMode) { setTab(true); } else { renderTable(); refresh(); }
    $('note').textContent = (n || nn) ? '✔ 반출석 화면에서 입력한 내용 불러옴 (일반 ' + n + '명 · 내신 ' + nn + '명)' : '';
  }

  function onBridge(ev) {
    var d = ev.data || {};
    if (MODE === 'ims') {
      if (ev.origin !== IMST || d.type !== 'jlsSmsData' || String(d.clsSeq) !== curCls || imported[curCls]) { return; }
      if (sending) { return; }
      importData(d);
    }
  }
  if (MODE === 'ims') { window.addEventListener('message', onBridge); }

  if (MODE === 'imst' && window.__jlsSmsBridge !== true) {
    if (typeof window.__jlsSmsBridge === 'function') { window.removeEventListener('message', window.__jlsSmsBridge); }
    window.__jlsSmsBridge = function (ev) {
      if (ev.origin !== IMS) { return; }
      var d = ev.data || {};
      var cls = String(d.clsSeq || '');
      var key = 'day:' + (d.type === 'jlsSmsReq' ? load('cur:' + cls, TODAY) : (d.msgDate || TODAY)) + ':' + cls;
      if (d.type === 'jlsSmsReq') {
        var sk = load('clsmap', {})[cls];
        var cf = load('cfg', null);
        try { ev.source.postMessage({ type: 'jlsSmsData', clsSeq: cls, day: load(key, null), sets: sk ? load(sk, null) : null, cfg: cf, nsDay: nsLoad(key, null), nsSet: sk ? nsLoad(sk, null) : null, tab: cf && cf.tab }, IMS); } catch (e) {}
      } else if (d.type === 'jlsSmsStatus') {
        if (d.logs && d.logs.length) { addLog(d.logs); }
        var L1 = d.ns ? nsLoad : load, S1 = d.ns ? nsSave : save;
        var dd = L1(key, null);
        if (!dd || !dd.rows) { return; }
        (d.rows || []).forEach(function (it) {
          var t = dd.rows[it.seq];
          if (!t) {
            var hit = Object.keys(dd.rows).filter(function (k) { return dd.rows[k].name === it.name; });
            if (hit.length === 1) { t = dd.rows[hit[0]]; }
          }
          if (t) { t.status = it.status; t.reason = it.reason; delete t.sel; t.st = t.st || {}; t.st[d.msgDate || TODAY] = { status: it.status, reason: it.reason }; }
        });
        S1(key, dd);
        if (window.__smsHelper && window.__smsHelper.reload) { window.__smsHelper.reload(); }
      }
    };
    window.addEventListener('message', window.__jlsSmsBridge);
  }

  function openIms() {
    var a = curCls && document.querySelector('a[href*="Msg002_' + curCls + '_"]');
    var m = a && a.getAttribute('href').match(/shortcut\('([^']+)'/);
    saveDay();
    if (m && typeof window.shortcut === 'function') { window.shortcut(m[1], 'ims'); }
    else { alert('왼쪽 메뉴에서 이 반의 SMS를 눌러 iMS 문자창을 열어 주세요.'); }
    rightMode = 'guide';
    $('pv').innerHTML = '<div style="white-space:normal;background:#fff8e6;border:1px solid #f0d58a;border-radius:6px;padding:12px;line-height:1.8">' +
      '<b style="font-size:14px">아직 발송되지 않았습니다.</b> 새로 열린 iMS 문자 창에서 이어서 진행하세요.<ol style="margin:6px 0 0 18px;padding:0">' +
      '<li>새 창(iMS 문자메시지 &gt; 보내기)에서 이 반이 선택되어 있는지 확인합니다.</li>' +
      '<li>북마크바의 <b>문자도우미</b>를 누릅니다. 여기서 입력한 내용이 그대로 불러와집니다.</li>' +
      '<li><b>발송</b> → 내용 확인 → <b>지금 발송</b>을 누르면 학생별로 발송됩니다.</li></ol>' +
      '<div class="muted" style="margin-top:6px">새 창이 안 열리면 브라우저 주소창 오른쪽의 팝업 차단 표시를 눌러 허용해 주세요.</div></div>';
  }

  function emptyText() {
    return loadFail ? '<b style="color:#d33">학생 명단을 불러오지 못했습니다.</b><br>iMS 로그인 시간이 지났을 수 있습니다. 화면을 새로고침(F5)하고 다시 로그인한 뒤 문자도우미를 눌러 주세요.' : MODE === 'ims' ? 'iMS 화면 오른쪽 위에서 <b>반</b>을 선택하면 학생 명단이 여기에 나타납니다.' : '왼쪽 메뉴에서 반의 <b>반출석</b>(또는 반수업·반과제)을 누르면 학생 명단이 여기에 나타납니다.';
  }
  function renderTable() {
    if (nsMode) { renderNs(); return; }
    var tb = $('tbody');
    if (!rows.length) {
      tb.innerHTML = '';
      $('empty').style.display = 'block';
      $('empty').innerHTML = emptyText();
      return;
    }
    $('empty').style.display = 'none';
    tb.innerHTML = rows.map(function (r, i) {
      return '<tr data-i="' + i + '"><td><input type="checkbox" data-c="sel"></td><td style="white-space:nowrap">' + esc(r.name) + (r.cj && r.cj.id ? '<span class="cjp" data-cjp="1" title="채점된 시험지 보기">📄</span>' : '') + '</td>' +
        '<td><input type="text" data-c="grade" maxlength="1" value="' + esc(r.grade) + '"></td>' +
        '<td><input type="text" data-c="undone" value="' + esc(r.undone) + '" placeholder="예: 녹음과제, 노트쓰기"></td>' +
        '<td><input type="text" data-c="s1" inputmode="decimal" value="' + esc(r.s1) + '"></td>' +
        '<td><input type="text" data-c="s2" inputmode="decimal" value="' + esc(r.s2) + '"></td>' +
        '<td class="st" data-c="st"></td></tr>';
    }).join('');
  }

  function selected(r) {
    if (!r.msg) { return false; }
    if (r.sel === true || r.sel === false) { return r.sel; }
    return !r.abs && r.status !== '완료';
  }
  function checkedBox(r) { return r.abs && !r.msg ? r.sel === true : selected(r); }

  function stHtml(r, on) {
    var html;
    if (r.status === '완료') { html = '<span style="color:#2e9e44">✔ 보냄</span>' + (selected(r) ? ' <span style="color:#d33">재발송</span>' : ''); }
    else if (r.status === '실패') { html = '<span style="color:#d33" title="' + esc(r.reason) + '">✖ 실패</span>'; }
    else if (r.status === '확인필요') { html = '<span style="color:#d9822b" title="' + esc(r.reason) + '">? 확인필요</span>'; }
    else if (!r.msg && r.nosub && !r.abs) { html = '<b style="color:#d33" title="명단에 있는데 채점도우미에 시험지가 없습니다">미제출</b>'; }
    else if (!r.msg) { html = r.abs ? (on ? '<span style="color:#d33" title="점수·과제를 입력하거나 오른쪽에서 문자를 직접 쓰세요">문자 입력 필요</span>' : '') : '<span title="' + esc(r.why) + '"' + (r.why.length > 12 ? ' style="color:#d33"' : '') + '>' + (r.why === '점수 미입력' || r.why === '점수 없음' ? '시험점수 미입력' : (r.why === '과제등급 없음' ? '미입력' : esc(r.why))) + '</span>'; }
    else { html = '<span style="color:#d9822b">준비됨</span>'; }
    if (r.msg && !isEmpty(r.custom)) { html += ' <span style="color:#2a6fd6" title="문자를 직접 수정했습니다">✎수정</span>'; }
    if (r.abs) { html = '<b style="color:#888">absent</b>' + (html ? ' · ' + html : ''); }
    return html;
  }
  function refreshTail(keepPane, info, sa) {
    var n = rows.filter(selected).length;
    var fresh = rows.filter(function (r) { return r.msg && !r.abs && r.status !== '완료'; });
    var allFresh = fresh.length > 0 && fresh.every(selected);
    sa.checked = allFresh;
    sa.indeterminate = n > 0 && !allFresh;
    $('cnt').textContent = rows.length ? '선택 ' + n + '명 / 전체 ' + rows.length + '명' : '';
    if (MODE === 'ims') {
      $('send').disabled = !n || sending;
      $('send').textContent = '발송 (' + n + '명)';
    } else {
      $('send').disabled = !curCls;
      $('send').textContent = 'iMS 문자창 열기 (' + n + '명) →';
      $('send').title = '이 반의 iMS 문자 보내기 화면을 엽니다. 거기서 문자도우미를 누르면 여기서 입력한 내용이 그대로 넘어갑니다.';
    }
    $('info').textContent = info;
    var us = undoSnap;
    $('undoBtn').style.display = us && us.ns === nsMode && us.key === (nsMode ? nsKey : dayKey) ? '' : 'none';
    if (keepPane) { return; }
    if (rightMode === 'one') { showOne(); } else if (rightMode === 'all') { showAll(); }
  }
  function refresh(keepPane) {
    if (nsMode) { refreshNs(keepPane); return; }
    var avgE = average('s1'), avgF = average('s2');
    rows.forEach(function (r, i) {
      var b = build(r, avgE, avgF);
      r.auto = b.msg; r.why = b.why;
      r.msg = ((b.msg || r.abs) && !isEmpty(r.custom)) ? r.custom : b.msg;
      var tr = $('tbody').querySelector('tr[data-i="' + i + '"]');
      if (!tr) { return; }
      var on = checkedBox(r);
      tr.className = (i === focusIdx ? 'f ' : '') + (r.msg || (r.abs && on) ? '' : 'ex ') + (r.abs && !on ? 'ab ' : '') + (r.msg && r.status === '완료' && !on ? 'sn' : '');
      var cb = tr.querySelector('[data-c=sel]');
      cb.disabled = !r.msg && !r.abs; cb.checked = on;
      cb.title = r.status === '완료' ? (on ? '다시 보냅니다' : '이미 보낸 학생입니다. 체크하면 다시 보낼 수 있습니다') : (r.abs ? (on ? '결석 학생에게 보냅니다' : '결석 학생입니다. 체크하면 보낼 수 있습니다') : '');
      var gi = tr.querySelector('[data-c=grade]');
      gi.classList.toggle('bad', !!r.grade && !/^[A-Fa-f]$/.test(r.grade));
      gi.disabled = !!day.noHw;
      gi.placeholder = (!r.grade && !day.noHw) ? autoGrade(r) : '';
      tr.querySelector('[data-c=undone]').disabled = !!day.noHw;
      [['s1', 'r1'], ['s2', 'r2']].forEach(function (p) {
        var inp = tr.querySelector('[data-c=' + p[0] + ']'), v = r[p[0]], lim = sets[p[1]];
        var fl = !day.noTest && !isEmpty(v) && !isEmpty(lim) && !isNaN(parseFloat(v)) && num(v) <= num(lim);
        inp.disabled = !!day.noTest; inp.classList.toggle('fl', fl); inp.title = fl ? '재시험 (' + lim + '점 이하)' : '';
      });
      tr.querySelector('[data-c=st]').innerHTML = stHtml(r, on);
    });
    refreshTail(keepPane, rows.length ? '시험1 평균 ' + fmtAvg(avgE) + ' · 시험2 평균 ' + fmtAvg(avgF) : '', $('selAll'));
  }

  function card(r, i) {
    var b = bytes(r.msg);
    return '<div class="card"><h4>' + (i + 1) + '. ' + esc(r.name) + ' <span class="muted">' + (b > 90 ? 'LMS' : 'SMS') + ' ' + b + 'byte' + (r.status === '완료' ? ' · 이미 보냄' : '') + '</span></h4>' + esc(r.msg) + '</div>';
  }
  function showOne() {
    rightMode = 'one';
    var r = rows[focusIdx];
    if (!r) { $('pv').innerHTML = '<span class="muted">학생을 선택하면 문자 미리보기가 나옵니다.</span>'; return; }
    if (!r.msg && !r.abs) { $('pv').innerHTML = '<div class="card"><h4>' + esc(r.name) + '</h4><span class="muted">문자가 만들어지지 않습니다: ' + esc(r.why) + '</span></div>'; return; }
    $('pv').innerHTML = '<div class="card" style="white-space:normal"><h4>' + (focusIdx + 1) + '. ' + esc(r.name) + ' <span class="muted" data-k="eb"></span></h4>' +
      '<textarea data-k="edit" style="width:100%;min-height:280px;box-sizing:border-box;font:inherit;line-height:1.5;border:1px solid #ddd;border-radius:4px;padding:6px;resize:vertical">' + esc(r.msg) + '</textarea>' +
      '<div style="display:flex;gap:6px;align-items:center;margin-top:4px"><span class="muted" data-k="editNote"></span><span style="flex:1"></span><button data-k="revert">자동 문자로 되돌리기</button></div></div>';
    var ed = $('edit');
    function mark() {
      var b = bytes(r.msg), cu = !isEmpty(r.custom);
      $('eb').textContent = (b > 90 ? 'LMS' : 'SMS') + ' ' + b + 'byte' + (r.status === '완료' ? ' · 이미 보냄' : '');
      $('editNote').innerHTML = cu ? '<span style="color:#2a6fd6">✎ 직접 수정한 문자입니다.</span> 점수·과제를 바꿔도 이 문자는 그대로입니다.' : (r.abs && !r.auto ? '결석 학생입니다. 점수·과제를 입력하거나 여기에 보낼 문자를 직접 쓰세요.' : '문자를 여기서 직접 고칠 수 있습니다.');
      $('revert').style.display = cu ? '' : 'none';
      ed.style.borderColor = cu ? '#2a6fd6' : '#ddd';
    }
    ed.addEventListener('input', function () {
      var v = ed.value.replace(/\r\n?/g, '\n');
      r.custom = (v === r.auto) ? '' : v;
      saveDay(); refresh(true); mark();
    });
    $('revert').onclick = function () { r.custom = ''; saveDay(); refresh(); };
    mark();
  }
  function showAll() {
    rightMode = 'all';
    var list = rows.map(function (r, i) { return selected(r) ? card(r, i) : ''; }).join('');
    $('pv').innerHTML = list || '<span class="muted">선택된 문자가 없습니다.</span>';
  }

  function showConfirm() {
    rightMode = 'confirm';
    var targets = rows.filter(selected);
    var again = targets.filter(function (r) { return r.status === '완료'; }).length;
    var mode = isParentMode() ? '학부모' : '학생';
    $('pv').innerHTML =
      '<div style="background:#fff4f4;border:1px solid #f3c2c5;border-radius:6px;padding:10px;margin-bottom:10px;white-space:normal">' +
      '<b style="font-size:14px">' + targets.length + '명에게 각자의 문자를 보냅니다.</b><br>받는 사람: <b>' + mode + '</b> 연락처' +
      (again ? '<br><span style="color:#d33">이미 보낸 학생 ' + again + '명이 포함되어 있습니다.</span>' : '') +
      '<br>아래 내용을 확인한 뒤 <b>[지금 발송]</b>을 누르세요.' +
      '<div style="margin-top:8px;display:flex;gap:6px"><button class="pri" data-k="go">지금 발송</button><button data-k="cancel">취소</button></div></div>' +
      targets.map(function (r) { return card(r, rows.indexOf(r)); }).join('');
    $('go').onclick = function () { sendAll(targets); };
    $('cancel').onclick = function () { showOne(); };
  }

  function logRow(r) {
    if (nsMode) { return nsLogRow(r); }
    var avgE = average('s1'), avgF = average('s2');
    var e = day.noTest ? '' : (r.s1 || ''), f = day.noTest ? '' : (r.s2 || '');
    var g = day.noHw ? '숙제없음' : ((r.grade || '').trim().toUpperCase() || autoGrade(r));
    var fails = [];
    if (!isEmpty(e) && num(e) <= num(sets.r1)) { fails.push(sets.t1 || '시험1'); }
    if (!isEmpty(f) && num(f) <= num(sets.r2)) { fails.push(sets.t2 || '시험2'); }
    var now = new Date();
    return { d: msgDate, c: r.clsNm || '', n: r.name, g: g, u: day.noHw ? '' : (r.undone || ''),
      t1: sets.t1 || '', s1: e, m1: sets.m1 || '', a1: isEmpty(e) ? '' : fmtAvg(avgE),
      t2: sets.t2 || '', s2: f, m2: sets.m2 || '', a2: isEmpty(f) ? '' : fmtAvg(avgF),
      res: day.noTest ? '시험없음' : (fails.length ? '재시험: ' + fails.join(', ') : '통과'),
      msg: r.msg, at: dateStr(now) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes()) };
  }
  function addLog(list) {
    [false, true].forEach(function (ns) {
      var part = list.filter(function (o) { return !!o.ns === ns; });
      if (!part.length) { return; }
      var lg = (ns ? nsLoad : load)('log', {});
      part.forEach(function (o) { lg[o.d + '|' + o.c + '|' + o.n] = o; });
      var limit = dateStr(new Date(Date.now() - 400 * 864e5));
      Object.keys(lg).forEach(function (k) { if (lg[k].d < limit) { delete lg[k]; } });
      (ns ? nsSave : save)('log', lg);
    });
  }
  var logView = 'date', logPick = '';
  function logAll() { var lg = (nsMode ? nsLoad : load)('log', {}); return Object.keys(lg).map(function (k) { return lg[k]; }); }
  function clsShort(c) { return String(c || '').replace(/\([^)]*\)/g, '').trim(); }
  function cmpS(a, b) { return a < b ? -1 : a > b ? 1 : 0; }
  function byDateSort(a, b) { return cmpS(b.d, a.d) || cmpS(a.c, b.c) || cmpS(a.n, b.n); }
  function byNameSort(a, b) { return cmpS(a.n, b.n) || cmpS(a.c, b.c) || cmpS(b.d, a.d); }
  var CRC_T = null;
  function crc32(u) {
    if (!CRC_T) { CRC_T = []; for (var i = 0; i < 256; i++) { var c = i; for (var j = 0; j < 8; j++) { c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; } CRC_T[i] = c >>> 0; } }
    var x = 0xFFFFFFFF; for (var k = 0; k < u.length; k++) { x = CRC_T[(x ^ u[k]) & 255] ^ (x >>> 8); }
    return (x ^ 0xFFFFFFFF) >>> 0;
  }
  function zipBlob(files, type) {
    var enc = new TextEncoder(), parts = [], cen = [], off = 0, cs = 0;
    files.forEach(function (f) {
      var nm = enc.encode(f.n), dt = enc.encode(f.s), crc = crc32(dt);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(12, 0x21, true);
      h.setUint32(14, crc, true); h.setUint32(18, dt.length, true); h.setUint32(22, dt.length, true); h.setUint16(26, nm.length, true);
      parts.push(h.buffer, nm, dt);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(14, 0x21, true);
      c.setUint32(16, crc, true); c.setUint32(20, dt.length, true); c.setUint32(24, dt.length, true); c.setUint16(28, nm.length, true); c.setUint32(42, off, true);
      cen.push(c.buffer, nm); cs += 46 + nm.length;
      off += 30 + nm.length + dt.length;
    });
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cs, true); e.setUint32(16, off, true);
    return new Blob(parts.concat(cen, [e.buffer]), { type: type });
  }
  function xe(v) { return esc(String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')); }
  function sheetXml(head, keys, list, widths) {
    var L = 'ABCDEFGHI', num = ['s1', 's2'], LZ = L.charAt(head.length - 1);
    var row = function (vals, ri, hd) {
      return '<row r="' + ri + '">' + vals.map(function (v, ci) {
        var ref = L.charAt(ci) + ri, s = String(v === undefined || v === null ? '' : v).trim();
        if (!hd && num.indexOf(keys[ci]) >= 0 && s !== '' && isFinite(Number(s))) { return '<c r="' + ref + '"><v>' + Number(s) + '</v></c>'; }
        return '<c r="' + ref + '" t="inlineStr"' + (hd ? ' s="1"' : '') + '><is><t xml:space="preserve">' + xe(s) + '</t></is></c>';
      }).join('') + '</row>';
    };
    var body = [row(head, 1, true)].concat(list.map(function (o, i) { return row(keys.map(function (k) { return o[k]; }), i + 2, false); }));
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' +
      widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') +
      '</cols><sheetData>' + body.join('') + '</sheetData><autoFilter ref="A1:' + LZ + (list.length + 1) + '"/></worksheet>';
  }
  function downloadLog(list, label) {
    if (!list.length) { alert('다운로드할 기록이 없습니다.'); return; }
    var dl = list.slice().sort(byDateSort), nl = list.slice().sort(byNameSort);
    var tail = ['과제등급', '미완료과제', '시험1', '점수1', '시험2', '점수2'], tk = ['g', 'u', 't1', 's1', 't2', 's2'], tw = [9, 26, 16, 7, 16, 7];
    if (nsMode) { tail = ['과제등급', '미완료과제', '점수', '결과']; tk = ['g', 'u', 'sc', 'res']; tw = [9, 22, 60, 24]; }
    var LZ = 'ABCDEFGHI'.charAt(tail.length + 2);
    var ns = 'http://schemas.openxmlformats.org/', xh = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    var ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    var fd = function (i, nm, n) { return '<definedName name="_xlnm._FilterDatabase" localSheetId="' + i + '" hidden="1">\'' + nm + '\'!$A$1:$' + LZ + '$' + (n + 1) + '</definedName>'; };
    var files = [
      { n: '[Content_Types].xml', s: xh + '<Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="' + ct + 'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + ct + 'worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="' + ct + 'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + ct + 'styles+xml"/></Types>' },
      { n: '_rels/.rels', s: xh + '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + ns + 'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
      { n: 'xl/workbook.xml', s: xh + '<workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + ns + 'officeDocument/2006/relationships"><sheets><sheet name="날짜별" sheetId="1" r:id="rId1"/><sheet name="이름별" sheetId="2" r:id="rId2"/></sheets><definedNames>' + fd(0, '날짜별', dl.length) + fd(1, '이름별', nl.length) + '</definedNames></workbook>' },
      { n: 'xl/_rels/workbook.xml.rels', s: xh + '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + ns + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + ns + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="' + ns + 'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
      { n: 'xl/styles.xml', s: xh + '<styleSheet xmlns="' + ns + 'spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>' },
      { n: 'xl/worksheets/sheet1.xml', s: sheetXml(['날짜', '반', '이름'].concat(tail), ['d', 'c', 'n'].concat(tk), dl, [12, 20, 10].concat(tw)) },
      { n: 'xl/worksheets/sheet2.xml', s: sheetXml(['이름', '반', '날짜'].concat(tail), ['n', 'c', 'd'].concat(tk), nl, [10, 20, 12].concat(tw)) }
    ];
    var a = document.createElement('a');
    a.href = URL.createObjectURL(zipBlob(files, ct + 'sheet'));
    a.download = (nsMode ? '내신기록_' : '성취도기록_') + label + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(a.href); }, 2000);
  }
  function logTable(list, first) {
    var has2 = list.some(function (o) { return o.t2 || o.s2; });
    var cols = nsMode ? first.concat([['g', '과제등급'], ['u', '미완료과제'], ['sc', '점수'], ['res', '결과']]) : first.concat([['g', '과제등급'], ['u', '미완료과제'], ['t1', '시험1'], ['s1', '점수1']], has2 ? [['t2', '시험2'], ['s2', '점수2']] : []);
    return '<table><thead><tr>' + cols.map(function (c) { return '<th>' + c[1] + '</th>'; }).join('') + '</tr></thead><tbody>' +
      list.map(function (o) { return '<tr>' + cols.map(function (c) { return '<td>' + esc(c[0] === 'c' ? clsShort(o.c) : o[c[0]]) + '</td>'; }).join('') + '</tr>'; }).join('') + '</tbody></table>';
  }
  function showLog() {
    rightMode = 'log';
    var cur = {};
    rows.forEach(function (r) { var c = clsShort(r.clsNm); if (c) { cur[c] = 1; } });
    var curNames = Object.keys(cur), multi = curNames.length > 1, clsLabel = curNames.join(', ');
    var all = logAll().filter(function (o) { return cur[clsShort(o.c)]; }), groups = [], seen = {}, opts = {};
    var isD = logView === 'date', keyOf = function (o) { return isD ? o.d : o.n + '|' + o.c; };
    all.forEach(function (o) { opts[keyOf(o)] = isD ? o.d : o.n + ' (' + clsShort(o.c) + ')'; });
    if (logPick && !opts[logPick]) { logPick = ''; }
    all.slice().sort(isD ? byDateSort : byNameSort).forEach(function (o) {
      var k = keyOf(o); if (logPick && k !== logPick) { return; }
      if (!seen[k]) { seen[k] = { k: k, t: opts[k], list: [] }; groups.push(seen[k]); }
      seen[k].list.push(o);
    });
    var optKeys = Object.keys(opts).sort(isD ? function (a, b) { return cmpS(b, a); } : function (a, b) { return cmpS(opts[a], opts[b]); });
    $('pv').innerHTML = '<div style="white-space:normal"><div style="display:flex;align-items:center;gap:6px;margin-bottom:8px;flex-wrap:wrap"><b style="font-size:14px">' + (nsMode ? '내신 발송 기록' : '발송 기록') + '</b>' + (clsLabel ? '<span class="muted">' + esc(clsLabel) + '</span>' : '') +
      '<button data-k="lvD"' + (isD ? ' class="pri"' : '') + '>날짜별</button><button data-k="lvN"' + (isD ? '' : ' class="pri"') + '>이름별</button>' +
      '<select data-k="lvPick"><option value="">' + (isD ? '전체 날짜' : '전체 학생') + '</option>' + optKeys.map(function (k) { return '<option value="' + esc(k) + '"' + (k === logPick ? ' selected' : '') + '>' + esc(opts[k]) + '</option>'; }).join('') + '</select>' +
      '<span style="flex:1"></span>' + (all.length ? '<button data-k="logAll">전체 엑셀</button>' : '') + '<button data-k="logClose">닫기</button></div>' +
      (all.length ? groups.map(function (g, i) {
        return '<div style="display:flex;align-items:center;margin:12px 0 4px"><b>' + esc(g.t) + '</b><span class="muted" style="margin-left:6px">' + g.list.length + (isD ? '명' : '회') + '</span><span style="flex:1"></span><button data-g="' + i + '">' + (isD ? '이 날짜 엑셀' : '이 학생 엑셀') + '</button></div>' +
          logTable(g.list, isD ? (multi ? [['c', '반'], ['n', '이름']] : [['n', '이름']]) : [['d', '날짜']]);
      }).join('') + '<div class="muted" style="margin-top:8px">지금 선택한 반의 기록만 보입니다. 엑셀 파일에는 날짜별·이름별 시트가 있고, 제목 줄의 ▼ 버튼으로 날짜·이름 등 원하는 칸으로 정렬하거나 골라 볼 수 있습니다. 이 컴퓨터에 1년간 보관됩니다.</div>'
        : '<div class="muted" style="padding:20px;text-align:center">' + (clsLabel ? '이 반의 발송 기록이 아직 없습니다. 도우미로 문자를 보내면 학생별 성취도가 날짜별로 쌓입니다.' : '반을 먼저 선택하면 그 반의 발송 기록이 보입니다.') + '</div>') + '</div>';
    $('lvD').onclick = function () { if (!isD) { logView = 'date'; logPick = ''; showLog(); } };
    $('lvN').onclick = function () { if (isD) { logView = 'name'; logPick = ''; showLog(); } };
    $('lvPick').onchange = function () { logPick = this.value; showLog(); };
    if ($('logAll')) { $('logAll').onclick = function () { downloadLog(all, curNames.join('+') + '_전체_' + TODAY); }; }
    $('logClose').onclick = function () { showOne(); };
    $('pv').querySelectorAll('button[data-g]').forEach(function (b) { b.onclick = function () { var g = groups[+b.getAttribute('data-g')]; downloadLog(g.list, curNames.join('+') + '_' + (isD ? g.k : g.list[0].n)); }; });
  }

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function sendAll(targets, retried) {
    var c = getCtrl(), v = c.getView(), grid = getGrid(), st = grid.getStore(), ta = getSmsTa();
    if (v.down('#msg002_01_selectAd').getValue()) { alert('[광고문자선택]이 켜져 있습니다. 끄고 다시 시도해 주세요.'); return; }
    /* 발신자번호는 항상 학원 번호(휴대폰 010… 이 아닌 번호)로 고릅니다.
       iMS는 화면을 열 때 지점 번호(#msg002_01_deptSeq)로 발신자번호 목록을 따로 불러오고, 설정에 따라 아무 번호도 골라 두지 않습니다.
       목록이 비어 있으면 지점 번호로 목록을 다시 불러온 뒤 한 번 더 시도합니다. */
    var sn = v.down('#msg002_01_cb_senderNumber');
    var isMobile = function (x) { return /^01\d/.test(String(x || '').replace(/\D/g, '')); };
    var acad = null;
    try {
      var ds = sn.getStore(), recs = ds.getRange();
      if (!recs.length && ds.getData().getSource && ds.getData().getSource()) { recs = ds.getData().getSource().getRange(); }
      acad = recs.filter(function (r) { var d = r.get(sn.valueField); return d && !isMobile(d); })[0] || null;
      if (acad && sn.getValue() !== acad.get(sn.valueField)) { sn.setValue(acad.get(sn.valueField)); }
    } catch (e) {}
    if (!acad && !retried) {
      try {
        var dsq = v.down('#msg002_01_deptSeq'), dept = dsq ? dsq.getValue() : null;
        if (!dept || String(dept) === '-1') { var hd = Q('combobox[itemId=dept]'); dept = hd ? hd.getValue() : null; if (dsq && dept) { dsq.setValue(dept); } }
        if (dept) {
          sn.getStore().clearFilter();
          sn.getStore().load({ params: { deptSeq: dept }, callback: function () { setTimeout(function () { sendAll(targets, true); }, 400); } });
          return;
        }
      } catch (e) {}
    }
    if (!sn.getValue() && sn.getRawValue()) { try { var byLabel = sn.findRecordByDisplay(sn.getRawValue()); if (byLabel) { sn.setValue(byLabel.get(sn.valueField)); } } catch (e) {} }
    if (!sn.getValue()) { alert('발신자번호가 선택되지 않았습니다. iMS 문자 화면의 발신자번호 칸에서 학원 번호(02-…)를 골라 주세요.'); return; }
    if (isMobile(sn.getValue()) && !confirm('학원 번호를 찾지 못해 휴대폰 번호(' + sn.getRawValue() + ')로 보내집니다. 계속할까요?')) { return; }
    var reserv = v.down('#msg002_01_reservation').getValue();
    if (reserv && !c.checkReservation()) { return; }
    var parent = isParentMode();
    sending = true; stopFlag = false;
    var done = 0, ok = 0, bad = 0, logs = [];
    $('pv').innerHTML = '<div style="padding:10px;white-space:normal"><b data-k="prog"></b><div class="muted" data-k="progName"></div><button data-k="stop" style="margin-top:8px">중지</button></div>';
    $('stop').onclick = function () { stopFlag = true; $('stop').disabled = true; $('stop').textContent = '이번 학생까지만 보내고 멈춥니다'; };
    refresh();
    (async function () {
      for (var i = 0; i < targets.length; i++) {
        if (stopFlag) { break; }
        var r = targets[i];
        $('prog').textContent = (i + 1) + ' / ' + targets.length + ' 보내는 중…';
        $('progName').textContent = r.name;
        var phone = parent ? r.rec.get('receiverParentPhone') : r.rec.get('receiverPhone');
        if (!c.checkReceiverPhone(phone)) {
          r.status = '실패'; r.reason = '연락처가 없거나 형식이 맞지 않습니다'; r.sel = false; bad++; done++;
          saveDay(); refresh(); continue;
        }
        st.each(function (x) { var want = x === r.rec; if (!!x.get('checked') !== want) { x.set('checked', want); } });
        r.rec.set('progress', null); r.rec.set('reasonStr', '');
        ta.setValue(r.msg);
        try { c.sendMessage(); } catch (e) { r.rec.set('progress', 2); r.rec.set('reasonStr', String(e && e.message || e)); }
        for (var w = 0; w < 30 && r.rec.get('progress') !== 1 && r.rec.get('progress') !== 2; w++) { await sleep(200); }
        var p = r.rec.get('progress');
        if (p === 1) { r.status = '완료'; r.reason = ''; ok++; var lr = logRow(r); logs.push(lr); addLog([lr]); }
        else if (p === 2) { r.status = '실패'; r.reason = r.rec.get('reasonStr') || ''; bad++; }
        else { r.status = '확인필요'; r.reason = '결과를 받지 못했습니다. 발송이력확인에서 확인하세요'; bad++; }
        r.sel = undefined; done++;
        saveDay(); refresh();
        await sleep(400);
      }
      st.each(function (x) { if (x.get('checked')) { x.set('checked', false); } });
      st.commitChanges();
      ta.setValue('');
      try { c.CheckStateSendBtn(); } catch (e) {}
      sending = false;
      if (window.opener) {
        try { window.opener.postMessage({ type: 'jlsSmsStatus', clsSeq: curCls, ns: nsMode, msgDate: msgDate, rows: targets.map(function (r) { return { seq: r.key, name: r.name, status: r.status, reason: r.reason }; }), logs: logs }, IMST); } catch (e) {}
      }
      rightMode = 'done';
      refresh();
      $('pv').innerHTML = '<div style="padding:10px;white-space:normal"><b style="font-size:15px">' + (stopFlag ? '중지했습니다.' : '발송을 마쳤습니다.') + '</b><br>' +
        '성공 <b style="color:#2e9e44">' + ok + '</b>명 · 실패/확인필요 <b style="color:#d33">' + bad + '</b>명' + (targets.length - done ? ' · 보내지 않음 ' + (targets.length - done) + '명' : '') +
        (bad ? '<br><span class="muted">실패한 학생은 상태 칸에 마우스를 올리면 사유가 보입니다. 확인 후 다시 선택해 보낼 수 있습니다.</span>' : '') + '</div>';
    })();
  }

  function normSch(s) { return String(s || '').replace(/\s+/g, '').replace('중앙대학교사범대학부속', '중대부').replace('여자중', '여중').replace(/학교$/, ''); }
  function schLabel(s) { return String(s || '').replace(/\s+/g, '').replace('중앙대학교사범대학부속', '중대부').replace(/학교$/, ''); }
  function gradeNo(s) { var m = String(s || '').match(/([1-3])/); return m ? m[1] : ''; }
  function clsGrade(nm) {
    var s = String(nm || ''), m = s.match(/중\s*등?\s*([1-3])/) || s.match(/([1-3])\s*학년/), g = m ? parseInt(m[1], 10) : 0;
    if (/^\d{4}-12-/.test(String(msgDate || TODAY))) {
      if (g) { g -= 1; } else if (/고\s*등?\s*1/.test(s)) { g = 3; }
    }
    return g >= 1 && g <= 3 ? String(g) : '';
  }
  function normUnit(u) {
    u = String(u || '').trim();
    var m = u.match(/^(?:sl|special|스페셜)\D*(\d*)/i);
    if (m) { return 'SL' + (m[1] || ''); }
    m = u.match(/(\d+)/);
    return m ? m[1] + '과' : u;
  }
  function unitOrder(u) { return u.indexOf('SL') === 0 ? 100 + (parseInt(u.slice(2), 10) || 0) : (parseInt(u, 10) || 0); }
  function parseRange(t) {
    var out = [];
    (String(t || '').match(/(?:sl|special|스페셜)\s*\d*|\d+\s*[-~]\s*\d+|\d+/gi) || []).forEach(function (tk) {
      var m = tk.match(/^(\d+)\s*[-~]\s*(\d+)$/);
      if (m) { for (var i = +m[1]; i <= +m[2] && i - m[1] < 20; i++) { out.push(i + '과'); } }
      else { out.push(normUnit(tk)); }
    });
    return out.filter(function (u, i) { return u && out.indexOf(u) === i; });
  }
  function parseScore(v, mx) {
    v = String(v === undefined || v === null ? '' : v).trim();
    if (!v) { return { e: true }; }
    var m = v.match(/^(\d+(?:\.\d+)?)\s*(?:\/\s*(\d+(?:\.\d+)?))?$/);
    if (!m) { return { bad: '숫자나 20/25 형식으로 쓰세요' }; }
    var M = m[2] || mx;
    if (isEmpty(M) || isNaN(parseFloat(M))) { return { bad: '만점이 없습니다. 20/25처럼 만점을 함께 쓰세요' }; }
    if (num(m[1]) > num(M)) { return { bad: '점수가 만점(' + M + ')보다 큽니다' }; }
    var lim = autoRetest(M);
    return { s: m[1], m: String(M), lim: lim, own: !!m[2], fail: num(m[1]) <= num(lim) };
  }
  function cv(c) { if (!c || c.v === null || c.v === undefined) { return ''; } return typeof c.v === 'number' ? String(c.v) : String(c.v).trim(); }
  function gviz(sh, range, cb) {
    var base = 'https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/gviz/tq?headers=1&sheet=' + encodeURIComponent(sh) + '&range=' + range;
    var parse = function (t) { return JSON.parse(t.slice(t.indexOf('(') + 1, t.lastIndexOf(')'))); };
    var jsonp = function () {
      var id = '__jlsNs' + Date.now() + Math.floor(Math.random() * 1e4), s = document.createElement('script'), fin;
      var tm = setTimeout(function () { fin(null); }, 7000);
      fin = function (d) { if (!s) { return; } clearTimeout(tm); try { delete window[id]; } catch (e) { window[id] = undefined; } s.remove(); s = null; cb(d); };
      window[id] = function (d) { fin(d); };
      s.onerror = function () { fin(null); };
      s.src = base + '&tqx=responseHandler:' + id;
      document.head.appendChild(s);
    };
    if (!window.fetch) { jsonp(); return; }
    fetch(base + '&tqx=out:json&t=' + Date.now(), { cache: 'no-store' }).then(function (r) { if (!r.ok) { throw 0; } return r.text(); }).then(function (t) { cb(parse(t)); }).catch(jsonp);
  }
  function parseMj(t) {
    var lab = (t.cols || []).map(function (c) { return String(c.label || '').replace(/\s+/g, ''); });
    var idx = ITEMS.map(function (it, i) { var k = lab.indexOf(it); return k >= 0 ? k : 3 + i; });
    return (t.rows || []).map(function (rw) {
      var c = rw.c || [], m = {};
      ITEMS.forEach(function (it, i) { var v = cv(c[idx[i]]); if (v !== '') { m[it] = v; } });
      return { g: gradeNo(cv(c[0])), p: cv(c[1]), u: normUnit(cv(c[2])), m: m };
    }).filter(function (x) { return x.p && x.u; });
  }
  function parseSc(t) {
    return (t.rows || []).map(function (rw) { var c = rw.c || []; return { s: cv(c[0]), g: gradeNo(cv(c[1])), p: cv(c[2]), r: cv(c[3]), t: cv(c[4]) }; }).filter(function (x) { return x.s; });
  }
  function loadSheet() {
    $('nsSheet').textContent = '구글 시트에서 만점표·학교표를 읽는 중…';
    var got = {}, left = 2;
    var fin = function () {
      if (--left) { return; }
      if (got.mj && got.sc) {
        var d = new Date();
        sheet = { at: (d.getMonth() + 1) + '/' + d.getDate() + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()), mj: got.mj, sc: got.sc };
        nsSave('sheet', sheet); sheetErr = '';
      } else {
        sheetErr = '구글 시트를 읽지 못했습니다. 시트 공유가 "링크가 있는 모든 사용자 · 뷰어"인지 확인해 주세요.' + (sheet.at ? ' 지금은 마지막으로 읽은 표(' + sheet.at + ')를 씁니다.' : '');
      }
      applySheet();
    };
    var viaGviz = function () { gviz('만점표', 'A3:K', function (r) { got.mj = r && r.status === 'ok' && r.table ? parseMj(r.table) : null; fin(); }); };
    if (!window.fetch) { viaGviz(); }
    else {
      fetch('https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/export?format=csv&gid=' + MJ_GID + '&t=' + Date.now(), { cache: 'no-store' })
        .then(function (r) { if (!r.ok) { throw 0; } return r.text(); })
        .then(function (t) { var tb = csvTable(t); if (!tb) { throw 0; } var m = parseMj(tb); if (!m.length) { throw 0; } got.mj = m; fin(); })
        .catch(viaGviz);
    }
    gviz('학교표', 'A1:E', function (r) { got.sc = r && r.status === 'ok' && r.table ? parseSc(r.table) : null; fin(); });
  }
  var sheetTried = false;
  function sheetNote() {
    $('nsSheet').innerHTML = (sheet.at ? '만점표·학교표: ' + esc(sheet.at) + ' 읽음 (학교 ' + (sheet.sc || []).length + '줄 · 만점 ' + (sheet.mj || []).length + '줄)' : '') +
      (sheetErr ? ' <span style="color:#d33">' + esc(sheetErr) + '</span>' : '') + ' <a href="https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/edit" target="_blank">시트 열기</a>';
  }
  function applySheet() {
    mjIdx = {};
    (sheet.mj || []).forEach(function (x) { var k = x.p + '|' + x.u; mjIdx[x.g + '|' + k] = x.m; if (!mjIdx['|' + k]) { mjIdx['|' + k] = x.m; } });
    nrows.forEach(nsAssign); sortNs();
    sheetNote();
    if (nsMode) { renderNs(); refresh(); }
  }
  function schInfo(r) {
    var nm = normSch(r.school);
    if (!nm || !sheet.sc) { return null; }
    var hit = sheet.sc.filter(function (x) { return normSch(x.s) === nm; });
    if (!hit.length) { return null; }
    var g = clsGrade(r.clsNm);
    return hit.filter(function (x) { return g && x.g === g; })[0] || hit[0];
  }
  function maxOf(r, u, it) {
    if (!r.pub) { return ''; }
    var m = mjIdx[r.gNo + '|' + r.pub + '|' + u] || mjIdx['|' + r.pub + '|' + u];
    return m && m[it] !== undefined ? m[it] : '';
  }
  function nsAssign(r) {
    r.school = schMap[r.key] || r.sch0 || '';
    var si = schInfo(r);
    r.known = !!si; r.pub = si ? si.p : ''; r.range = si ? si.r : ''; r.gNo = si ? si.g : clsGrade(r.clsNm);
    r.autoUnits = parseRange(r.range || nsSet.defRange);
    var us = r.autoUnits.filter(function (u) { return r.hide.indexOf(u) < 0; });
    r.extra.forEach(function (u) { if (us.indexOf(u) < 0) { us.push(u); } });
    r.units = us.sort(function (a, b) { return unitOrder(a) - unitOrder(b); });
  }
  function sortNs() {
    var fk = nsMode && rows[focusIdx] ? rows[focusIdx].key : '';
    nrows.sort(function (a, b) { return cmpS(a.pub ? 0 : 1, b.pub ? 0 : 1) || cmpS(a.pub, b.pub) || cmpS(schLabel(a.school), schLabel(b.school)) || cmpS(a.name, b.name); });
    if (fk) { nrows.forEach(function (r, i) { if (r.key === fk) { focusIdx = i; } }); }
  }
  function applySchools() {
    nrows.forEach(function (r) { var s = schMap[r.key]; if (s) { r.sch0 = s; } nsAssign(r); });
    sortNs();
    if (nsMode) { renderNs(); refresh(); }
  }
  function loadNs(studs, clsVal) {
    if (clsVal !== nsCls) { nsCls = clsVal; nsUnitSet = false; }
    nsKey = clsVal ? 'day:' + msgDate + ':' + clsVal : '';
    nsSetKey = setKey;
    nsSet = nsSetKey ? nsLoad(nsSetKey, {}) : {};
    nday = nsKey ? nsLoad(nsKey, { rows: {} }) : { rows: {} };
    var sm = nsLoad('school', {}), gAbs = {};
    grows.forEach(function (g) { gAbs[g.key] = !!g.abs; });
    nrows = studs.map(function (s) {
      var d = (nday.rows || {})[s.key] || {}, st = d.st || {}, c = st[msgDate] || {};
      if (s.school) { schMap[s.key] = s.school; }
      return { key: s.key, rec: s.rec, name: s.name, clsNm: s.clsNm, abs: gAbs[s.key], sch0: s.school || '', schSel: d.schSel || sm[s.key] || '',
        grade: d.grade || '', undone: d.undone || '', sc: d.sc || {}, extra: d.extra || [], hide: d.hide || [], custom: d.custom || '',
        st: st, sel: c.sel, status: c.status || '', reason: c.reason || '', msg: '', why: '' };
    });
    nrows.forEach(nsAssign); sortNs();
    $('nsNoHw').checked = !!nday.noHw; $('nsNoTest').checked = !!nday.noTest;
    $('nsDefRange').value = nsSet.defRange || '';
    $('nsCname').value = nday.cname || '';
  }
  function saveNs() {
    var o = { noHw: nday.noHw, noTest: nday.noTest, cname: nday.cname || '', msgDate: msgDate, rows: {} };
    nrows.forEach(function (r) { stashSt(r); o.rows[r.key] = { name: r.name, abs: !!r.abs, grade: r.grade, undone: r.undone, sc: r.sc, extra: r.extra, hide: r.hide, schSel: r.schSel || '', custom: r.custom || '', st: r.st, sel: r.sel, status: r.status, reason: r.reason }; });
    nday = o;
    if (nsKey) { nsSave(nsKey, o); }
  }
  function importNs(src) {
    var rs = src.rows || {}, byName = {}, n = 0;
    Object.keys(rs).forEach(function (k) { var s = rs[k]; if (s && s.name) { (byName[s.name] = byName[s.name] || []).push(s); } });
    nday.noHw = !!src.noHw; nday.noTest = !!src.noTest;
    nrows.forEach(function (r) {
      var s = rs[r.key] || ((byName[r.name] || []).length === 1 ? byName[r.name][0] : null);
      if (!s) { return; }
      r.grade = s.grade || ''; r.undone = s.undone || ''; r.sc = s.sc || {}; r.extra = s.extra || []; r.hide = s.hide || []; r.custom = s.custom || ''; r.schSel = s.schSel || r.schSel;
      if (s.sel === false) { r.sel = false; }
      if (Object.keys(r.sc).length || r.grade || r.undone) { n++; }
      nsAssign(r);
    });
    var at = attMap; nrows.forEach(function (r) { if (at[r.key]) { r.abs = at[r.key] === 'CLB001'; } });
    sortNs();
    $('nsNoHw').checked = !!nday.noHw; $('nsNoTest').checked = !!nday.noTest;
    return n;
  }
  function nsTpl(k) { return (nsTplAll[acct || '_'] || {})[k] || NSDEF[k]; }
  function buildNs(r) {
    var g = (r.grade || '').trim().toUpperCase(), lines = [], fails = [], bad = '';
    if (!g) { g = autoGrade(r); }
    if (!nday.noTest) {
      r.units.forEach(function (u) {
        ITEMS.forEach(function (it) {
          var mo = maxOf(r, u, it);
          if (isOff(mo)) { return; }
          var p = parseScore(r.sc[u + '|' + it], mo);
          if (p.e) { return; }
          if (p.bad) { bad = bad || (u + ' ' + it + ': ' + p.bad); return; }
          var lb = it === '직접입력' && (nday.cname || '').trim() ? nday.cname.trim() : it;
          lines.push({ l: u + ' ' + lb, s: p.s, m: p.m });
          if (p.fail) { fails.push(u + ' ' + lb); }
        });
      });
    }
    if (bad) { return { msg: '', why: bad, lines: [] }; }
    var noExam = !lines.length, noHw = !!nday.noHw, k;
    if (noHw && noExam) { return { msg: '', why: nday.noTest ? '숙제·시험 없음' : '점수 없음', lines: [] }; }
    if (noHw) { k = fails.length ? 'H' : 'G'; }
    else if (g === 'A') { k = noExam ? 'E' : (fails.length ? 'B' : 'A'); }
    else if (/^[B-F]$/.test(g)) { k = noExam ? 'F' : (fails.length ? 'C' : 'D'); }
    else { return { msg: '', why: g ? '과제등급은 A~F' : '과제등급 없음', lines: [] }; }
    var arr = nsTpl(k).split('\n').filter(function (l) { return !/^\s*[⑥⑨⑫⑯⑲㉒㉕]/.test(l); });
    var pi = -1;
    arr.forEach(function (l, i) { if (pi < 0 && l.indexOf('③') >= 0) { pi = i; } });
    if (pi >= 0) {
      var pat = arr[pi];
      Array.prototype.splice.apply(arr, [pi, 1].concat(lines.map(function (x) { return rep(rep(rep(pat, '③', x.l), '④', x.s), '⑤', x.m); })));
    }
    var m = arr.join('\n');
    m = rep(m, '①', cfg.teacher);
    m = rep(m, '②', shortName(r.name));
    m = rep(m, 'ⓐ', msgDate);
    m = rep(m, '⑮', fails.join(', '));
    m = rep(m, '㉛', r.undone);
    m = rep(m, '㉜', g);
    return { msg: m, why: '', tplKey: k, lines: lines, fails: fails, noExam: noExam };
  }
  function nsLogRow(r) {
    var g = nday.noHw ? '숙제없음' : ((r.grade || '').trim().toUpperCase() || autoGrade(r)), now = new Date(), b = buildNs(r);
    return { ns: 1, d: msgDate, c: r.clsNm || '', n: r.name, g: g, u: nday.noHw ? '' : (r.undone || ''),
      sc: (b.lines || []).map(function (x) { return x.l + ' ' + x.s + '/' + x.m; }).join(', '),
      res: nday.noTest || !(b.lines || []).length ? '시험없음' : ((b.fails || []).length ? '재시험: ' + b.fails.join(', ') : '통과'),
      msg: r.msg, at: dateStr(now) + ' ' + pad(now.getHours()) + ':' + pad(now.getMinutes()) };
  }
  var PUBC = ['#e3f4ec', '#fdefd6', '#ebe9fc', '#e4effb', '#fbe7ef', '#edf4e0', '#f3ece4'];
  function renderNs() {
    var tb = $('ntb'), all = {}, pubs = [];
    nrows.forEach(function (r) { r.units.forEach(function (u) { all[u] = 1; }); if (r.pub && pubs.indexOf(r.pub) < 0) { pubs.push(r.pub); } });
    var ul = Object.keys(all).sort(function (a, b) { return unitOrder(a) - unitOrder(b); });
    if (!nsUnitSet) { nsUnit = ul[0] || ''; }
    if (nsUnit && !all[nsUnit]) { nsUnit = ''; }
    $('nsChips').innerHTML = '<span class="chip' + (nsUnit ? '' : ' on') + '" data-u="">전체</span>' + ul.map(function (u) { return '<span class="chip' + (u === nsUnit ? ' on' : '') + '" data-u="' + esc(u) + '">' + esc(u) + '</span>'; }).join('');
    sheetNote();
    if (!nrows.length) { tb.innerHTML = ''; $('nsEmpty').style.display = 'block'; $('nsEmpty').innerHTML = emptyText(); return; }
    $('nsEmpty').style.display = 'none';
    tb.innerHTML = nrows.map(function (r, i) {
      var us = r.units.filter(function (u) { return !nsUnit || u === nsUnit; }), n = Math.max(us.length, 1);
      var bg = r.pub ? PUBC[pubs.indexOf(r.pub) % PUBC.length] : '#fff';
      var sel = '<div style="white-space:nowrap;font-weight:bold">' + (r.school ? esc(schLabel(r.school)) + (r.pub ? '(' + esc(r.pub.replace(/[()\s]/g, '')) + ')' : '') : '<span class="muted">학교 정보 없음</span>') + '</div>';
      var head = '<td rowspan="' + n + '" class="cb"><input type="checkbox" data-c="sel"></td><td rowspan="' + n + '" class="nm" style="white-space:nowrap">' + esc(r.name) + '</td>' +
        '<td rowspan="' + n + '" style="background:' + bg + ';text-align:center">' + sel + '<div class="pb">' + (r.pub ? esc(r.range) : (r.school ? '<span style="color:#d33">학교표에 없음</span>' : '')) + '</div></td>' +
        '<td rowspan="' + n + '"><input type="text" data-c="grade" maxlength="1" style="min-width:34px;text-align:center" value="' + esc(r.grade) + '"></td>' +
        '<td rowspan="' + n + '"><input type="text" data-c="undone" value="' + esc(r.undone) + '" placeholder="예: 백발풀이"></td>';
      var tail = '<td rowspan="' + n + '" class="st" data-c="st"></td>';
      if (!us.length) {
        return '<tr data-i="' + i + '" class="top">' + head + '<td class="u"><span class="ad" data-c="addu" title="단원 추가">＋ 단원</span></td><td colspan="8" class="muted">' + (r.units.length ? '이 단원은 시험범위가 아닙니다' : '시험범위 단원이 없습니다. ＋ 단원을 누르거나 과제만 입력하세요.') + '</td>' + tail + '</tr>';
      }
      return us.map(function (u, j) {
        return '<tr data-i="' + i + '"' + (j === 0 ? ' class="top"' : '') + '>' + (j === 0 ? head : '') +
          '<td class="u">' + esc(u) + '<span class="ic" data-c="rmu" data-u="' + esc(u) + '" title="이 학생에서 ' + esc(u) + ' 빼기">×</span>' + (j === us.length - 1 ? '<span class="ad" data-c="addu" title="이 학생에게 단원 추가">＋</span>' : '') + '</td>' +
          ITEMS.map(function (it) { return '<td style="text-align:center"><span class="scw"><input type="text" class="sc" data-c="sc" data-u="' + esc(u) + '" data-it="' + it + '" value="' + esc(r.sc[u + '|' + it] || '') + '"><i class="mx"></i></span></td>'; }).join('') +
          (j === 0 ? tail : '') + '</tr>';
      }).join('');
    }).join('');
  }
  function refreshNs(keepPane) {
    var tb = $('ntb');
    rows.forEach(function (r, i) {
      var b = buildNs(r);
      r.auto = b.msg; r.why = b.why;
      r.msg = ((b.msg || r.abs) && !isEmpty(r.custom)) ? r.custom : b.msg;
      var trs = tb.querySelectorAll('tr[data-i="' + i + '"]');
      if (!trs.length) { return; }
      var on = checkedBox(r);
      var cl = (i === focusIdx ? 'f ' : '') + (r.msg || (r.abs && on) ? '' : 'ex ') + (r.abs && !on ? 'ab ' : '') + (r.msg && r.status === '완료' && !on ? 'sn' : '');
      trs.forEach(function (tr, j) { tr.className = (j === 0 ? 'top ' : '') + cl; });
      var cb = trs[0].querySelector('[data-c=sel]');
      cb.disabled = !r.msg && !r.abs; cb.checked = on;
      cb.title = r.status === '완료' ? (on ? '다시 보냅니다' : '이미 보낸 학생입니다. 체크하면 다시 보낼 수 있습니다') : (r.abs ? (on ? '결석 학생에게 보냅니다' : '결석 학생입니다. 체크하면 보낼 수 있습니다') : '');
      var gi = trs[0].querySelector('[data-c=grade]');
      gi.classList.toggle('bad', !!r.grade && !/^[A-Fa-f]$/.test(r.grade));
      gi.disabled = !!nday.noHw; gi.placeholder = (!r.grade && !nday.noHw) ? autoGrade(r) : '';
      trs[0].querySelector('[data-c=undone]').disabled = !!nday.noHw;
      tb.querySelectorAll('tr[data-i="' + i + '"] input.sc').forEach(function (inp) {
        var u = inp.getAttribute('data-u'), it = inp.getAttribute('data-it'), mx = maxOf(r, u, it);
        inp.classList.toggle('off', isOff(mx));
        if (isOff(mx)) { inp.placeholder = ''; inp.nextSibling.textContent = ''; inp.classList.remove('bad', 'fl'); inp.title = '만점표에 - 또는 0으로 적혀 있어 시험이 없는 칸입니다'; inp.disabled = true; return; }
        var p = parseScore(r.sc[u + '|' + it], mx);
        inp.placeholder = mx ? '/' + mx : '—';
        var v = String(r.sc[u + '|' + it] || '');
        inp.nextSibling.textContent = mx && v && v.indexOf('/') < 0 ? '/' + mx : '';
        inp.classList.toggle('bad', !!p.bad); inp.classList.toggle('fl', !!p.fail);
        inp.title = p.bad ? p.bad : (p.fail ? '재시험 (' + p.lim + '점 이하)' : (mx ? '만점 ' + mx + '점 · 다르면 20/25처럼 쓰세요' : '만점표에 없음 · 20/25처럼 점수/만점으로 쓰세요'));
        inp.disabled = !!nday.noTest;
      });
      var html = stHtml(r, on);
      if (r.msg && b.noExam && !nday.noTest && !r.custom) { html += ' <span class="muted" title="시험 점수가 없어 과제 문자만 갑니다">과제만</span>'; }
      trs[0].querySelector('[data-c=st]').innerHTML = html;
    });
    refreshTail(keepPane, rows.length ? (sheet.at ? '만점표 ' + sheet.at + ' 읽음' : '만점표 없음') : '', $('nsAll'));
  }
  function setTab(ns) {
    if (sending || nsMode === ns) { return; }
    saveDay();
    nsMode = ns; cfg.tab = ns ? 'ns' : ''; save('cfg', cfg);
    box.classList.toggle('ns', ns);
    $('tabG').className = ns ? '' : 'on'; $('tabN').className = ns ? 'on' : '';
    $('gen').style.display = ns ? 'none' : 'flex'; $('nsp').style.display = ns ? 'flex' : 'none';
    $('genChk').style.display = ns ? 'none' : 'inline-flex'; $('nsChk').style.display = ns ? 'inline-flex' : 'none';
    $('genHelp').style.display = ns ? 'none' : ''; $('nsHelp').style.display = ns ? '' : 'none';
    $('head').querySelector('b').textContent = ns ? '내신 과제·성취도 문자도우미' : '정규 과제·성취도 문자도우미';
    rows = ns ? nrows : grows; focusIdx = rows.length ? 0 : -1;
    if (ns) { if (!sheetTried) { sheetTried = true; applySheet(); } loadSheet(); }
    rightMode = 'one'; renderTable(); refresh();
  }
  function nsTplEditor() {
    rightMode = 'tpl';
    var who = acct ? ((cfg.acctNm || {})[acct] || cfg.teacher || '') : '';
    $('pv').innerHTML = '<div style="white-space:normal"><div style="background:#eef5ff;border:1px solid #c9dcf5;border-radius:4px;padding:5px 8px;margin-bottom:6px"><b>내신 문구</b> · ' + (acct ? '<b>' + esc(who || '지금 로그인한') + '</b> 계정에만 저장됩니다.' : '로그인 계정을 아직 확인하지 못해 이 컴퓨터 공용 문구로 저장됩니다.') + '</div>' +
      '<div class="muted" style="margin-bottom:6px">① 선생님 · ⓐ 날짜 · ② 이름 · ③ 단원·항목(예: 7과 단어) · ④ 점수 · ⑤ 만점 · ⑮ 미통과 항목 · ㉛ 미완료과제 · ㉜ 과제등급<br><b>③이 들어 있는 줄</b>은 입력한 점수마다 한 줄씩 반복됩니다.</div>' +
      Object.keys(NSDEF).map(function (k) { return '<div style="margin-bottom:8px"><b>' + TPL_LABEL[k].replace('단어시험없는날', '시험없는날') + '</b><textarea data-t="' + k + '" style="width:100%;height:110px;box-sizing:border-box;font-size:12px;line-height:1.4">' + esc(nsTpl(k)) + '</textarea></div>'; }).join('') +
      '<div style="display:flex;gap:6px"><button class="pri" data-k="tplSave">저장</button><button data-k="tplReset">기본 문구로 되돌리기</button><button data-k="tplClose">닫기</button></div></div>';
    $('tplSave').onclick = function () {
      var id = acct || '_', mt = nsTplAll[id] = nsTplAll[id] || {};
      box.querySelectorAll('[data-t]').forEach(function (t) { var k = t.getAttribute('data-t'), v = t.value.replace(/\r\n?/g, '\n'); if (v === NSDEF[k]) { delete mt[k]; } else { mt[k] = v; } });
      nsSave('tpl', nsTplAll); showOne(); refresh();
    };
    $('tplReset').onclick = function () { if (confirm('내 내신 문구를 모두 기본값으로 되돌릴까요?')) { nsTplAll[acct || '_'] = {}; nsSave('tpl', nsTplAll); nsTplEditor(); } };
    $('tplClose').onclick = function () { showOne(); };
  }
  function nsReassign(r) { nsAssign(r); sortNs(); saveNs(); renderNs(); refresh(); }
  $('ntb').addEventListener('input', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var r = rows[+tr.getAttribute('data-i')], c = e.target.getAttribute('data-c');
    if (c === 'grade') { e.target.value = e.target.value.toUpperCase(); r.grade = e.target.value; }
    else if (c === 'undone') { r.undone = e.target.value; }
    else if (c === 'sc') { var k = e.target.getAttribute('data-u') + '|' + e.target.getAttribute('data-it'); if (isEmpty(e.target.value)) { delete r.sc[k]; } else { r.sc[k] = e.target.value.trim(); } }
    else { return; }
    saveNs(); refresh();
  });
  $('ntb').addEventListener('change', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var r = rows[+tr.getAttribute('data-i')], c = e.target.getAttribute('data-c');
    if (c === 'sel') { r.sel = e.target.checked; saveNs(); refresh(); }
    else if (c === 'sch') { r.schSel = e.target.value; var sm = nsLoad('school', {}); if (r.schSel) { sm[r.key] = r.schSel; } else { delete sm[r.key]; } nsSave('school', sm); nsReassign(r); }
  });
  $('ntb').addEventListener('click', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var r = rows[+tr.getAttribute('data-i')], c = e.target.getAttribute('data-c');
    if (c === 'rmu') {
      var u = e.target.getAttribute('data-u'), has = Object.keys(r.sc).some(function (k) { return k.indexOf(u + '|') === 0; });
      if (has && !confirm(r.name + ' 학생의 ' + u + ' 점수를 지우고 단원을 뺄까요?')) { return; }
      Object.keys(r.sc).forEach(function (k) { if (k.indexOf(u + '|') === 0) { delete r.sc[k]; } });
      r.extra = r.extra.filter(function (x) { return x !== u; });
      if (r.autoUnits.indexOf(u) >= 0 && r.hide.indexOf(u) < 0) { r.hide.push(u); }
      nsReassign(r); return;
    }
    if (c === 'addu') {
      var v = prompt(r.name + ' 학생에게 추가할 단원을 쓰세요 (예: 6과, SL, 5-6과)');
      if (!v) { return; }
      parseRange(v).forEach(function (u) { r.hide = r.hide.filter(function (x) { return x !== u; }); if (r.autoUnits.indexOf(u) < 0 && r.extra.indexOf(u) < 0) { r.extra.push(u); } });
      nsUnit = ''; nsUnitSet = true; nsReassign(r); return;
    }
    if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT') { return; }
    focusIdx = +tr.getAttribute('data-i'); if (!sending) { rightMode = 'one'; } refresh();
  });
  $('ntb').addEventListener('focusin', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var i = +tr.getAttribute('data-i');
    if (i !== focusIdx) { focusIdx = i; if (rightMode !== 'confirm' && !sending) { rightMode = 'one'; } refresh(); }
  });
  $('ntb').addEventListener('keydown', function (e) {
    var c = e.target.getAttribute('data-c'); if (c !== 'grade' && c !== 'undone' && c !== 'sc') { return; }
    var d = (e.key === 'Enter' || e.key === 'ArrowDown') ? 1 : (e.key === 'ArrowUp' ? -1 : 0);
    if (!d) { return; }
    e.preventDefault();
    var list = Array.prototype.slice.call($('ntb').querySelectorAll(c === 'sc' ? 'input.sc[data-it="' + e.target.getAttribute('data-it') + '"]' : '[data-c=' + c + ']'));
    var ix = list.indexOf(e.target) + d;
    while (list[ix] && list[ix].disabled) { ix += d; }
    var nx = list[ix];
    if (nx) { nx.focus(); nx.select && nx.select(); }
  });
  $('nsChips').addEventListener('click', function (e) { var u = e.target.getAttribute('data-u'); if (u === null) { return; } nsUnit = u; nsUnitSet = true; renderNs(); refresh(); });
  $('nsReload').onclick = function () { loadSheet(); };
  $('nsDefRange').addEventListener('change', function () { nsSet.defRange = $('nsDefRange').value.trim(); if (nsSetKey) { nsSave(nsSetKey, nsSet); } nrows.forEach(nsAssign); sortNs(); renderNs(); refresh(); });
  $('nsCname').addEventListener('input', function () { nday.cname = $('nsCname').value; saveNs(); refresh(); });
  $('nsNoHw').addEventListener('change', function () { nday.noHw = $('nsNoHw').checked; saveNs(); refresh(); });
  $('nsNoTest').addEventListener('change', function () { nday.noTest = $('nsNoTest').checked; saveNs(); refresh(); });
  $('nsAll').addEventListener('change', function () {
    var on = $('nsAll').checked;
    rows.forEach(function (r) { if (r.msg || r.abs) { r.sel = on ? (r.status === '완료' || r.abs ? r.sel : true) : false; } });
    saveNs(); refresh();
  });
  $('resetBtn').onclick = function () {
    if (sending || !rows.length) { return; }
    if (!confirm(msgDate + ' ' + ($('cls').textContent.replace(/^·\s*/, '') || '') + ' ' + (nsMode ? '내신' : '일반') + ' 탭의 학생 입력(과제·미완료과제·점수·직접 고친 문자)을 모두 지울까요?\n\n시험 설정, 발송 기록, ✔ 보냄 표시, 다른 탭의 입력은 그대로입니다.')) { return; }
    var d0 = nsMode ? nday : day, snap = { ns: nsMode, key: nsMode ? nsKey : dayKey, noHw: !!d0.noHw, noTest: !!d0.noTest, rows: {} };
    rows.forEach(function (r) { snap.rows[r.key] = JSON.parse(JSON.stringify({ grade: r.grade, undone: r.undone, custom: r.custom, sel: r.sel, sc: r.sc, extra: r.extra, hide: r.hide, s1: r.s1, s2: r.s2 })); });
    undoSnap = snap;
    rows.forEach(function (r) {
      r.grade = ''; r.undone = ''; r.custom = ''; if (r.status !== '완료') { r.sel = undefined; }
      if (nsMode) { r.sc = {}; r.extra = []; r.hide = []; nsAssign(r); } else { r.s1 = ''; r.s2 = ''; }
    });
    if (nsMode) { nday.noHw = false; nday.noTest = false; $('nsNoHw').checked = false; $('nsNoTest').checked = false; saveNs(); }
    else { day.noHw = false; day.noTest = false; $('noHw').checked = false; $('noTest').checked = false; box.querySelectorAll('[data-s]').forEach(function (inp) { inp.disabled = false; }); saveGen(); }
    rightMode = 'one'; renderTable(); refresh();
  };
  $('undoBtn').onclick = function () {
    var s = undoSnap;
    if (sending || !s || s.ns !== nsMode || s.key !== (nsMode ? nsKey : dayKey)) { return; }
    rows.forEach(function (r) {
      var o = s.rows[r.key]; if (!o) { return; }
      r.grade = o.grade || ''; r.undone = o.undone || ''; r.custom = o.custom || ''; if (r.status !== '완료') { r.sel = o.sel; }
      if (nsMode) { r.sc = o.sc || {}; r.extra = o.extra || []; r.hide = o.hide || []; nsAssign(r); } else { r.s1 = o.s1 || ''; r.s2 = o.s2 || ''; }
    });
    if (nsMode) { nday.noHw = s.noHw; nday.noTest = s.noTest; $('nsNoHw').checked = s.noHw; $('nsNoTest').checked = s.noTest; saveNs(); }
    else { day.noHw = s.noHw; day.noTest = s.noTest; $('noHw').checked = s.noHw; $('noTest').checked = s.noTest; box.querySelectorAll('[data-s]').forEach(function (inp) { inp.disabled = s.noTest; }); saveGen(); }
    undoSnap = null; renderTable(); refresh();
  };
  /* ───── 채점도우미 연동: 반 자동 등록 · [채점 결과 불러오기] · 시험지 보기 · 판정 바꾸기 ───── */
  var cjReg = {}, cjPlanNow = null, cjViewList = [], cjViewIdx = -1, cjViewData = null;
  function cjBy() { return (String(cfg.teacher || '').trim() || '선생님') + ' 선생님'; }
  function cjNameKey(n) { return String(n || '').replace(/\s+/g, ''); }
  /* 채점도우미 연동은 비밀번호 없음 (비밀번호는 행정실 화면에만) */
  function cjFetch(path, opt) {
    if (!CJ) { return Promise.reject(new Error('채점도우미 주소가 설정되지 않았습니다.')); }
    opt = opt || {};
    return fetch(CJ + path, { method: opt.method || 'GET', headers: opt.headers || {}, body: opt.body });
  }
  function cjApi(path, opt, quiet) {
    return cjFetch(path, opt, quiet).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (d) { if (!r.ok) { var e = new Error(d.error || ('채점도우미 응답 오류 ' + r.status)); e.status = r.status; throw e; } return d; });
    });
  }
  function cjPost(path, body, method, quiet) { return cjApi(path, { method: method || 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }, quiet); }
  function cjRegister(studs) {
    if (!CJ) { return; }
    var by = {};
    studs.forEach(function (s) { var c = clsShort(s.clsNm); if (c) { (by[c] = by[c] || []).push({ seq: s.key, name: s.name }); } });
    Object.keys(by).forEach(function (c) {
      var sig = c + '|' + by[c].map(function (s) { return s.seq; }).join(',') + '|' + (cfg.teacher || '');
      if (cjReg[c] === sig) { return; }
      cjReg[c] = sig;
      cjPost('/api/link/class', { cls_name: c, cls_seq: Object.keys(by).length === 1 && curCls.indexOf(',') < 0 ? curCls : '', teacher: cfg.teacher || '', teacher_seq: empSeq || '', students: by[c] }, 'POST', true).catch(function () { delete cjReg[c]; });
    });
    cjNewCount();
  }
  var cjNewSeq = 0;
  function cjNewCount() {
    if (!CJ || nsMode || !$('cjInfo')) { return; }
    var my = ++cjNewSeq, groups = {}, date = msgDate;
    grows.forEach(function (r) { var c = clsShort(r.clsNm); if (c) { (groups[c] = groups[c] || []).push(r); } });
    var names = Object.keys(groups); if (!names.length) { return; }
    Promise.all(names.map(function (c) { return cjApi('/api/link/results?date=' + date + '&cls=' + encodeURIComponent(c), null, true); })).then(function (list) {
      if (my !== cjNewSeq || date !== msgDate) { return; }
      var have = {}; grows.forEach(function (r) { if (r.cj && r.cj.id) { have[r.cj.id] = 1; } });
      var n = 0, w = 0;
      list.forEach(function (d, i) { w += d.waiting || 0; (d.sheets || []).forEach(function (s) { if (!have[s.id] && (!s.link || clsShort(s.link.cls) === names[i])) { n++; } }); });
      $('cjInfo').innerHTML = n ? '<b style="color:#2a6fd6">새 결과 ' + n + '명</b>' + (w ? ' · 승인 전 ' + w + '장' : '') : (w ? '행정실 승인 전 ' + w + '장' : '');
    }).catch(function () {});
  }
  function cjDist(a, b) {
    var i, j, d = [];
    for (i = 0; i <= a.length; i++) { d[i] = [i]; }
    for (j = 0; j <= b.length; j++) { d[0][j] = j; }
    for (i = 1; i <= a.length; i++) { for (j = 1; j <= b.length; j++) { d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1)); } }
    return d[a.length][b.length];
  }
  function cjMatch(cls, roster, sheets) {
    var out = { auto: [], ask: [], other: [] }, taken = {};
    sheets.forEach(function (s) {
      var nk = cjNameKey(s.name), hit = null, why = '', opts = [];
      if (s.link) {
        if (clsShort(s.link.cls) !== cls) { out.other.push(s); return; }
        hit = roster.filter(function (r) { return r.key === s.link.seq; })[0] || null;
        if (!hit) { opts = roster.filter(function (r) { return cjNameKey(r.name) === cjNameKey(s.link.name); }); if (opts.length === 1) { hit = opts[0]; } }
        if (hit) { out.auto.push({ s: s, r: hit, how: '연결됨' }); (taken[hit.key] = taken[hit.key] || []).push(s.id); return; }
      }
      var same = roster.filter(function (r) { return nk && cjNameKey(r.name) === nk; });
      if (same.length === 1) { out.auto.push({ s: s, r: same[0], how: '이름 일치' }); (taken[same[0].key] = taken[same[0].key] || []).push(s.id); return; }
      if (same.length > 1) { why = '같은 반 동명이인 — 사진을 보고 고르세요'; opts = same; }
      else {
        opts = nk.length >= 2 ? roster.filter(function (r) { var k = cjNameKey(r.name); return k.length >= 2 && Math.abs(k.length - nk.length) <= 1 && cjDist(k, nk) <= 1; }) : [];
        why = opts.length ? '비슷한 이름 — 맞는지 확인하세요' : (nk ? '이 반 명단에 없는 이름 — 다른 반 시험지가 섞였을 수 있습니다' : '이름을 못 읽음 — 사진을 보고 고르세요');
      }
      out.ask.push({ s: s, why: why, opts: opts, pick: opts.length === 1 && same.length !== 1 && why.charAt(0) === '비' ? opts[0].key : '' });
    });
    out.auto = out.auto.filter(function (a) {
      if (taken[a.r.key].length < 2) { return true; }
      out.ask.push({ s: a.s, why: '같은 학생에게 시험지가 2장 이상 — 맞는 것을 고르세요', opts: [a.r], pick: '' });
      return false;
    });
    return out;
  }
  function cjLoad() {
    if (sending || nsMode) { return; }
    if (!CJ) { alert('채점도우미 주소가 설정되지 않았습니다. 행정실에 문의해 주세요.'); return; }
    var groups = {};
    grows.forEach(function (r) { var c = clsShort(r.clsNm); if (c) { (groups[c] = groups[c] || []).push(r); } });
    var names = Object.keys(groups);
    if (!names.length) { alert('반을 먼저 선택해 주세요.'); return; }
    $('cjLoad').disabled = true; $('cjInfo').textContent = '불러오는 중…';
    cjRegister(grows);
    Promise.all(names.map(function (c) { return cjApi('/api/link/results?date=' + msgDate + '&cls=' + encodeURIComponent(c)); })).then(function (list) {
      var plan = { auto: [], ask: [], other: [], waiting: 0, total: 0, date: msgDate };
      list.forEach(function (d, i) {
        var m = cjMatch(names[i], groups[names[i]], d.sheets || []);
        m.auto.forEach(function (a) { a.cls = names[i]; plan.auto.push(a); });
        m.ask.forEach(function (a) { a.cls = names[i]; a.roster = groups[names[i]]; plan.ask.push(a); });
        plan.other = plan.other.concat(m.other);
        plan.waiting += d.waiting || 0; plan.total += (d.sheets || []).length;
      });
      cjPlanNow = plan;
      $('cjInfo').textContent = '';
      if (!plan.total) { $('cjInfo').textContent = plan.waiting ? '행정실 승인 전 ' + plan.waiting + '장' : msgDate + ' 결과 없음'; return; }
      cjShowPlan();
    }).catch(function (e) { $('cjInfo').textContent = ''; alert('채점 결과를 불러오지 못했습니다: ' + e.message); })
      .then(function () { $('cjLoad').disabled = false; });
  }
  function cjCommon(list, f) {
    var c = {}, best = '', n = 0;
    list.forEach(function (x) { var v = f(x); if (v !== '' && v !== null && v !== undefined) { c[v] = (c[v] || 0) + 1; if (c[v] > n) { n = c[v]; best = v; } } });
    return best;
  }
  function cjShowPlan() {
    var p = cjPlanNow; rightMode = 'cj';
    var picked = p.auto.map(function (a) { return a.s; });
    var test = cjCommon(p.auto.concat(p.ask).map(function (a) { return a.s; }), function (s) { return s.test; });
    var max = cjCommon(p.auto.concat(p.ask).map(function (a) { return a.s; }), function (s) { return s.total; });
    var over = p.auto.filter(function (a) { return !isEmpty(a.r.s1) && String(a.r.s1) !== String(a.s.score); });
    var h = '<div style="white-space:normal;line-height:1.6"><div style="background:#eef5ff;border:1px solid #c9dcf5;border-radius:6px;padding:8px;margin-bottom:8px"><b>채점 결과 ' + p.total + '장</b> · ' + esc(p.date) +
      '<br>시험1: <b>' + esc(test || '-') + '</b> · 만점 <b>' + esc(max) + '</b>' + (String(sets.t1 || '') && sets.t1 !== test ? ' <span class="muted">(지금: ' + esc(sets.t1) + ')</span>' : '') +
      '<br>자동 입력 <b>' + p.auto.length + '명</b>' + (p.ask.length ? ' · <span style="color:#d9822b">확인 필요 ' + p.ask.length + '장</span>' : '') + (p.waiting ? ' · <span class="muted">행정실 승인 전 ' + p.waiting + '장(나중에 다시 불러오세요)</span>' : '') + '</div>';
    if (p.ask.length) {
      h += '<b>확인 필요</b> <span class="muted">📄를 누르면 시험지 사진이 열립니다.</span>' + p.ask.map(function (a, i) {
        var opts = a.opts.map(function (r) { return r.key; });
        var rest = a.roster.filter(function (r) { return opts.indexOf(r.key) < 0; });
        return '<div class="card" style="white-space:normal;margin-top:4px"><span class="x" data-cjv="a' + i + '" style="cursor:pointer" title="시험지 보기">📄</span> 시험지 이름 <b>' + esc(a.s.name || '(못 읽음)') + '</b> · ' + a.s.score + '/' + a.s.total +
          '<div class="muted" style="color:#d9822b">' + esc(a.why) + '</div>' +
          '<select data-cja="' + i + '" style="font:inherit;margin-top:2px"><option value="">— 이 반 학생 아님(무시) —</option>' +
          a.opts.map(function (r) { return '<option value="' + esc(r.key) + '"' + (a.pick === r.key ? ' selected' : '') + '>' + esc(r.name) + ' (추천)</option>'; }).join('') +
          rest.map(function (r) { return '<option value="' + esc(r.key) + '">' + esc(r.name) + '</option>'; }).join('') + '</select></div>';
      }).join('');
    }
    if (over.length) {
      h += '<div style="margin-top:8px"><b>이미 입력한 점수가 있습니다</b> <span class="muted">체크한 학생만 채점 결과로 바꿉니다.</span>' + over.map(function (a) {
        return '<div><label><input type="checkbox" data-cjo="' + esc(a.r.key) + '"> ' + esc(a.r.name) + ': ' + esc(a.r.s1) + ' → <b>' + a.s.score + '</b></label></div>';
      }).join('') + '</div>';
    }
    if (p.other.length) {
      h += '<div style="margin-top:8px;color:#d33"><b>다른 반에 이미 연결된 시험지 ' + p.other.length + '장</b> — 이 반에는 넣지 않습니다.<div class="muted">' + p.other.map(function (s) { return esc(s.name) + ' → ' + esc(clsShort(s.link.cls)) + ' ' + esc(s.link.name || ''); }).join(', ') + '</div></div>';
    }
    h += '<div class="muted" style="margin-top:8px">적용하면 시험1 칸에 점수, 시험 이름·만점·재시험 기준이 들어갑니다. 시험지가 없는 학생은 <b>미제출</b>(결석이면 결석)로 표시됩니다.</div>' +
      '<div style="display:flex;gap:6px;margin-top:8px"><button class="pri" data-k="cjApply">적용</button><button data-k="cjCancel">취소</button></div></div>';
    $('pv').innerHTML = h;
    $('pv').querySelectorAll('[data-cjv]').forEach(function (el) { el.onclick = function () { var a = p.ask[+el.getAttribute('data-cjv').slice(1)]; cjView([{ id: a.s.id, name: a.s.name, back: true }], 0); }; });
    $('cjApply').onclick = function () { cjApply(test, max); };
    $('cjCancel').onclick = function () { cjPlanNow = null; showOne(); };
  }
  function cjApply(test, max) {
    var p = cjPlanNow; if (!p) { return; }
    var byKey = {}, ow = {}, errs = [];
    grows.forEach(function (r) { byKey[r.key] = r; });
    $('pv').querySelectorAll('[data-cjo]').forEach(function (cb) { if (cb.checked) { ow[cb.getAttribute('data-cjo')] = 1; } });
    var final = p.auto.slice(), dup = {};
    p.ask.forEach(function (a, i) { var sel = $('pv').querySelector('[data-cja="' + i + '"]'); var k = sel && sel.value; if (k && byKey[k]) { final.push({ s: a.s, r: byKey[k], cls: a.cls, chosen: true }); } });
    final.forEach(function (a) { dup[a.r.key] = (dup[a.r.key] || 0) + 1; });
    var twice = final.filter(function (a) { return dup[a.r.key] > 1; }).map(function (a) { return a.r.name; });
    if (twice.length) { alert('한 학생에게 시험지를 2장 이상 고를 수 없습니다: ' + twice.filter(function (x, i) { return twice.indexOf(x) === i; }).join(', ')); return; }
    if (test) { sets.t1 = test; }
    if (max !== '') { sets.m1 = String(max); sets.r1 = autoRetest(sets.m1); }
    saveSets(); fillSets();
    var got = {};
    final.forEach(function (a) {
      var r = a.r; got[r.key] = 1;
      var keep = !isEmpty(r.s1) && String(r.s1) !== String(a.s.score) && !ow[r.key] && !a.chosen;
      if (!keep) { r.s1 = String(a.s.score); }
      r.cj = { id: a.s.id, score: a.s.score, total: a.s.total, test: a.s.test };
      r.nosub = false;
      if (!a.s.link || a.chosen) {
        cjPost('/api/link/sheets/' + a.s.id + '/claim', { cls_name: a.cls, student_seq: r.key, student_name: r.name, by: cjBy() }).catch(function (e) { errs.push(r.name + ': ' + e.message); });
      }
    });
    grows.forEach(function (r) { if (!got[r.key] && !(r.cj && r.cj.id)) { r.nosub = !r.abs; } });
    if (day.noTest) { day.noTest = false; $('noTest').checked = false; fillSets(); }
    saveGen(); cjPlanNow = null; rightMode = 'one';
    var nos = grows.filter(function (r) { return r.nosub; }).length;
    $('note').textContent = '✔ 채점 결과 ' + final.length + '명 입력' + (nos ? ' · 미제출 ' + nos + '명' : '');
    renderTable(); refresh();
    setTimeout(function () { if (errs.length) { alert('일부 시험지를 학생에게 연결하지 못했습니다.\n' + errs.join('\n')); } }, 1500);
  }
  function cjViewRows() { return rows.map(function (r, i) { return r.cj && r.cj.id ? { id: r.cj.id, name: r.name, i: i } : null; }).filter(Boolean); }
  function cjView(list, idx) {
    cjViewList = list; cjViewIdx = idx; rightMode = 'paper'; cjViewData = null;
    var v = list[idx]; if (!v) { return; }
    if (v.i !== undefined) { focusIdx = v.i; refresh(true); }
    $('pv').innerHTML = '<span class="muted">시험지를 불러오는 중…</span>';
    cjApi('/api/link/sheets/' + v.id).then(function (d) { if (cjViewList[cjViewIdx] !== v) { return; } cjViewData = d; cjDraw(); })
      .catch(function (e) { $('pv').innerHTML = '<span style="color:#d33">시험지를 불러오지 못했습니다: ' + esc(e.message) + '</span>'; });
  }
  function cjDraw() {
    var d = cjViewData, v = cjViewList[cjViewIdx]; if (!d || !v) { return; }
    var r = d.width / 70, sw = r / 5;
    var marks = (d.items || []).filter(function (it) { return it.x || it.y; }).map(function (it) {
      var x = it.x, y = it.y;
      var mk = it.verdict === 'correct' ? '<circle cx="' + x + '" cy="' + y + '" r="' + r + '" fill="none" stroke="#dc1e1e" stroke-width="' + sw + '"/>'
        : it.verdict === 'wrong' ? '<line x1="' + (x - r) + '" y1="' + (y + r) + '" x2="' + (x + r) + '" y2="' + (y - r) + '" stroke="#dc1e1e" stroke-width="' + sw + '"/>'
        : '<text x="' + x + '" y="' + y + '" font-size="' + (r * 2) + '" fill="#2a5bd7" font-weight="bold" text-anchor="middle" dominant-baseline="central">?</text>';
      return '<g data-no="' + it.no + '" style="cursor:pointer"><rect x="' + (x - r * 1.3) + '" y="' + (y - r * 1.3) + '" width="' + (r * 2.6) + '" height="' + (r * 2.6) + '" fill="transparent"/>' + mk + '</g>';
    }).join('');
    var ed = (d.edits || []).filter(function (e) { return e.field === 'verdict' || e.field === 'accept'; });
    $('pv').innerHTML = '<div style="white-space:normal"><div style="display:flex;gap:6px;align-items:center;margin-bottom:4px">' +
      (v.back ? '<button data-k="cjBack">← 확인 목록</button>' : '<button data-k="cjPrev"' + (cjViewIdx > 0 ? '' : ' disabled') + '>◀</button><button data-k="cjNext"' + (cjViewIdx < cjViewList.length - 1 ? '' : ' disabled') + '>▶</button>') +
      '<b style="white-space:nowrap">' + esc(v.name || d.name || '') + '</b><span class="muted">' + esc(d.title || '') + '</span><span style="flex:1"></span><b style="color:#dc1e1e">' + d.correct + ' / ' + d.total + '</b></div>' +
      '<div class="muted" style="margin-bottom:4px">○ / 표시를 누르면 정답↔오답이 바뀝니다. 바꾼 내용은 채점도우미에도 기록됩니다.' + (v.back ? '' : ' 화살표 키(← →)로 다음 학생.') + '</div>' +
      '<div style="position:relative;width:100%;min-height:200px"><img data-k="cjImg" style="width:100%;display:block" alt="시험지 불러오는 중"><svg viewBox="0 0 ' + d.width + ' ' + d.height + '" style="position:absolute;left:0;top:0;width:100%;height:100%">' + marks + '</svg></div>' +
      (ed.length ? '<div class="muted" style="margin-top:6px"><b>변경 기록</b><br>' + ed.map(function (e) { return esc(String(e.at || '').slice(5, 16).replace('T', ' ')) + ' ' + esc(e.by) + ' · ' + (e.item_no ? e.item_no + '번 ' : '') + (e.field === 'accept' ? '정답 인정 추가 ' + esc(e.after) : (e.before === 'correct' ? '정답' : '오답') + '→' + (e.after === 'correct' ? '정답' : '오답')); }).join('<br>') + '</div>' : '') + '</div>';
    cjImgLoad(d.id);
    if ($('cjBack')) { $('cjBack').onclick = function () { cjShowPlan(); }; }
    if ($('cjPrev')) { $('cjPrev').onclick = function () { cjStep(-1); }; $('cjNext').onclick = function () { cjStep(1); }; }
    $('pv').querySelectorAll('g[data-no]').forEach(function (g) { g.onclick = function () { cjToggle(+g.getAttribute('data-no')); }; });
  }
  var cjImgUrl = { id: '', url: '' };
  function cjImgLoad(id) {
    var put = function () { var im = $('cjImg'); if (im && cjViewData && cjViewData.id === id) { im.src = cjImgUrl.url; } };
    if (cjImgUrl.id === id && cjImgUrl.url) { put(); return; }
    cjFetch('/api/link/sheets/' + id + '/image').then(function (r) { if (!r.ok) { throw new Error('이미지 ' + r.status); } return r.blob(); }).then(function (b) {
      if (cjImgUrl.url) { URL.revokeObjectURL(cjImgUrl.url); }
      cjImgUrl = { id: id, url: URL.createObjectURL(b) }; put();
    }).catch(function (e) { var im = $('cjImg'); if (im) { im.alt = '시험지 사진을 불러오지 못했습니다: ' + e.message; } });
  }
  function cjStep(dlt) { var i = cjViewIdx + dlt; if (i >= 0 && i < cjViewList.length) { cjView(cjViewList, i); } }
  function cjToggle(no) {
    var d = cjViewData; if (!d) { return; }
    var it = (d.items || []).filter(function (x) { return x.no === no; })[0]; if (!it) { return; }
    var to = it.verdict === 'correct' ? 'wrong' : 'correct';
    var ans = it.kind === 'def' ? [it.answer, it.answer_ko].filter(Boolean).join(' / ') : it.answer;
    if (!confirm(no + '번 "' + (ans || '(빈칸)') + '"을(를) ' + (to === 'correct' ? '정답' : '오답') + '으로 바꿀까요?')) { return; }
    var acc = to === 'correct' && it.answer && it.kind !== 'def' && confirm('이 답 "' + it.answer + '"을(를) 이 시험의 정답 인정 목록에 넣을까요?\n넣으면 다음부터 같은 답은 자동으로 정답입니다.');
    cjPost('/api/link/sheets/' + d.id, { by: cjBy(), items: [{ no: no, verdict: to }], accept: acc ? [{ no: no, answer: it.answer }] : [] }, 'PATCH').then(function (res) {
      var row = grows.filter(function (r) { return r.cj && r.cj.id === d.id; })[0];
      if (row) {
        if (isEmpty(row.s1) || String(row.s1) === String(row.cj.score)) { row.s1 = String(res.score); }
        row.cj.score = res.score; saveGen(); renderTable(); refresh(true);
      }
      if (cjPlanNow) { cjPlanNow.auto.concat(cjPlanNow.ask).forEach(function (a) { if (a.s.id === d.id) { a.s.score = res.score; } }); }
      return cjApi('/api/link/sheets/' + d.id).then(function (nd) { if (cjViewData && cjViewData.id === nd.id) { cjViewData = nd; cjDraw(); } });
    }).catch(function (e) { alert('판정을 바꾸지 못했습니다: ' + e.message); });
  }
  var cjKey = function (e) {
    if (rightMode !== 'paper' || !box.isConnected || box.classList.contains('min')) { return; }
    var a = document.activeElement; if (a && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) { return; }
    if (e.key === 'ArrowRight') { cjStep(1); e.preventDefault(); } else if (e.key === 'ArrowLeft') { cjStep(-1); e.preventDefault(); }
  };
  document.addEventListener('keydown', cjKey);
  $('cjLoad').onclick = cjLoad;
  var cjNotifyWin = null;
  var cjNotifyMsg = function (ev) {
    if (!CJ || ev.origin !== CJ.replace(/^(https?:\/\/[^\/]+).*$/, '$1') || !ev.data || ev.data.type !== 'cjNotifyReady' || !cjNotifyWin) { return; }
    try { cjNotifyWin.postMessage({ type: 'cjNotifyInit', teacher: String(cfg.teacher || '').trim() }, ev.origin); } catch (e) {}
  };
  window.addEventListener('message', cjNotifyMsg);
  $('cjNotify').onclick = function () {
    if (!CJ) { alert('채점도우미 주소가 설정되지 않았습니다. 행정실에 문의해 주세요.'); return; }
    if (!String(cfg.teacher || '').trim()) { alert('선생님 이름을 먼저 확인해 주세요.'); return; }
    cjRegister(grows);
    cjNotifyWin = window.open(CJ + '/notify.html', 'cjNotify', 'width=620,height=560');
    if (!cjNotifyWin) { alert('새 창이 막혔습니다. 주소창 오른쪽의 팝업 차단 표시를 눌러 허용해 주세요.'); }
  };
  if (!CJ) { $('cjLoad').title = '채점도우미 주소가 아직 설정되지 않았습니다.'; }

  $('tabG').onclick = function () { setTab(false); };
  $('tabN').onclick = function () { setTab(true); };

  $('tbody').addEventListener('input', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var r = rows[+tr.getAttribute('data-i')], c = e.target.getAttribute('data-c');
    if (c !== 'grade' && c !== 'undone' && c !== 's1' && c !== 's2') { return; }
    if (c === 'grade') { e.target.value = e.target.value.toUpperCase(); r.grade = e.target.value; }
    else if (c === 'undone' || c === 's1' || c === 's2') { r[c] = e.target.value; }
    saveDay(); refresh();
  });
  $('tbody').addEventListener('change', function (e) {
    if (e.target.getAttribute('data-c') !== 'sel') { return; }
    var r = rows[+e.target.closest('tr').getAttribute('data-i')];
    r.sel = e.target.checked; saveDay(); refresh();
  });
  $('tbody').addEventListener('focusin', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr) { return; }
    var i = +tr.getAttribute('data-i');
    if (i !== focusIdx) { focusIdx = i; if (rightMode !== 'confirm' && !sending) { rightMode = 'one'; } refresh(); }
  });
  $('tbody').addEventListener('click', function (e) {
    var tr = e.target.closest('tr[data-i]'); if (!tr || e.target.tagName === 'INPUT') { return; }
    if (e.target.closest('[data-cjp]') && !sending) { var vl = cjViewRows(), vi = +tr.getAttribute('data-i'); cjView(vl, Math.max(0, vl.map(function (x) { return x.i; }).indexOf(vi))); return; }
    focusIdx = +tr.getAttribute('data-i'); if (!sending) { rightMode = 'one'; } refresh();
  });
  $('tbody').addEventListener('keydown', function (e) {
    var c = e.target.getAttribute('data-c'); if (!c || c === 'sel') { return; }
    var d = (e.key === 'Enter' || e.key === 'ArrowDown') ? 1 : (e.key === 'ArrowUp' ? -1 : 0);
    if (!d) { return; }
    e.preventDefault();
    var i = +e.target.closest('tr').getAttribute('data-i') + d;
    var nx = $('tbody').querySelector('tr[data-i="' + i + '"] [data-c=' + c + ']');
    if (nx) { nx.focus(); nx.select && nx.select(); }
  });
  function sIn(k) { return box.querySelector('[data-s=' + k + ']'); }
  box.querySelectorAll('[data-s]').forEach(function (inp) {
    var k = inp.getAttribute('data-s');
    inp.addEventListener('input', function () {
      sets[k] = inp.value.trim();
      if (k === 'm1' || k === 'm2') {
        var rk = k === 'm1' ? 'r1' : 'r2';
        sets[rk] = autoRetest(sets[k]);
        sIn(rk).value = sets[rk];
      }
      saveSets(); refresh();
    });
    if (k === 'r1' || k === 'r2') {
      inp.addEventListener('blur', function () {
        if (isEmpty(inp.value)) {
          sets[k] = autoRetest(sets[k === 'r1' ? 'm1' : 'm2']);
          inp.value = sets[k]; saveSets(); refresh();
        }
      });
    }
  });
  $('teacher').value = cfg.teacher || '';
  $('teacher').addEventListener('input', function () { cfg.teacher = $('teacher').value; if (acct) { if (cfg.teacher.trim()) { cfg.tBy[acct] = cfg.teacher.trim(); } else { delete cfg.tBy[acct]; } } save('cfg', cfg); refresh(); });
  $('teacher').addEventListener('blur', function () { if (!$('teacher').value.trim()) { applyTeacher(''); } });
  $('msgDate').addEventListener('change', function () {
    if (sending) { $('msgDate').value = msgDate; return; }
    saveGen(); saveNs();
    msgDate = $('msgDate').value || TODAY; dateTouched = msgDate !== TODAY;
    reload();
    $('note').textContent = msgDate === TODAY ? '' : msgDate + ' 입력 화면';
  });
  $('noHw').addEventListener('change', function () { day.noHw = $('noHw').checked; saveDay(); refresh(); });
  $('noTest').addEventListener('change', function () {
    day.noTest = $('noTest').checked;
    box.querySelectorAll('[data-s]').forEach(function (inp) { inp.disabled = day.noTest; });
    saveDay(); refresh();
  });
  $('selAll').addEventListener('change', function () {
    var on = $('selAll').checked;
    rows.forEach(function (r) { if (r.msg || r.abs) { r.sel = on ? (r.status === '완료' || r.abs ? r.sel : true) : false; } });
    saveDay(); refresh();
  });
  $('vOne').onclick = function () { if (!sending) { showOne(); } };
  $('vAll').onclick = function () { if (!sending) { showAll(); } };
  $('send').onclick = function () {
    if (sending) { return; }
    if (!cfg.teacher) { alert('선생님 이름을 입력해 주세요.'); $('teacher').focus(); return; }
    if (MODE === 'imst') { openIms(); return; }
    showConfirm();
  };
  $('min').onclick = function () { box.classList.toggle('min'); };
  $('close').onclick = function () {
    if (sending) { alert('발송 중에는 닫을 수 없습니다.'); return; }
    if (boundStore) { boundStore.un('load', onStoreLoad); boundStore = null; }
    if (MODE === 'ims') { window.removeEventListener('message', onBridge); }
    if (watchTimer) { clearInterval(watchTimer); }
    if (MODE === 'imst') { document.removeEventListener('change', onAttendChange, true); }
    document.removeEventListener('keydown', cjKey); window.removeEventListener('message', cjNotifyMsg);
    box.remove(); styleEl.remove(); window.__smsHelper = null;
  };
  $('logBtn').onclick = function () { if (!sending) { showLog(); } };
  $('tplBtn').onclick = function () {
    if (sending) { return; }
    if (nsMode) { nsTplEditor(); return; }
    rightMode = 'tpl';
    var who = acct ? ((cfg.acctNm || {})[acct] || cfg.teacher || '') : '';
    $('pv').innerHTML = '<div style="white-space:normal"><div style="background:#eef5ff;border:1px solid #c9dcf5;border-radius:4px;padding:5px 8px;margin-bottom:6px">' + (acct ? '이 문구는 <b>' + esc(who || '지금 로그인한') + '</b> 계정에만 저장됩니다. 다른 선생님 계정에는 영향이 없습니다.' : '로그인 계정을 아직 확인하지 못해 이 컴퓨터 공용 문구로 저장됩니다.') + '</div><div class="muted" style="margin-bottom:6px">① 선생님 · ⓐ 날짜 · ② 이름 · ③⑦ 시험 이름 · ④⑧ 점수 · ⑤⑨ 평균 · ⑥⑩ 만점 · ⑪ 미통과 시험 · ⑫ 미완료과제 · ⑬ 과제등급</div>' +
      Object.keys(DEF).map(function (k) { return '<div style="margin-bottom:8px"><b>' + TPL_LABEL[k] + '</b><textarea data-t="' + k + '" style="width:100%;height:110px;box-sizing:border-box;font-size:12px;line-height:1.4">' + esc(tpl(k)) + '</textarea></div>'; }).join('') +
      '<div style="display:flex;gap:6px"><button class="pri" data-k="tplSave">저장</button><button data-k="tplReset">기본 문구로 되돌리기</button><button data-k="tplClose">닫기</button></div></div>';
    $('tplSave').onclick = function () {
      var mt = myTpl();
      box.querySelectorAll('[data-t]').forEach(function (t) { var k = t.getAttribute('data-t'); var v = t.value.replace(/\r\n?/g, '\n'); if (v === DEF[k]) { delete mt[k]; } else { mt[k] = v; } });
      save('cfg', cfg); showOne(); refresh();
    };
    $('tplReset').onclick = function () { if (confirm('내 문구를 모두 기본값으로 되돌릴까요?')) { var mt = myTpl(); Object.keys(mt).forEach(function (k) { delete mt[k]; }); save('cfg', cfg); $('tplBtn').onclick(); } };
    $('tplClose').onclick = function () { showOne(); };
  };

  var watchTimer = MODE === 'imst' ? setInterval(function () { if (imstClass() !== curCls) { reload(); } else { syncAbsent(); } }, 1500) : null;
  var onAttendChange = function (e) { if (e.target && /^attendance_/.test(e.target.name || '')) { setTimeout(syncAbsent, 0); } };
  if (MODE === 'imst') { document.addEventListener('change', onAttendChange, true); }
  reload();
  if (cfg.tab === 'ns') { setTab(true); }
  window.__smsHelper = { ver: VER, show: function () { box.classList.remove('min'); box.style.display = 'flex'; }, reload: reload, busy: function () { return sending; }, close: function () { $('close').onclick(); } };
})();
