// 팀 예산관리 — 화면 스크립트
// 모든 요청은 POST + Content-Type: text/plain 으로 보낸다(CORS preflight 를 피하기 위해).

(function () {
  'use strict';

  var API_URL = (window.APP_CONFIG && window.APP_CONFIG.API_URL) || '';
  var state = { meta: null, expenses: {}, editing: null, user: null, token: '' };
  var TOKEN_KEY = 'budget.token'; // sessionStorage: 탭을 닫으면 사라진다

  var $ = function (id) { return document.getElementById(id); };

  // ===== API =====

  /** 로그인 토큰은 헤더가 아니라 본문에 담는다(헤더를 쓰면 CORS 사전 요청이 생긴다). */
  function api(action, params) {
    return fetch(API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: action, params: params || {}, token: state.token || undefined })
    })
      .then(function (res) {
        if (!res.ok) throw new Error('서버 응답 오류 (HTTP ' + res.status + ')');
        return res.json();
      })
      .then(function (json) {
        if (!json.ok) {
          if (json.code === 'AUTH_REQUIRED') setSession(null, null); // 세션이 끝났으면 로그아웃 상태로
          throw new Error(json.error || '알 수 없는 오류');
        }
        return json.data;
      });
  }

  // ===== 도우미 =====

  function esc(v) {
    return String(v === null || v === undefined ? '' : v)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function won(n) {
    return Number(n || 0).toLocaleString('ko-KR');
  }

  function pad(n) { return (n < 10 ? '0' : '') + n; }

  function today() {
    var d = new Date();
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  }

  function thisYear() { return String(new Date().getFullYear()); }

  var msgSeq = 0; // 메시지를 띄울 때마다 1 증가. 늦게 끝난 작업이 새 메시지를 덮지 않게 한다.

  function showMsg(text, kind) {
    var el = $('msg');
    msgSeq += 1;
    el.textContent = text;
    el.className = 'msg show ' + (kind || 'info');
  }

  function clearMsg() { $('msg').className = 'msg'; }

  function setBusy(busy) {
    $('btn-search').disabled = busy;
    $('btn-reset').disabled = busy;
    $('btn-search').textContent = busy ? '불러오는 중…' : '조회';
  }

  function fillSelect(sel, values) {
    values.forEach(function (v) {
      var o = document.createElement('option');
      o.value = v;
      o.textContent = v;
      sel.appendChild(o);
    });
  }

  function rateClass(rate) {
    if (rate === null || rate === undefined) return '';
    if (rate > 100) return 'over';
    if (rate >= 90) return 'warn';
    return '';
  }

  // ===== 필터 =====

  function setDefaultFilters() {
    $('f-dept').value = '';
    $('f-item').value = '';
    $('f-from').value = thisYear() + '-01-01';
    $('f-to').value = today();
    $('f-deleted').checked = false;
  }

  function readFilters() {
    return {
      dept: $('f-dept').value,
      item: $('f-item').value,
      from: $('f-from').value,
      to: $('f-to').value,
      includeDeleted: $('f-deleted').checked
    };
  }

  // ===== 그리기 =====

  function renderSummary(s, selectedItem) {
    $('summary-sub').textContent =
      s.year + '년 전체 기준 · 부서: ' + (s.dept || '전체') +
      ' · 연간예산 대비이므로 기간 필터와 상관없이 그 해 전체 지출로 계산합니다.';

    var rows = s.rows.map(function (r) {
      return summaryRow(r, r['항목'] === selectedItem ? 'selected' : '');
    });
    rows.push(summaryRow(s.total, 'total'));
    $('summary-body').innerHTML = rows.join('');
  }

  function summaryRow(r, cls) {
    var rate = r['집행률'];
    var width = rate === null ? 0 : Math.min(rate, 100);
    var rateText = rate === null ? '-' : rate.toFixed(1) + '%';
    return '<tr class="' + cls + '">' +
      '<td>' + esc(r['항목']) + '</td>' +
      '<td class="num">' + won(r['연간예산']) + '</td>' +
      '<td class="num">' + won(r['집행액']) + '</td>' +
      '<td class="num' + (r['잔액'] < 0 ? ' neg' : '') + '">' + won(r['잔액']) + '</td>' +
      '<td class="num"><div class="rate ' + rateClass(rate) + '">' +
        '<div class="bar"><span style="width:' + width + '%"></span></div>' +
        '<span>' + rateText + '</span>' +
      '</div></td>' +
      '</tr>';
  }

  function renderList(expenses, f) {
    var sum = 0;
    expenses.forEach(function (e) { if (e['상태'] === '정상') sum += Number(e['금액']) || 0; });

    $('list-sub').textContent =
      (f.from || '처음') + ' ~ ' + (f.to || '끝') + ' · ' +
      expenses.length + '건 · 정상 건 합계 ' + won(sum) + '원';

    if (!expenses.length) {
      $('list-body').innerHTML = '<tr><td colspan="9" class="empty">조건에 맞는 지출이 없습니다.</td></tr>';
      return;
    }

    state.expenses = {};
    expenses.forEach(function (e) { state.expenses[e['ID']] = e; });
    var editingId = state.editing ? state.editing['ID'] : '';

    $('list-body').innerHTML = expenses.map(function (e) {
      var deleted = e['상태'] !== '정상';
      var cls = deleted ? 'deleted' : (e['ID'] === editingId ? 'editing-row' : '');
      var actions = (deleted || !e['내것'] || !state.user) ? '' :
        '<button type="button" class="small" data-act="edit" data-id="' + esc(e['ID']) + '">수정</button> ' +
        '<button type="button" class="small danger" data-act="delete" data-id="' + esc(e['ID']) + '">삭제</button>';
      return '<tr class="' + cls + '">' +
        '<td>' + esc(e['ID']) + '</td>' +
        '<td>' + esc(e['일자']) + '</td>' +
        '<td>' + esc(e['부서']) + '</td>' +
        '<td>' + esc(e['항목']) + '</td>' +
        '<td class="num">' + won(e['금액']) + '</td>' +
        '<td class="wrap">' + esc(e['내용']) + '</td>' +
        '<td>' + esc(e['작성자']) + (e['내것'] ? ' <span class="mine">(나)</span>' : '') + '</td>' +
        '<td><span class="badge' + (deleted ? ' del' : '') + '">' + esc(e['상태']) + '</span></td>' +
        '<td>' + actions + '</td>' +
        '</tr>';
    }).join('');
  }

  // ===== 등록 폼 =====

  function itemsForDept(dept) {
    return state.meta.budgets
      .filter(function (b) { return b['부서'] === dept; })
      .map(function (b) { return b['항목']; });
  }

  function refillFormItems() {
    var sel = $('e-item');
    var prev = sel.value;
    sel.innerHTML = '';
    var items = itemsForDept($('e-dept').value);
    fillSelect(sel, items);
    if (items.indexOf(prev) >= 0) sel.value = prev;
  }

  function setupForm() {
    $('e-dept').innerHTML = '';
    fillSelect($('e-dept'), state.meta.departments);
    refillFormItems();
    $('e-date').value = today();
  }

  function resetFormAfterSave() {
    $('e-amount').value = '';
    $('e-memo').value = '';
    $('e-amount').focus();
  }

  /** 화면 쪽 사전 검증. 서버도 같은 검사를 다시 한다. 문제가 있으면 메시지 문자열, 없으면 params. */
  function readForm() {
    if (!state.meta) return '아직 기본 정보를 불러오는 중입니다. 잠시 후 다시 시도하세요.';
    var p = {
      '일자': $('e-date').value,
      '부서': $('e-dept').value,
      '항목': $('e-item').value,
      '금액': $('e-amount').value.trim(),
      '내용': $('e-memo').value.trim()
    };
    if (!/^\d{4}-\d{2}-\d{2}$/.test(p['일자'])) return '일자를 입력하세요.';
    if (itemsForDept(p['부서']).indexOf(p['항목']) < 0) return '등록된 부서·항목을 고르세요.';
    if (!/^\d+$/.test(p['금액']) || Number(p['금액']) <= 0) return '금액은 1원 이상의 정수로 입력하세요.';
    if (!state.user) return '로그인한 뒤에 저장할 수 있습니다.';
    if (/^[=+\-@]/.test(p['내용'])) return '내용은 =, +, -, @ 로 시작할 수 없습니다.';
    p['금액'] = Number(p['금액']);
    return p;
  }

  /** 저장하면 예산을 넘는지 미리 확인하고, 넘으면 사용자에게 묻는다. true 면 진행. */
  function confirmBudget(p) {
    return api('summary', { dept: p['부서'], year: p['일자'].slice(0, 4) }).then(function (s) {
      var row = s.rows.filter(function (r) { return r['항목'] === p['항목']; })[0];
      if (!row) return true;
      var after = row['집행액'] + p['금액'];
      var orig = state.editing;
      if (orig && orig['부서'] === p['부서'] && orig['항목'] === p['항목'] &&
          orig['일자'].slice(0, 4) === p['일자'].slice(0, 4)) {
        after -= Number(orig['금액']) || 0; // 수정 전 금액은 이미 집행액에 들어 있다
      }
      if (after <= row['집행액'] && orig) return true; // 금액이 늘지 않은 수정은 묻지 않는다
      if (after <= row['연간예산']) return true;
      return window.confirm(
        '예산을 초과합니다.\n\n' +
        p['부서'] + ' ' + p['항목'] + ' (' + s.year + '년)\n' +
        '연간예산: ' + won(row['연간예산']) + '원\n' +
        '현재 집행: ' + won(row['집행액']) + '원\n' +
        '저장 후: ' + won(after) + '원 (' + (row['연간예산'] > 0 ? (after / row['연간예산'] * 100).toFixed(1) + '%' : '-') + ')\n\n' +
        '그래도 저장할까요?'
      );
    });
  }

  function onSubmit(ev) {
    ev.preventDefault();
    var p = readForm();
    if (typeof p === 'string') {
      showMsg(p, 'error');
      return;
    }
    clearMsg();
    var btn = $('btn-save');
    btn.disabled = true;
    btn.textContent = '저장 중…';

    confirmBudget(p)
      .then(function (go) {
        if (!go) {
          showMsg('저장을 취소했습니다.', 'info');
          return null;
        }
        var editing = state.editing;
        var action = editing ? 'update' : 'create';
        if (editing) {
          p['ID'] = editing['ID'];
          p['수정일시'] = editing['수정일시'];
        }
        return api(action, p).then(function (res) {
          var e = res.expense;
          var verb = editing ? (res.unchanged ? '바뀐 내용이 없어 저장하지 않았습니다' : '수정했습니다') : '등록했습니다';
          var text = e['ID'] + ' ' + verb + ' (' + e['부서'] + ' ' + e['항목'] + ' ' + won(e['금액']) + '원).';
          if (res.warning) showMsg(text + ' ' + res.warning, 'warn');
          else showMsg(text, 'info');
          if (editing) exitEditMode();
          else resetFormAfterSave();
          return reloadKeepMsg();
        });
      })
      .catch(function (err) {
        var conflict = /먼저 이 지출을 바꿨습니다|삭제된 지출은/.test(err.message);
        if (conflict && state.editing) {
          // 들고 있던 수정일시가 낡았으므로 수정 모드를 풀고 최신 목록을 다시 받는다.
          exitEditMode();
          showMsg('저장하지 못했습니다: ' + err.message + ' 최신 목록을 다시 불러왔으니 확인 후 다시 수정하세요.', 'error');
          return reloadKeepMsg();
        }
        showMsg('저장하지 못했습니다: ' + err.message, 'error');
      })
      .then(function () {
        btn.disabled = false;
        btn.textContent = state.editing ? '수정 저장' : '등록';
      });
  }

  // ===== 수정 모드 =====

  function enterEditMode(id) {
    var e = state.expenses[id];
    if (!e || e['상태'] !== '정상' || !e['내것'] || !state.user) return;
    state.editing = e;
    $('e-date').value = e['일자'];
    $('e-dept').value = e['부서'];
    refillFormItems();
    $('e-item').value = e['항목'];
    $('e-amount').value = e['금액'];
    $('e-memo').value = e['내용'];
    $('form-title').textContent = '지출 수정 — ' + e['ID'];
    $('btn-save').textContent = '수정 저장';
    $('btn-cancel-edit').classList.remove('hidden');
    $('form-section').classList.add('editing');
    markEditingRow();
    clearMsg();
    $('form-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
    $('e-amount').focus({ preventScroll: true });
  }

  function exitEditMode() {
    state.editing = null;
    $('form-title').textContent = '지출 등록';
    $('btn-save').textContent = '등록';
    $('btn-cancel-edit').classList.add('hidden');
    $('form-section').classList.remove('editing');
    $('e-date').value = today();
    $('e-amount').value = '';
    $('e-memo').value = '';
    markEditingRow();
  }

  function markEditingRow() {
    var id = state.editing ? state.editing['ID'] : '';
    Array.prototype.forEach.call($('list-body').querySelectorAll('button[data-act="edit"]'), function (b) {
      var tr = b.closest('tr');
      if (tr) tr.classList.toggle('editing-row', b.getAttribute('data-id') === id);
    });
  }

  function onListClick(ev) {
    var b = ev.target.closest('button[data-act]');
    if (!b) return;
    var act = b.getAttribute('data-act');
    var id = b.getAttribute('data-id');
    if (act === 'edit') enterEditMode(id);
    if (act === 'delete') deleteExpense(id, b);
  }

  // ===== 삭제 =====

  /** 행을 지우지 않고 상태만 '삭제'로 바꾼다. 화면이 본 수정일시를 함께 보내 충돌을 막는다. */
  function deleteExpense(id, btn) {
    var e = state.expenses[id];
    if (!e || e['상태'] !== '정상') return;
    var ok = window.confirm(
      e['ID'] + ' 지출을 삭제할까요?\n\n' +
      e['일자'] + ' · ' + e['부서'] + ' ' + e['항목'] + ' · ' + won(e['금액']) + '원\n' +
      (e['내용'] ? e['내용'] + '\n' : '') +
      '\n시트에서 행은 남고 상태만 \'삭제\'로 바뀌며, 집행액에서 빠집니다.'
    );
    if (!ok) return;

    btn.disabled = true;
    btn.textContent = '삭제 중…';
    api('delete', { 'ID': e['ID'], '수정일시': e['수정일시'] })
      .then(function (res) {
        if (state.editing && state.editing['ID'] === id) exitEditMode();
        var d = res.expense;
        showMsg(d['ID'] + ' 삭제했습니다 (' + d['부서'] + ' ' + d['항목'] + ' ' + won(d['금액']) + '원).', 'info');
        return reloadKeepMsg();
      })
      .catch(function (err) {
        btn.disabled = false;
        btn.textContent = '삭제';
        showMsg('삭제하지 못했습니다: ' + err.message, 'error');
      });
  }

  // ===== 변경이력 =====

  var DIFF_FIELDS = ['일자', '부서', '항목', '금액', '내용', '작성자'];

  function fieldText(f, v) {
    if (f === '금액') return won(v) + '원';
    return v === '' || v === null || v === undefined ? '(빈칸)' : String(v);
  }

  /** 이력 1건을 사람이 읽을 수 있는 HTML 로 바꾼다. */
  function describeLog(l) {
    var b = l['이전값'], a = l['새값'];
    if ((b && typeof b !== 'object') || (a && typeof a !== 'object')) {
      return '<span class="old">' + esc(b) + '</span> → ' + esc(a); // JSON 이 깨진 경우 원문 그대로
    }
    if (l['작업'] === '등록' && a) {
      return esc(a['일자'] + ' · ' + a['부서'] + ' ' + a['항목'] + ' · ' + won(a['금액']) + '원' +
        (a['내용'] ? ' · ' + a['내용'] : '') + ' · 작성자 ' + a['작성자']);
    }
    if (l['작업'] === '삭제' && b) {
      return '상태 정상 → 삭제 <span class="hint">(' + esc(b['일자'] + ' · ' + b['부서'] + ' ' + b['항목'] + ' · ' + won(b['금액']) + '원') + ')</span>';
    }
    if (b && a) {
      var items = DIFF_FIELDS.filter(function (f) { return b[f] !== a[f]; }).map(function (f) {
        return '<li>' + esc(f) + ': <span class="old">' + esc(fieldText(f, b[f])) + '</span> → ' + esc(fieldText(f, a[f])) + '</li>';
      });
      return items.length ? '<ul class="diff">' + items.join('') + '</ul>' : '<span class="hint">바뀐 항목 없음</span>';
    }
    return '-';
  }

  function badgeFor(action) {
    var cls = action === '등록' ? 'add' : action === '수정' ? 'mod' : action === '삭제' ? 'del' : '';
    return '<span class="badge ' + cls + '">' + esc(action) + '</span>';
  }

  function loadHistory() {
    var id = $('h-id').value.trim().toUpperCase();
    if (id && !/^E\d+$/.test(id)) {
      showMsg('대상ID 는 E0012 처럼 입력하세요.', 'error');
      return Promise.resolve();
    }
    var limit = Number($('h-limit').value);
    $('btn-history').disabled = true;
    return api('history', { id: id, limit: limit })
      .then(function (h) {
        $('history-sub').textContent =
          (id ? id + ' 의 ' : '') + '변경이력 ' + h.total + '건 중 최근 ' + h.logs.length + '건 · ' +
          '작업자는 로그인한 사용자 이름입니다.';
        if (!h.logs.length) {
          $('history-body').innerHTML = '<tr><td colspan="5" class="empty">변경이력이 없습니다.</td></tr>';
          return;
        }
        $('history-body').innerHTML = h.logs.map(function (l) {
          return '<tr>' +
            '<td>' + esc(l['일시']) + '</td>' +
            '<td>' + badgeFor(l['작업']) + '</td>' +
            '<td><button type="button" class="link" data-hid="' + esc(l['대상ID']) + '">' + esc(l['대상ID']) + '</button></td>' +
            '<td>' + esc(l['작업자'] || '-') + '</td>' +
            '<td class="wrap">' + describeLog(l) + '</td>' +
            '</tr>';
        }).join('');
      })
      .catch(function (err) {
        $('history-body').innerHTML = '<tr><td colspan="5" class="empty">변경이력을 불러오지 못했습니다: ' + esc(err.message) + '</td></tr>';
      })
      .then(function () { $('btn-history').disabled = false; });
  }

  // ===== 로그인 =====

  function setSession(token, user) {
    state.token = token || '';
    state.user = user || null;
    try {
      if (token) sessionStorage.setItem(TOKEN_KEY, token);
      else sessionStorage.removeItem(TOKEN_KEY);
    } catch (e) { /* 저장소 사용 불가 */ }
    if (!user && state.editing) exitEditMode();
    renderAuth();
  }

  function renderAuth() {
    var on = !!state.user;
    // 목록을 다시 받기 전이라도 로그아웃 즉시 수정·삭제 버튼을 숨긴다.
    document.body.classList.toggle('logged-out', !on);
    $('login-form').classList.toggle('hidden', on);
    $('user-box').classList.toggle('hidden', !on);
    $('who').textContent = on ? state.user.name : '';
    $('author-name').textContent = on ? state.user.name : '';
    $('expense-form').classList.toggle('hidden', !on);
    $('login-note').classList.toggle('hidden', on);
    if (!on) $('pw-panel').classList.add('hidden');
  }

  function onLogin(ev) {
    ev.preventDefault();
    var id = $('l-id').value.trim().toLowerCase();
    var pw = $('l-pw').value;
    if (!id || !pw) { showMsg('아이디와 비밀번호를 입력하세요.', 'error'); return; }
    $('btn-login').disabled = true;
    $('btn-login').textContent = '확인 중…';
    api('login', { id: id, password: pw })
      .then(function (r) {
        $('l-pw').value = '';
        setSession(r.token, r.user);
        showMsg(r.user.name + ' 님, 로그인했습니다.', 'info');
        return reloadKeepMsg(); // '내것' 표시를 받으려면 목록을 다시 불러와야 한다
      })
      .catch(function (err) { showMsg('로그인하지 못했습니다: ' + err.message, 'error'); })
      .then(function () {
        $('btn-login').disabled = false;
        $('btn-login').textContent = '로그인';
      });
  }

  function onLogout() {
    var done = function () {
      setSession(null, null);
      showMsg('로그아웃했습니다.', 'info');
      return reloadKeepMsg();
    };
    api('logout').then(done, done); // 서버 세션이 이미 끝났어도 화면은 로그아웃
  }

  function onChangePassword(ev) {
    ev.preventDefault();
    var oldPw = $('pw-old').value, newPw = $('pw-new').value, newPw2 = $('pw-new2').value;
    if (!oldPw || !newPw) { showMsg('현재 비밀번호와 새 비밀번호를 입력하세요.', 'error'); return; }
    if (newPw.length < 8) { showMsg('새 비밀번호는 8자 이상이어야 합니다.', 'error'); return; }
    if (newPw !== newPw2) { showMsg('새 비밀번호 확인이 일치하지 않습니다.', 'error'); return; }
    $('btn-pw-save').disabled = true;
    api('changePassword', { oldPassword: oldPw, newPassword: newPw })
      .then(function (r) {
        setSession(r.token, r.user);
        ['pw-old', 'pw-new', 'pw-new2'].forEach(function (id) { $(id).value = ''; });
        $('pw-panel').classList.add('hidden');
        showMsg('비밀번호를 바꿨습니다. 다른 곳의 로그인은 끊겼습니다.', 'info');
      })
      .catch(function (err) { showMsg('비밀번호를 바꾸지 못했습니다: ' + err.message, 'error'); })
      .then(function () { $('btn-pw-save').disabled = false; });
  }

  /** 새로고침해도 같은 탭이면 로그인 상태를 이어 간다. 토큰이 끝났으면 조용히 로그아웃 상태로. */
  function restoreSession() {
    var t = '';
    try { t = sessionStorage.getItem(TOKEN_KEY) || ''; } catch (e) { /* 무시 */ }
    if (!t) { renderAuth(); return Promise.resolve(); }
    state.token = t;
    return api('whoami')
      .then(function (r) { setSession(r.user ? t : null, r.user); })
      .catch(function () { setSession(null, null); });
  }

  // ===== 동작 =====

  /** 저장 후 목록을 다시 불러오되, 방금 띄운 메시지는 지우지 않는다. */
  function reloadKeepMsg() {
    var el = $('msg');
    var keep = { text: el.textContent, cls: el.className, seq: msgSeq };
    return Promise.all([load(), loadHistory()]).then(function () {
      // 그 사이 다른 메시지가 떴으면(seq 가 바뀜) 옛 메시지를 되살리지 않는다.
      if (el.className === 'msg' && msgSeq === keep.seq) { el.textContent = keep.text; el.className = keep.cls; }
    });
  }

  function load() {
    var f = readFilters();
    if (f.from && f.to && f.from > f.to) {
      showMsg('시작일이 종료일보다 늦습니다.', 'error');
      return Promise.resolve();
    }
    clearMsg();
    setBusy(true);
    return Promise.all([
      api('list', f),
      api('summary', { dept: f.dept, year: (f.from || today()).slice(0, 4) })
    ])
      .then(function (res) {
        renderList(res[0].expenses, f);
        renderSummary(res[1], f.item);
      })
      .catch(function (err) {
        showMsg('불러오지 못했습니다: ' + err.message, 'error');
      })
      .then(function () { setBusy(false); });
  }

  function init() {
    if (!API_URL) {
      showMsg('config.js 에 웹앱 주소(API_URL)를 넣어 주세요.', 'error');
      return;
    }
    setDefaultFilters();
    setBusy(true);
    restoreSession()
      .then(function () { return api('meta'); })
      .then(function (meta) {
        state.meta = meta;
        fillSelect($('f-dept'), meta.departments);
        fillSelect($('f-item'), meta.items);
        setupForm();
        loadHistory();
        return load();
      })
      .catch(function (err) {
        setBusy(false);
        showMsg('초기 정보를 불러오지 못했습니다: ' + err.message, 'error');
      });

    $('login-form').addEventListener('submit', onLogin);
    $('btn-logout').addEventListener('click', onLogout);
    $('btn-pw').addEventListener('click', function () { $('pw-panel').classList.toggle('hidden'); $('pw-old').focus(); });
    $('btn-pw-cancel').addEventListener('click', function () { $('pw-panel').classList.add('hidden'); });
    $('pw-form').addEventListener('submit', onChangePassword);
    $('btn-search').addEventListener('click', load);
    $('btn-reset').addEventListener('click', function () {
      setDefaultFilters();
      load();
    });
    ['f-dept', 'f-item', 'f-deleted'].forEach(function (id) {
      $(id).addEventListener('change', load);
    });
    $('e-dept').addEventListener('change', refillFormItems);
    $('expense-form').addEventListener('submit', onSubmit);
    $('btn-cancel-edit').addEventListener('click', function () { exitEditMode(); clearMsg(); });
    $('list-body').addEventListener('click', onListClick);
    $('btn-history').addEventListener('click', loadHistory);
    $('btn-history-all').addEventListener('click', function () { $('h-id').value = ''; loadHistory(); });
    $('h-limit').addEventListener('change', loadHistory);
    $('h-id').addEventListener('keydown', function (ev) { if (ev.key === 'Enter') loadHistory(); });
    $('history-body').addEventListener('click', function (ev) {
      var b = ev.target.closest('button[data-hid]');
      if (!b) return;
      $('h-id').value = b.getAttribute('data-hid');
      loadHistory();
    });
  }

  init();
})();
