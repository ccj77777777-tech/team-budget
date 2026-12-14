/**
 * 팀 예산관리 — Apps Script 웹앱
 *
 * 이 스크립트는 예산관리 스프레드시트에 묶인(확장 프로그램 → Apps Script) 스크립트다.
 * 시트: 예산 / 지출 / 변경이력
 *
 * 로그인(10단계): 조회는 누구나, 등록·수정·삭제는 로그인한 사용자가 본인 것만.
 * 사용자는 스프레드시트 메뉴 '예산관리 관리'에서 만든다. 비밀번호는 스크립트 속성에 해시로만 저장한다.
 * 보안 한계: 조회는 공개다. 가상 데이터만 넣는다.
 */

// ===== 설정 =====

var SHEET = {
  BUDGET: '예산',
  EXPENSE: '지출',
  LOG: '변경이력'
};

var HEADERS = {
  BUDGET: ['부서', '항목', '연간예산'],
  // 작성자ID 는 10단계에서 맨 끝에 추가(기존 열 위치 유지). 공개 응답에는 내보내지 않는다.
  EXPENSE: ['ID', '일자', '부서', '항목', '금액', '내용', '작성자', '상태', '수정일시', '작성자ID'],
  // 작업자(로그인 아이디)도 10단계에서 추가. 공개 응답에서는 이름으로 바꿔 내보낸다.
  LOG: ['일시', '작업', '대상ID', '이전값', '새값', '작업자']
};

var TZ = 'Asia/Seoul';

/** 코드 버전. 배포 후 웹앱 주소를 브라우저로 열어 이 값이 보이면 새 버전이 반영된 것이다. */
var APP_VERSION = '1.1.0 (2026-12-14, 10단계 로그인)';

// ===== 1단계: 시트 초기화 =====

/**
 * 시트 3개를 만들고 가상 데이터를 넣는다.
 * 지출 시트에 이미 데이터가 있으면 덮어쓰지 않고 멈춘다.
 * 데이터를 지우고 처음부터 다시 만들려면 setupSheetsForce() 를 실행한다.
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var expense = ss.getSheetByName(SHEET.EXPENSE);
  if (expense && expense.getLastRow() > 1) {
    throw new Error('지출 시트에 이미 데이터가 있습니다. 모두 지우고 다시 만들려면 setupSheetsForce() 를 실행하세요.');
  }
  setupSheets_(ss);
}

/**
 * 주의: 예산·지출·변경이력 시트의 내용을 모두 지우고 가상 데이터로 다시 만든다.
 */
function setupSheetsForce() {
  setupSheets_(SpreadsheetApp.getActiveSpreadsheet());
}

function setupSheets_(ss) {
  var budgetRows = sampleBudgets_();
  var expenseRows = sampleExpenses_();

  writeSheet_(ss, SHEET.BUDGET, HEADERS.BUDGET, budgetRows, {
    textCols: [1, 2],
    moneyCols: [3]
  });
  writeSheet_(ss, SHEET.EXPENSE, HEADERS.EXPENSE, expenseRows, {
    textCols: [1, 2, 3, 4, 6, 7, 8, 9, 10],
    moneyCols: [5]
  });
  writeSheet_(ss, SHEET.LOG, HEADERS.LOG, [], {
    textCols: [1, 2, 3, 4, 5, 6],
    moneyCols: []
  });

  removeEmptyDefaultSheet_(ss);

  Logger.log('완료: 예산 %s행, 지출 %s건, 변경이력 0건', budgetRows.length, expenseRows.length);
}

/** 시트를 비우고 머리글과 데이터를 쓴다. 텍스트 열은 '@' 서식으로 날짜 자동 변환을 막는다. */
function writeSheet_(ss, name, headers, rows, fmt) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();

  var maxRows = sh.getMaxRows();
  fmt.textCols.forEach(function (c) {
    sh.getRange(1, c, maxRows, 1).setNumberFormat('@');
  });
  fmt.moneyCols.forEach(function (c) {
    sh.getRange(2, c, maxRows - 1, 1).setNumberFormat('#,##0');
  });

  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#eeeeee');
  sh.setFrozenRows(1);

  if (rows.length) {
    sh.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
  sh.autoResizeColumns(1, headers.length);
}

/** 새 스프레드시트에 기본으로 있는 빈 시트(시트1 / Sheet1)를 지운다. */
function removeEmptyDefaultSheet_(ss) {
  ['시트1', 'Sheet1'].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(sh);
    }
  });
}

// ===== 2단계: 웹앱 입구 (doGet / doPost) =====

/**
 * 처리할 수 있는 action 목록. auth: true 면 로그인(유효한 token) 필요.
 * 처리 함수는 (params, session) 을 받는다. session 은 로그인 안 했으면 null.
 */
var ACTIONS = {
  meta: { fn: apiMeta_, auth: false },
  list: { fn: apiList_, auth: false },
  summary: { fn: apiSummary_, auth: false },
  history: { fn: apiHistory_, auth: false },
  login: { fn: apiLogin_, auth: false },
  whoami: { fn: apiWhoami_, auth: false },
  logout: { fn: apiLogout_, auth: true },
  changePassword: { fn: apiChangePassword_, auth: true },
  create: { fn: apiCreate_, auth: true },
  update: { fn: apiUpdate_, auth: true },
  delete: { fn: apiDelete_, auth: true }
};

/** 상태 확인용. 브라우저로 웹앱 주소를 열면 이 응답이 보인다. */
function doGet() {
  return json_({ ok: true, data: 'alive', version: APP_VERSION });
}

/**
 * 화면의 모든 요청이 들어오는 곳.
 * 요청: POST, Content-Type: text/plain, 본문 {"action": "...", "params": {...}}
 * 응답: {"ok": true, "data": ...} 또는 {"ok": false, "error": "..."}
 */
function doPost(e) {
  try {
    var body;
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '');
    } catch (parseErr) {
      throw new Error('요청 본문이 올바른 JSON 이 아닙니다.');
    }
    return json_({ ok: true, data: handle_(body) });
  } catch (err) {
    var out = { ok: false, error: String(err && err.message ? err.message : err) };
    if (err && err.code) out.code = err.code;
    return json_(out);
  }
}

/**
 * action 이름으로 처리 함수를 찾아 실행한다. 시험 함수도 이것을 쓴다.
 * 요청 본문: { action, params, token? } — token 은 login 이 돌려준 세션 토큰.
 */
function handle_(body) {
  if (!body || typeof body !== 'object') throw new Error('요청 형식이 올바르지 않습니다.');
  var a = ACTIONS.hasOwnProperty(body.action) ? ACTIONS[body.action] : null;
  if (!a) throw new Error('알 수 없는 action 입니다: ' + body.action);
  var session = getSession_(body.token);
  if (a.auth && !session) throw authError_('로그인이 필요합니다. 다시 로그인하세요.');
  var params = (body.params && typeof body.params === 'object') ? body.params : {};
  return a.fn(params, session);
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== 2단계: 조회 API =====

/** meta: 부서·항목 목록과 예산표. 화면의 선택 상자와 검증에 쓴다. */
function apiMeta_() {
  var budgets = readRows_(SHEET.BUDGET);
  return {
    departments: unique_(budgets.map(function (b) { return b['부서']; })),
    items: unique_(budgets.map(function (b) { return b['항목']; })),
    budgets: budgets
  };
}

/**
 * list: 지출 목록.
 * params: { dept?, item?, from?: 'yyyy-MM-dd', to?: 'yyyy-MM-dd', includeDeleted?: boolean }
 * 일자 내림차순(같으면 ID 내림차순).
 */
function apiList_(p, session) {
  var from = optionalDate_(p.from, '시작일');
  var to = optionalDate_(p.to, '종료일');
  if (from && to && from > to) throw new Error('시작일이 종료일보다 늦습니다.');

  var rows = readRows_(SHEET.EXPENSE).filter(function (r) {
    if (!p.includeDeleted && r['상태'] !== '정상') return false;
    if (p.dept && r['부서'] !== p.dept) return false;
    if (p.item && r['항목'] !== p.item) return false;
    if (from && r['일자'] < from) return false;
    if (to && r['일자'] > to) return false;
    return true;
  });

  rows.sort(function (a, b) {
    if (a['일자'] !== b['일자']) return a['일자'] < b['일자'] ? 1 : -1;
    return a['ID'] < b['ID'] ? 1 : -1;
  });
  return { expenses: rows.map(function (r) { return publicExpense_(r, session); }) };
}

/**
 * 공개 응답용 지출: 작성자ID(로그인 아이디)는 빼고, 로그인한 사람에게는 '내것' 여부를 알려 준다.
 * 아이디를 숨기는 이유: 아이디가 공개되면 남의 계정을 일부러 잠그는 데 쓰일 수 있다.
 */
function publicExpense_(r, session) {
  var o = {};
  HEADERS.EXPENSE.forEach(function (h) { if (h !== '작성자ID') o[h] = r[h]; });
  o['내것'] = !!(session && r['작성자ID'] && r['작성자ID'] === session.id);
  return o;
}

/**
 * summary: 항목별 예산 대비 집행률.
 * params: { dept?, year? } — dept 가 없으면 전체 부서 합계. year 기본값은 올해.
 * 기간 필터와 상관없이 그 해 전체의 '정상' 지출로 계산한다(연간예산 대비이므로).
 */
function apiSummary_(p) {
  var year = String(p.year || Utilities.formatDate(new Date(), TZ, 'yyyy'));
  if (!/^\d{4}$/.test(year)) throw new Error('연도 형식이 올바르지 않습니다: ' + year);

  var budgets = readRows_(SHEET.BUDGET);
  if (p.dept && !budgets.some(function (b) { return b['부서'] === p.dept; })) {
    throw new Error('등록되지 않은 부서입니다: ' + p.dept);
  }

  var byItem = {};
  var order = [];
  budgets.forEach(function (b) {
    if (p.dept && b['부서'] !== p.dept) return;
    var key = b['항목'];
    if (!byItem[key]) {
      byItem[key] = { 항목: key, 연간예산: 0, 집행액: 0 };
      order.push(key);
    }
    byItem[key]['연간예산'] += Number(b['연간예산']) || 0;
  });

  readRows_(SHEET.EXPENSE).forEach(function (r) {
    if (r['상태'] !== '정상') return;
    if (p.dept && r['부서'] !== p.dept) return;
    if (r['일자'].slice(0, 4) !== year) return;
    if (!byItem[r['항목']]) return;
    byItem[r['항목']]['집행액'] += Number(r['금액']) || 0;
  });

  var total = { 항목: '합계', 연간예산: 0, 집행액: 0 };
  var rows = order.map(function (k) {
    var x = byItem[k];
    total['연간예산'] += x['연간예산'];
    total['집행액'] += x['집행액'];
    return finishSummaryRow_(x);
  });

  return { year: year, dept: p.dept || '', rows: rows, total: finishSummaryRow_(total) };
}

function finishSummaryRow_(x) {
  x['잔액'] = x['연간예산'] - x['집행액'];
  x['집행률'] = x['연간예산'] > 0 ? Math.round(x['집행액'] / x['연간예산'] * 1000) / 10 : null;
  return x;
}

// ===== 4단계: 등록 =====

/**
 * create: 지출 1건 등록.
 * params: { 일자, 부서, 항목, 금액, 내용?, 작성자 }
 * 돌려주는 값: { expense, usage, warning? } — 예산을 넘어도 저장하고 warning 으로 알린다.
 */
function apiCreate_(p, session) {
  requireSession_(session);
  return withLock_(function () {
    ensureSchema_();
    var budgets = readRows_(SHEET.BUDGET);
    p = shallowCopy_(p);
    p['작성자'] = session.name; // 작성자는 화면 입력이 아니라 로그인 사용자로 채운다
    var v = validateExpense_(p, budgets);

    var sh = getSheet_(SHEET.EXPENSE);
    var rows = readRows_(SHEET.EXPENSE);

    var expense = {
      'ID': nextId_(rows),
      '일자': v['일자'],
      '부서': v['부서'],
      '항목': v['항목'],
      '금액': v['금액'],
      '내용': v['내용'],
      '작성자': v['작성자'],
      '상태': '정상',
      '수정일시': now_(),
      '작성자ID': session.id
    };
    sh.getRange(sh.getLastRow() + 1, 1, 1, HEADERS.EXPENSE.length)
      .setValues([HEADERS.EXPENSE.map(function (h) { return expense[h]; })]);

    appendLog_('등록', expense['ID'], null, expense, session.id);
    SpreadsheetApp.flush();

    var usage = budgetUsage_(budgets, rows.concat([expense]), v['부서'], v['항목'], v['일자'].slice(0, 4));
    var result = { expense: publicExpense_(expense, session), usage: usage };
    if (usage['집행액'] > usage['연간예산']) result.warning = overBudgetMessage_(usage);
    return result;
  });
}

// ===== 5단계: 수정 =====

/**
 * update: 지출 1건 수정.
 * params: { ID, 수정일시, 일자, 부서, 항목, 금액, 내용?, 작성자 }
 * - 수정일시: 화면이 불러온 시점의 값. 시트 값과 다르면 그 사이 누가 고친 것이므로 거절한다.
 * - '삭제' 상태 건은 수정할 수 없다. ID·상태는 바꿀 수 없다.
 * 돌려주는 값: { expense, usage, warning?, unchanged? }
 */
function apiUpdate_(p, session) {
  requireSession_(session);
  return withLock_(function () {
    ensureSchema_();
    p = shallowCopy_(p);
    var rows = readRows_(SHEET.EXPENSE);
    var before = findExpense_(rows, p['ID']);
    assertOwner_(before, session);
    assertEditable_(before, p['수정일시']);

    var budgets = readRows_(SHEET.BUDGET);
    p['작성자'] = session.name;
    var v = validateExpense_(p, budgets);

    var fields = ['일자', '부서', '항목', '금액', '내용', '작성자'];
    var changed = fields.some(function (f) { return v[f] !== before[f]; });
    if (!changed) {
      return { expense: publicExpense_(before, session), usage: budgetUsage_(budgets, rows, before['부서'], before['항목'], before['일자'].slice(0, 4)), unchanged: true };
    }

    var after = copyExpense_(before);
    fields.forEach(function (f) { after[f] = v[f]; });
    after['수정일시'] = now_();

    writeExpense_(before['_row'], after);
    appendLog_('수정', after['ID'], copyExpense_(before), after, session.id);
    SpreadsheetApp.flush();

    var others = rows.filter(function (r) { return r['ID'] !== after['ID']; }).concat([after]);
    var usage = budgetUsage_(budgets, others, after['부서'], after['항목'], after['일자'].slice(0, 4));
    var result = { expense: publicExpense_(after, session), usage: usage };
    if (usage['집행액'] > usage['연간예산']) result.warning = overBudgetMessage_(usage);
    return result;
  });
}

// ===== 6단계: 삭제 =====

/**
 * delete: 지출 1건 삭제. 행은 지우지 않고 상태를 '삭제'로 바꾼다.
 * params: { ID, 수정일시 } — 수정일시가 시트 값과 다르면(그 사이 누가 고침) 거절.
 * 돌려주는 값: { expense }
 */
function apiDelete_(p, session) {
  requireSession_(session);
  return withLock_(function () {
    ensureSchema_();
    p = p || {};
    var rows = readRows_(SHEET.EXPENSE);
    var before = findExpense_(rows, p['ID']);
    assertOwner_(before, session);
    assertEditable_(before, p['수정일시']);

    var after = copyExpense_(before);
    after['상태'] = '삭제';
    after['수정일시'] = now_();

    writeExpense_(before['_row'], after);
    appendLog_('삭제', after['ID'], copyExpense_(before), after, session.id);
    SpreadsheetApp.flush();
    return { expense: publicExpense_(after, session) };
  });
}

// ===== 7단계: 변경이력 조회 =====

/**
 * history: 변경이력 최신순.
 * params: { limit?: 1~500 (기본 50), id?: 대상ID 로 거르기 }
 * 이전값·새값은 JSON 을 풀어 객체로 돌려준다(풀 수 없으면 원래 문자열).
 * 돌려주는 값: { logs[], total } — total 은 거른 뒤 전체 건수.
 */
function apiHistory_(p) {
  p = p || {};
  var limit = Number(p.limit || 50);
  if (!(limit >= 1 && limit <= 500) || Math.floor(limit) !== limit) {
    throw new Error('limit 은 1~500 사이 정수여야 합니다: ' + p.limit);
  }
  var id = p.id ? String(p.id).trim().toUpperCase() : '';

  var logs = readRows_(SHEET.LOG).filter(function (r) { return !id || r['대상ID'] === id; });
  var total = logs.length;
  // 시트에는 시간순으로 쌓이므로 뒤에서부터 자른다.
  var names = userNames_();
  logs = logs.slice(-limit).reverse().map(function (r) {
    var actor = r['작업자'] || '';
    return {
      일시: r['일시'],
      작업: r['작업'],
      대상ID: r['대상ID'],
      // 아이디는 숨기고 이름으로 보여 준다. 로그인 도입 전 기록은 '-'.
      작업자: actor ? (names[actor] || '(삭제된 사용자)') : '-',
      이전값: stripAuthorId_(parseJsonOr_(r['이전값'])),
      새값: stripAuthorId_(parseJsonOr_(r['새값']))
    };
  });
  return { logs: logs, total: total };
}

function stripAuthorId_(v) {
  if (v && typeof v === 'object') delete v['작성자ID'];
  return v;
}

function parseJsonOr_(s) {
  if (!s) return null;
  try { return JSON.parse(s); } catch (e) { return s; }
}

function findExpense_(rows, id) {
  if (!id) throw new Error('ID 가 없습니다.');
  for (var i = 0; i < rows.length; i++) {
    if (rows[i]['ID'] === id) return rows[i];
  }
  throw new Error('지출을 찾을 수 없습니다: ' + id);
}

/** 본인이 등록한 지출인지 확인한다. 로그인 도입 전 데이터(작성자ID 없음)는 아무도 고칠 수 없다. */
function assertOwner_(row, session) {
  if (!row['작성자ID'] || row['작성자ID'] !== session.id) {
    throw new Error('본인이 등록한 지출만 수정·삭제할 수 있습니다: ' + row['ID']);
  }
}

/** 수정·삭제 가능 여부: 정상 상태이고, 화면이 본 수정일시가 지금 시트 값과 같아야 한다. */
function assertEditable_(row, seenUpdatedAt) {
  if (row['상태'] !== '정상') throw new Error('삭제된 지출은 바꿀 수 없습니다: ' + row['ID']);
  if (!seenUpdatedAt) throw new Error('수정일시가 없습니다. 목록을 새로고침하세요.');
  if (seenUpdatedAt !== row['수정일시']) {
    throw new Error('다른 사람이 먼저 이 지출을 바꿨습니다(' + row['수정일시'] + '). 목록을 새로고침한 뒤 다시 시도하세요.');
  }
}

function copyExpense_(r) {
  var o = {};
  HEADERS.EXPENSE.forEach(function (h) { o[h] = r[h]; });
  return o;
}

function writeExpense_(rowNumber, obj) {
  getSheet_(SHEET.EXPENSE)
    .getRange(rowNumber, 1, 1, HEADERS.EXPENSE.length)
    .setValues([HEADERS.EXPENSE.map(function (h) { return obj[h] === undefined ? '' : obj[h]; })]);
}

/**
 * 등록·수정 입력을 검사하고 정리된 값을 돌려준다. 문제가 있으면 오류를 던진다.
 * - 일자: yyyy-MM-dd 실제 날짜
 * - 부서·항목: 예산 시트에 있는 조합
 * - 금액: 1 이상의 정수 (쉼표 허용)
 * - 내용·작성자: 길이 제한, 수식으로 해석될 수 있는 글자(= + - @)로 시작 금지
 */
function validateExpense_(p, budgets) {
  p = p || {};
  var date = p['일자'];
  if (!isValidDate_(date)) throw new Error('일자 형식이 올바르지 않습니다(yyyy-MM-dd): ' + (date || '(비어 있음)'));

  var dept = cleanText_(p['부서'], '부서', 50, true);
  var item = cleanText_(p['항목'], '항목', 50, true);
  if (!budgets.some(function (b) { return b['부서'] === dept; })) {
    throw new Error('등록되지 않은 부서입니다: ' + dept);
  }
  if (!budgets.some(function (b) { return b['부서'] === dept && b['항목'] === item; })) {
    throw new Error('등록되지 않은 항목입니다: ' + dept + ' / ' + item);
  }

  return {
    '일자': date,
    '부서': dept,
    '항목': item,
    '금액': parseAmount_(p['금액']),
    '내용': cleanText_(p['내용'], '내용', 200, false),
    '작성자': cleanText_(p['작성자'], '작성자', 30, true)
  };
}

function parseAmount_(v) {
  var s = (typeof v === 'number') ? String(v) : String(v === null || v === undefined ? '' : v).replace(/,/g, '').trim();
  if (!/^\d+$/.test(s)) throw new Error('금액은 1원 이상의 정수여야 합니다: ' + (v === '' || v === undefined ? '(비어 있음)' : v));
  var n = Number(s);
  if (n <= 0) throw new Error('금액은 1원 이상이어야 합니다.');
  if (n > 1000000000000) throw new Error('금액이 너무 큽니다.');
  return n;
}

function cleanText_(v, label, maxLen, required) {
  var s = String(v === null || v === undefined ? '' : v).trim();
  if (required && !s) throw new Error(label + '을(를) 입력하세요.');
  if (s.length > maxLen) throw new Error(label + '은(는) ' + maxLen + '자 이하로 입력하세요.');
  if (/^[=+\-@]/.test(s)) throw new Error(label + '은(는) =, +, -, @ 로 시작할 수 없습니다.');
  return s;
}

/** 해당 부서·항목의 그 해 '정상' 지출 합과 연간예산. */
function budgetUsage_(budgets, expenses, dept, item, year) {
  var budget = 0;
  budgets.forEach(function (b) {
    if (b['부서'] === dept && b['항목'] === item) budget += Number(b['연간예산']) || 0;
  });
  var spent = 0;
  expenses.forEach(function (r) {
    if (r['상태'] === '정상' && r['부서'] === dept && r['항목'] === item && String(r['일자']).slice(0, 4) === year) {
      spent += Number(r['금액']) || 0;
    }
  });
  return finishSummaryRow_({ 부서: dept, 항목: item, 연도: year, 연간예산: budget, 집행액: spent });
}

function overBudgetMessage_(u) {
  return '예산 초과: ' + u['부서'] + ' ' + u['항목'] + ' ' + u['연도'] + '년 연간예산 ' +
    comma_(u['연간예산']) + '원 중 ' + comma_(u['집행액']) + '원 집행 (' + u['집행률'] + '%)';
}

function comma_(n) {
  return String(n).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

/** 기존 최대 ID 다음 번호. E0030 → E0031. */
function nextId_(rows) {
  var max = 0;
  rows.forEach(function (r) {
    var m = /^E(\d+)$/.exec(r['ID']);
    if (m) max = Math.max(max, Number(m[1]));
  });
  var n = max + 1;
  return 'E' + (n < 10000 ? ('000' + n).slice(-4) : String(n));
}

/**
 * 변경이력 1행 추가. 이전값·새값은 JSON 문자열.
 * 일시는 지출의 수정일시와 같은 값을 써서 두 시트의 시각이 어긋나지 않게 한다.
 */
function appendLog_(action, id, before, after, actorId) {
  var sh = getSheet_(SHEET.LOG);
  sh.getRange(sh.getLastRow() + 1, 1, 1, HEADERS.LOG.length).setValues([[
    (after && after['수정일시']) || now_(),
    action,
    id,
    before ? JSON.stringify(before) : '',
    after ? JSON.stringify(after) : '',
    actorId || ''
  ]]);
}

/**
 * 10단계 이전에 만든 시트에 새 열(지출 '작성자ID', 변경이력 '작업자')의 머리글을 붙인다.
 * 기존 데이터는 건드리지 않는다.
 */
function ensureSchema_() {
  [[SHEET.EXPENSE, HEADERS.EXPENSE], [SHEET.LOG, HEADERS.LOG]].forEach(function (x) {
    var sh = getSheet_(x[0]);
    var headers = x[1];
    var current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    headers.forEach(function (h, i) {
      if (current[i] === '' || current[i] === null) {
        sh.getRange(1, i + 1, sh.getMaxRows(), 1).setNumberFormat('@');
        sh.getRange(1, i + 1).setValue(h).setFontWeight('bold').setBackground('#eeeeee');
      } else if (String(current[i]) !== h) {
        throw new Error(x[0] + ' 시트 ' + (i + 1) + '번째 열 머리글이 "' + current[i] + '" 입니다. "' + h + '" 이어야 합니다.');
      }
    });
  });
}

function shallowCopy_(o) {
  var c = {};
  Object.keys(o || {}).forEach(function (k) { c[k] = o[k]; });
  return c;
}

/** 쓰기 작업 전체를 스크립트 잠금 안에서 실행한다. 10초 안에 잠금을 못 얻으면 오류. */
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('다른 사람이 저장 중입니다. 잠시 후 다시 시도하세요.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// ===== 10단계: 로그인 =====
//
// 사용자: 스크립트 속성 'user:<아이디>' = {name, salt, hash, ver}
//   - 비밀번호는 소금(salt) + SHA-256 반복 해시로만 저장한다. 원문은 어디에도 남기지 않는다.
//   - ver 는 비밀번호를 바꿀 때마다 1씩 올라가 이전 세션을 무효로 만든다.
// 세션: 스크립트 캐시 'sess:<토큰>' = {id, ver, gen}, 6시간(캐시 최대값).
//   - gen 은 '모든 로그인 끊기' 를 할 때 올라가는 세대 번호(스크립트 속성 'session_gen').
// 잠금: 스크립트 캐시 'fail:<아이디>' = 연속 실패 횟수. 5번이면 10분 잠금.

var AUTH = {
  SESSION_SECONDS: 21600,   // 6시간 (CacheService 최대)
  MAX_FAILS: 5,
  LOCK_SECONDS: 600,        // 10분
  HASH_ROUNDS: 2000,
  ID_RE: /^[a-z0-9_.-]{3,20}$/,
  MIN_PASSWORD: 8
};

/** login: { id, password } → { token, user: {id, name} } */
function apiLogin_(p) {
  var id = String(p.id || '').trim().toLowerCase();
  var password = String(p.password || '');
  if (!AUTH.ID_RE.test(id) || !password) throw new Error('아이디 또는 비밀번호가 올바르지 않습니다.');

  var cache = CacheService.getScriptCache();
  var failKey = 'fail:' + id;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= AUTH.MAX_FAILS) {
    throw new Error('비밀번호를 ' + AUTH.MAX_FAILS + '번 틀려 잠겼습니다. 10분 뒤에 다시 시도하세요.');
  }

  var user = getUser_(id);
  // 없는 아이디도 같은 계산을 해서 응답 시간으로 아이디 존재 여부를 알 수 없게 한다.
  var ok = verifyPassword_(password, user ? user.salt : 'no-such-user', user ? user.hash : '');
  if (!user || !ok) {
    fails += 1;
    cache.put(failKey, String(fails), AUTH.LOCK_SECONDS);
    var left = AUTH.MAX_FAILS - fails;
    throw new Error('아이디 또는 비밀번호가 올바르지 않습니다.' + (left > 0 ? ' (남은 시도 ' + left + '번)' : ' 10분 동안 잠깁니다.'));
  }

  cache.remove(failKey);
  return { token: newSession_(id, user), user: { id: id, name: user.name } };
}

/** whoami: 토큰이 유효하면 { user }, 아니면 { user: null }. 새로고침 때 로그인 상태 복원용. */
function apiWhoami_(p, session) {
  return { user: session ? { id: session.id, name: session.name } : null };
}

/** logout: 이 세션을 끝낸다. */
function apiLogout_(p, session) {
  CacheService.getScriptCache().remove('sess:' + session.token);
  return { loggedOut: true };
}

/** changePassword: { oldPassword, newPassword } → 새 토큰. 기존 세션은 모두 무효가 된다. */
function apiChangePassword_(p, session) {
  requireSession_(session);
  return withLock_(function () {
    var user = getUser_(session.id);
    if (!user || !verifyPassword_(String(p.oldPassword || ''), user.salt, user.hash)) {
      throw new Error('현재 비밀번호가 올바르지 않습니다.');
    }
    checkPasswordRule_(String(p.newPassword || ''));
    var updated = setUserPassword_(session.id, user.name, String(p.newPassword), user.ver + 1);
    CacheService.getScriptCache().remove('sess:' + session.token);
    return { token: newSession_(session.id, updated), user: { id: session.id, name: updated.name } };
  });
}

/** 토큰으로 세션을 찾는다. 없거나, 사용자가 지워졌거나, 비밀번호가 바뀌었거나, 모두 끊기를 했으면 null. */
function getSession_(token) {
  if (!token || typeof token !== 'string' || !/^[a-f0-9]{64}$/.test(token)) return null;
  var raw = CacheService.getScriptCache().get('sess:' + token);
  if (!raw) return null;
  var s;
  try { s = JSON.parse(raw); } catch (e) { return null; }
  var user = getUser_(s.id);
  if (!user || user.ver !== s.ver || s.gen !== sessionGen_()) return null;
  return { id: s.id, name: user.name, token: token };
}

function newSession_(id, user) {
  var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  CacheService.getScriptCache().put('sess:' + token,
    JSON.stringify({ id: id, ver: user.ver, gen: sessionGen_() }), AUTH.SESSION_SECONDS);
  return token;
}

function sessionGen_() {
  return Number(PropertiesService.getScriptProperties().getProperty('session_gen') || 0);
}

function requireSession_(session) {
  if (!session) throw authError_('로그인이 필요합니다. 다시 로그인하세요.');
}

function authError_(message) {
  var e = new Error(message);
  e.code = 'AUTH_REQUIRED';
  return e;
}

function getUser_(id) {
  var raw = PropertiesService.getScriptProperties().getProperty('user:' + id);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

/** { 아이디: 이름 } — 변경이력에 아이디 대신 이름을 보여 줄 때 쓴다. */
function userNames_() {
  var props = PropertiesService.getScriptProperties().getProperties();
  var out = {};
  Object.keys(props).forEach(function (k) {
    if (k.indexOf('user:') !== 0) return;
    try { out[k.slice(5)] = JSON.parse(props[k]).name; } catch (e) { /* 무시 */ }
  });
  return out;
}

function setUserPassword_(id, name, password, ver) {
  var salt = Utilities.getUuid();
  var user = { name: name, salt: salt, hash: hashPassword_(password, salt), ver: ver };
  PropertiesService.getScriptProperties().setProperty('user:' + id, JSON.stringify(user));
  return user;
}

function checkPasswordRule_(password) {
  if (password.length < AUTH.MIN_PASSWORD) throw new Error('비밀번호는 ' + AUTH.MIN_PASSWORD + '자 이상이어야 합니다.');
  if (password.length > 100) throw new Error('비밀번호가 너무 깁니다.');
}

/** 소금 + SHA-256 을 HASH_ROUNDS 번 반복. 결과는 base64. */
function hashPassword_(password, salt) {
  var saltBytes = Utilities.newBlob(salt).getBytes();
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  for (var i = 0; i < AUTH.HASH_ROUNDS; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes.concat(saltBytes));
  }
  return Utilities.base64Encode(bytes);
}

function verifyPassword_(password, salt, expectedHash) {
  var actual = hashPassword_(password, salt);
  if (!expectedHash || actual.length !== expectedHash.length) return false;
  var diff = 0;
  for (var i = 0; i < actual.length; i++) diff |= actual.charCodeAt(i) ^ expectedHash.charCodeAt(i);
  return diff === 0;
}

// ===== 10단계: 사용자 관리 메뉴 (스프레드시트에서 실행) =====
// 비밀번호는 메뉴 입력창에 직접 넣는다. 코드·파일에 쓰지 않는다.

/** 스프레드시트를 열면 '예산관리 관리' 메뉴를 만든다. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('예산관리 관리')
    .addItem('사용자 추가', 'menuAddUser')
    .addItem('비밀번호 재설정', 'menuResetPassword')
    .addItem('사용자 삭제', 'menuDeleteUser')
    .addItem('사용자 목록', 'menuListUsers')
    .addSeparator()
    .addItem('모든 로그인 끊기', 'menuKickAll')
    .addToUi();
}

function menuAddUser() {
  var id = askText_('사용자 추가 (1/3)', '아이디: 영문 소문자·숫자·_.- 3~20자');
  if (id === null) return;
  id = id.trim().toLowerCase();
  if (!AUTH.ID_RE.test(id)) return alert_('아이디 형식이 올바르지 않습니다: ' + id);
  if (getUser_(id)) return alert_('이미 있는 아이디입니다: ' + id);
  var name = askText_('사용자 추가 (2/3)', '이름 (작성자로 표시됨, 가상 이름 권장)');
  if (name === null) return;
  name = name.trim();
  if (!name || name.length > 30 || /^[=+\-@]/.test(name)) return alert_('이름은 1~30자이고 =, +, -, @ 로 시작할 수 없습니다.');
  var pw = askText_('사용자 추가 (3/3)', '비밀번호 (8자 이상). 입력창은 글자가 가려지지 않으니 주변을 확인하세요.');
  if (pw === null) return;
  try { checkPasswordRule_(pw); } catch (e) { return alert_(e.message); }
  withLock_(function () { setUserPassword_(id, name, pw, 1); });
  alert_('사용자를 추가했습니다: ' + id + ' (' + name + ')');
}

function menuResetPassword() {
  var id = askText_('비밀번호 재설정', '아이디');
  if (id === null) return;
  id = id.trim().toLowerCase();
  var user = getUser_(id);
  if (!user) return alert_('없는 아이디입니다: ' + id);
  var pw = askText_('비밀번호 재설정', id + ' 의 새 비밀번호 (8자 이상)');
  if (pw === null) return;
  try { checkPasswordRule_(pw); } catch (e) { return alert_(e.message); }
  withLock_(function () { setUserPassword_(id, user.name, pw, user.ver + 1); });
  CacheService.getScriptCache().remove('fail:' + id); // 잠금도 풀어 준다
  alert_('비밀번호를 바꿨습니다. ' + id + ' 의 기존 로그인은 끊겼습니다.');
}

function menuDeleteUser() {
  var id = askText_('사용자 삭제', '삭제할 아이디 (그 사람이 등록한 지출은 남지만 아무도 수정·삭제할 수 없게 됩니다)');
  if (id === null) return;
  id = id.trim().toLowerCase();
  if (!getUser_(id)) return alert_('없는 아이디입니다: ' + id);
  PropertiesService.getScriptProperties().deleteProperty('user:' + id);
  alert_('사용자를 삭제했습니다: ' + id);
}

function menuListUsers() {
  var names = userNames_();
  var ids = Object.keys(names).sort();
  alert_(ids.length ? ids.map(function (id) { return id + ' — ' + names[id]; }).join('\n') : '사용자가 없습니다.');
}

function menuKickAll() {
  PropertiesService.getScriptProperties().setProperty('session_gen', String(sessionGen_() + 1));
  alert_('모든 사용자의 로그인을 끊었습니다. 다시 로그인해야 합니다.');
}

function askText_(title, prompt) {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt(title, prompt, ui.ButtonSet.OK_CANCEL);
  return r.getSelectedButton() === ui.Button.OK ? r.getResponseText() : null;
}

function alert_(msg) {
  SpreadsheetApp.getUi().alert(msg);
}

// ===== 공통 도우미 =====

function getSheet_(sheetName) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sh) throw new Error('시트가 없습니다: ' + sheetName + ' (setupSheets 를 먼저 실행하세요)');
  return sh;
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

/** 시트를 읽어 [{머리글: 값}] 배열로 돌려준다. 날짜 셀은 문자열로 바꾼다. */
function readRows_(sheetName) {
  var sh = getSheet_(sheetName);
  var values = sh.getDataRange().getValues();
  if (values.length < 2) return [];

  var headers = values[0].map(String);
  return values.slice(1)
    .map(function (row, i) {
      var obj = {};
      headers.forEach(function (h, j) { obj[h] = normalizeCell_(h, row[j]); });
      // 시트의 실제 행 번호. 열거되지 않으므로 JSON 응답에는 나가지 않는다.
      Object.defineProperty(obj, '_row', { value: i + 2, enumerable: false });
      return { obj: obj, empty: !row.some(function (v) { return v !== ''; }) };
    })
    .filter(function (x) { return !x.empty; })
    .map(function (x) { return x.obj; });
}

/** 누군가 시트에서 직접 고쳐 날짜 셀이 Date 가 되어도 문자열로 맞춘다. */
function normalizeCell_(header, v) {
  if (v instanceof Date) {
    var pattern = (header === '일자') ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss';
    return Utilities.formatDate(v, TZ, pattern);
  }
  if (header === '금액' || header === '연간예산') return Number(v) || 0;
  return (v === null || v === undefined) ? '' : String(v);
}

/** 값이 있으면 yyyy-MM-dd 형식의 실제 날짜인지 검사해 돌려주고, 없으면 ''. */
function optionalDate_(v, label) {
  if (v === undefined || v === null || v === '') return '';
  if (!isValidDate_(v)) throw new Error(label + ' 형식이 올바르지 않습니다(yyyy-MM-dd): ' + v);
  return v;
}

function isValidDate_(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  var parts = s.split('-').map(Number);
  var d = new Date(parts[0], parts[1] - 1, parts[2]);
  return d.getFullYear() === parts[0] && d.getMonth() === parts[1] - 1 && d.getDate() === parts[2];
}

function unique_(arr) {
  var seen = {};
  return arr.filter(function (x) {
    if (seen[x]) return false;
    seen[x] = true;
    return true;
  });
}

// ===== 2단계: 편집기에서 돌려 보는 시험 함수 =====

/** 부서 3개, 항목 4개, 예산 12행이 나오면 정상. */
function testMeta() {
  var m = handle_({ action: 'meta' });
  Logger.log('부서: %s', m.departments.join(', '));
  Logger.log('항목: %s', m.items.join(', '));
  Logger.log('예산 행 수: %s', m.budgets.length);
}

/** 전체 30건, 영업팀 출장비 6건, 1분기 9건이 나오면 정상(가상 데이터 기준). */
function testList() {
  Logger.log('전체: %s건', handle_({ action: 'list' }).expenses.length);
  Logger.log('영업팀 출장비: %s건', handle_({ action: 'list', params: { dept: '영업팀', item: '출장비' } }).expenses.length);
  Logger.log('1분기: %s건', handle_({ action: 'list', params: { from: '2026-01-01', to: '2026-03-31' } }).expenses.length);
  try {
    handle_({ action: 'list', params: { from: '2026-13-01' } });
    Logger.log('오류: 잘못된 날짜가 통과했습니다');
  } catch (err) {
    Logger.log('잘못된 날짜 거절 OK: %s', err.message);
  }
}

/**
 * 영업팀 출장비 93.3%, 소모품비 105.7%, 전체 부서 합계 집행액 14016000 이 나오면 정상(가상 데이터 기준).
 */
function testSummary() {
  var s = handle_({ action: 'summary', params: { dept: '영업팀', year: '2026' } });
  s.rows.concat([s.total]).forEach(function (r) {
    Logger.log(r['항목'] + ' | 예산 ' + r['연간예산'] + ' | 집행 ' + r['집행액'] +
      ' | 잔액 ' + r['잔액'] + ' | ' + r['집행률'] + '%');
  });
  var all = handle_({ action: 'summary', params: { year: '2026' } });
  Logger.log('전체 부서 합계 집행액: %s', all.total['집행액']);
}

/** doPost 를 웹 요청처럼 흉내 내 JSON 응답을 확인한다. */
function testDoPost() {
  var ok = doPost({ postData: { contents: JSON.stringify({ action: 'meta' }) } });
  Logger.log(ok.getContent().slice(0, 200));
  var bad = doPost({ postData: { contents: '이건 JSON 아님' } });
  Logger.log(bad.getContent());
  var unknown = doPost({ postData: { contents: JSON.stringify({ action: 'nope' }) } });
  Logger.log(unknown.getContent());
}

// ===== 4단계: 시험 함수 =====

/** 잘못된 입력이 모두 거절되는지 본다. 시트에 아무것도 쓰지 않는다. */
function testCreateValidation() {
  var good = { 일자: '2026-12-14', 부서: '기획팀', 항목: '회의비', 금액: 10000, 내용: '시험', 작성자: '시험가상' };
  var cases = [
    ['금액 0', { 금액: 0 }],
    ['금액 음수', { 금액: -500 }],
    ['금액 소수', { 금액: 10.5 }],
    ['금액 문자', { 금액: '만원' }],
    ['없는 부서', { 부서: '총무팀' }],
    ['없는 항목', { 항목: '접대비' }],
    ['잘못된 날짜', { 일자: '2026-02-30' }],
    ['작성자 없음', { 작성자: '' }],
    ['수식 시작', { 내용: '=IMPORTXML("x")' }]
  ];
  var budgets = readRows_(SHEET.BUDGET);
  cases.forEach(function (c) {
    var p = JSON.parse(JSON.stringify(good));
    Object.keys(c[1]).forEach(function (k) { p[k] = c[1][k]; });
    try {
      validateExpense_(p, budgets);
      Logger.log('실패(통과되면 안 됨): ' + c[0]);
    } catch (err) {
      Logger.log('거절 OK — ' + c[0] + ': ' + err.message);
    }
  });
  validateExpense_(good, budgets);
  Logger.log('정상 입력 통과 OK');
}

/**
 * 실제로 1건 등록한다(지출·변경이력 시트에 1행씩 추가됨). 시험용 세션으로 실행한다.
 * 영업팀 소모품비는 이미 초과라 warning 이 나와야 정상.
 */
function testCreateOne() {
  var r = apiCreate_({
    일자: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    부서: '영업팀', 항목: '소모품비', 금액: 12000, 내용: '시험 등록(지워도 됨)'
  }, TEST_SESSION_);
  Logger.log('등록: ' + JSON.stringify(r.expense));
  Logger.log('경고: ' + (r.warning || '(없음)'));
}

/** 편집기 시험용 가짜 세션. 웹 요청으로는 만들 수 없다(handle_ 는 캐시의 세션만 믿는다). */
var TEST_SESSION_ = { id: '__test__', name: '시험가상', token: '' };

// ===== 5단계: 시험 함수 =====

/**
 * 시험용 지출을 1건 등록하고 내용을 고친다(지출 1행 추가, 변경이력 2행 추가).
 * 이어서 옛 수정일시로 다시 수정해 충돌로 거절되는지, 남의 지출(E0001) 수정이 거절되는지 본다.
 */
function testUpdateOne() {
  var e = apiCreate_({
    일자: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    부서: '기획팀', 항목: '회의비', 금액: 1000, 내용: '수정 시험(지워도 됨)'
  }, TEST_SESSION_).expense;
  var p = shallowCopy_(e);
  p['내용'] = e['내용'] + ' (수정됨)';

  var r = apiUpdate_(p, TEST_SESSION_);
  Logger.log('수정됨: ' + JSON.stringify(r.expense));

  try {
    apiUpdate_(p, TEST_SESSION_); // p['수정일시'] 는 옛 값
    Logger.log('실패: 옛 수정일시로 수정이 통과했습니다');
  } catch (err) {
    Logger.log('충돌 거절 OK: ' + err.message);
  }
  try {
    var other = handle_({ action: 'list' }).expenses.filter(function (x) { return x['ID'] === 'E0001'; })[0];
    if (other) {
      apiUpdate_(shallowCopy_(other), TEST_SESSION_);
      Logger.log('실패: 남의 지출 수정이 통과했습니다');
    }
  } catch (err) {
    Logger.log('남의 지출 거절 OK: ' + err.message);
  }
}

// ===== 6단계: 시험 함수 =====

/**
 * 시험용 지출을 1건 등록한 뒤 삭제한다(지출 1행 추가 후 상태 '삭제', 변경이력 2행 추가).
 * 기존 가상 데이터는 건드리지 않는다. 이어서 같은 건 재삭제·수정이 거절되는지 본다.
 */
function testDeleteOne() {
  var created = apiCreate_({
    일자: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    부서: '기획팀', 항목: '소모품비', 금액: 1000, 내용: '삭제 시험(지워도 됨)'
  }, TEST_SESSION_).expense;
  Logger.log('등록: ' + created['ID']);

  var deleted = apiDelete_({ ID: created['ID'], 수정일시: created['수정일시'] }, TEST_SESSION_).expense;
  Logger.log('삭제: ' + JSON.stringify(deleted));

  var stillThere = handle_({ action: 'list', params: { includeDeleted: true } }).expenses
    .some(function (e) { return e['ID'] === created['ID'] && e['상태'] === '삭제'; });
  Logger.log('행이 남아 있고 상태가 삭제인가: ' + stillThere);

  var normalList = handle_({ action: 'list' }).expenses
    .some(function (e) { return e['ID'] === created['ID']; });
  Logger.log('기본 목록에서 빠졌는가: ' + !normalList);

  try {
    apiDelete_({ ID: deleted['ID'], 수정일시: deleted['수정일시'] }, TEST_SESSION_);
    Logger.log('실패: 재삭제가 통과했습니다');
  } catch (err) {
    Logger.log('재삭제 거절 OK: ' + err.message);
  }
  try {
    var p = shallowCopy_(deleted);
    p['금액'] = 2000;
    apiUpdate_(p, TEST_SESSION_);
    Logger.log('실패: 삭제 건 수정이 통과했습니다');
  } catch (err) {
    Logger.log('삭제 건 수정 거절 OK: ' + err.message);
  }
}

// ===== 7단계: 시험 함수 =====

/** 최근 변경이력 10건을 로그로 보여 준다. 시트에 아무것도 쓰지 않는다. */
function testHistory() {
  var h = handle_({ action: 'history', params: { limit: 10 } });
  Logger.log('변경이력 전체 ' + h.total + '건 중 최근 ' + h.logs.length + '건');
  h.logs.forEach(function (l) {
    Logger.log(l['일시'] + ' | ' + l['작업'] + ' | ' + l['대상ID'] +
      ' | 이전 금액 ' + (l['이전값'] ? l['이전값']['금액'] : '-') +
      ' | 새 금액 ' + (l['새값'] ? l['새값']['금액'] : '-'));
  });
}

// ===== 10단계: 시험 함수 =====

/**
 * 로그인 흐름 전체를 시험한다. 처음 한 번 실행하면 새 권한(캐시·속성)을 허용하게 된다.
 * 임시 사용자 '__authtest__' 를 만들었다가 마지막에 지운다. 시트에는 쓰지 않는다.
 */
function testAuthFlow() {
  var id = '__authtest__';
  var pw = Utilities.getUuid(); // 매번 무작위. 어디에도 저장하지 않는다.
  setUserPassword_(id, '인증시험', pw, 1);
  try {
    var noToken = doPost({ postData: { contents: JSON.stringify({ action: 'create', params: {} }) } }).getContent();
    Logger.log('토큰 없이 create: ' + noToken);

    var login = handle_({ action: 'login', params: { id: id, password: pw } });
    Logger.log('로그인 OK, 토큰 길이 ' + login.token.length + ', 이름 ' + login.user.name);
    Logger.log('whoami: ' + JSON.stringify(handle_({ action: 'whoami', token: login.token }).user));
    Logger.log('목록의 내것 표시(가상 데이터는 false): ' + handle_({ action: 'list', token: login.token }).expenses[0]['내것']);

    try { handle_({ action: 'login', params: { id: id, password: 'wrong-password' } }); }
    catch (e) { Logger.log('틀린 비밀번호 거절 OK: ' + e.message); }

    handle_({ action: 'logout', token: login.token });
    Logger.log('로그아웃 후 whoami: ' + JSON.stringify(handle_({ action: 'whoami', token: login.token }).user));

    for (var i = 0; i < AUTH.MAX_FAILS; i++) {
      try { handle_({ action: 'login', params: { id: id, password: 'x' + i } }); } catch (e) { /* 실패 누적 */ }
    }
    try { handle_({ action: 'login', params: { id: id, password: pw } }); Logger.log('실패: 잠금이 안 걸렸습니다'); }
    catch (e) { Logger.log('잠금 OK (맞는 비밀번호도 거절): ' + e.message); }
  } finally {
    PropertiesService.getScriptProperties().deleteProperty('user:' + id);
    CacheService.getScriptCache().remove('fail:' + id);
    Logger.log('임시 사용자 정리 완료');
  }
}

// ===== 가상 데이터 (실제 부서·인물·금액 아님) =====

function sampleBudgets_() {
  return [
    ['기획팀', '회의비', 2000000],
    ['기획팀', '출장비', 3000000],
    ['기획팀', '교육비', 2500000],
    ['기획팀', '소모품비', 1000000],
    ['개발팀', '회의비', 1500000],
    ['개발팀', '출장비', 2000000],
    ['개발팀', '교육비', 5000000],
    ['개발팀', '소모품비', 3000000],
    ['영업팀', '회의비', 3000000],
    ['영업팀', '출장비', 6000000],   // 지출 합 5,600,000 → 약 93% (주의 표시 시험용)
    ['영업팀', '교육비', 1500000],
    ['영업팀', '소모품비', 350000]   // 지출 합 370,000 → 약 106% (초과 표시 시험용)
  ];
}

function sampleExpenses_() {
  // [일자, 부서, 항목, 금액, 내용, 작성자]
  var base = [
    ['2026-01-08', '기획팀', '회의비', 120000, '신년 기획회의 다과', '김가상'],
    ['2026-01-15', '영업팀', '출장비', 850000, '부산 고객사 방문', '이가상'],
    ['2026-01-22', '개발팀', '교육비', 600000, '클라우드 교육 수강', '박가상'],
    ['2026-02-03', '개발팀', '소모품비', 230000, '키보드·마우스 구매', '박가상'],
    ['2026-02-11', '영업팀', '회의비', 340000, '거래처 미팅 식대', '이가상'],
    ['2026-02-19', '기획팀', '출장비', 410000, '대전 세미나 참석', '김가상'],
    ['2026-03-05', '영업팀', '출장비', 1200000, '제주 박람회 참가', '이가상'],
    ['2026-03-12', '기획팀', '교육비', 450000, '데이터 분석 강의', '김가상'],
    ['2026-03-20', '개발팀', '회의비', 95000, '스프린트 회고 다과', '최가상'],
    ['2026-04-02', '영업팀', '소모품비', 150000, '홍보물 출력', '정가상'],
    ['2026-04-09', '개발팀', '출장비', 380000, '판교 컨퍼런스 참석', '최가상'],
    ['2026-04-17', '기획팀', '소모품비', 87000, '사무용품 구매', '김가상'],
    ['2026-05-06', '영업팀', '출장비', 980000, '광주 고객사 순회', '정가상'],
    ['2026-05-14', '개발팀', '교육비', 1100000, '보안 자격증 과정', '박가상'],
    ['2026-05-27', '기획팀', '회의비', 210000, '상반기 전략회의', '김가상'],
    ['2026-06-04', '영업팀', '교육비', 300000, '협상 스킬 교육', '이가상'],
    ['2026-06-18', '개발팀', '소모품비', 640000, '모니터 구매', '최가상'],
    ['2026-07-01', '영업팀', '출장비', 1150000, '해외 전시회 사전 답사', '이가상'],
    ['2026-07-15', '기획팀', '출장비', 520000, '강릉 워크숍 답사', '김가상'],
    ['2026-07-29', '개발팀', '회의비', 130000, '기술 공유회 다과', '박가상'],
    ['2026-08-12', '영업팀', '회의비', 410000, '분기 실적 회의 식대', '정가상'],
    ['2026-08-26', '기획팀', '교육비', 380000, '기획서 작성 교육', '김가상'],
    ['2026-09-09', '영업팀', '출장비', 760000, '울산 고객사 방문', '정가상'],
    ['2026-09-23', '개발팀', '출장비', 290000, '세종 기관 미팅', '최가상'],
    ['2026-10-07', '기획팀', '소모품비', 64000, '회의실 비품', '김가상'],
    ['2026-10-21', '영업팀', '소모품비', 220000, '명함 인쇄', '이가상'],
    ['2026-11-04', '개발팀', '교육비', 700000, 'AI 실무 과정', '박가상'],
    ['2026-11-18', '영업팀', '출장비', 660000, '대구 신규 고객 방문', '이가상'],
    ['2026-12-02', '기획팀', '회의비', 180000, '내년 계획 회의', '김가상'],
    ['2026-12-09', '개발팀', '소모품비', 410000, '노트북 거치대 등', '최가상']
  ];

  return base.map(function (r, i) {
    var id = 'E' + ('000' + (i + 1)).slice(-4);
    // [ID, 일자, 부서, 항목, 금액, 내용, 작성자, 상태, 수정일시, 작성자ID]
    // 가상 데이터는 계정과 연결되지 않으므로 작성자ID 는 비워 둔다(화면에서는 아무도 수정·삭제 못 함).
    return [id, r[0], r[1], r[2], r[3], r[4], r[5], '정상', r[0] + ' 09:00:00', ''];
  });
}
