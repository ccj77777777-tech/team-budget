/**
 * 팀 예산관리 — Apps Script 웹앱
 *
 * 이 스크립트는 예산관리 스프레드시트에 묶인(확장 프로그램 → Apps Script) 스크립트다.
 * 시트: 예산 / 지출 / 변경이력
 *
 * 보안 한계: 웹앱 주소를 아는 사람은 누구나 읽고 쓸 수 있다. 가상 데이터만 넣는다.
 */

// ===== 설정 =====

var SHEET = {
  BUDGET: '예산',
  EXPENSE: '지출',
  LOG: '변경이력'
};

var HEADERS = {
  BUDGET: ['부서', '항목', '연간예산'],
  EXPENSE: ['ID', '일자', '부서', '항목', '금액', '내용', '작성자', '상태', '수정일시'],
  LOG: ['일시', '작업', '대상ID', '이전값', '새값']
};

var TZ = 'Asia/Seoul';

/** 코드 버전. 배포 후 웹앱 주소를 브라우저로 열어 이 값이 보이면 새 버전이 반영된 것이다. */
var APP_VERSION = '1.0.0 (2026-12-14, 8단계 최종)';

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
    textCols: [1, 2, 3, 4, 6, 7, 8, 9],
    moneyCols: [5]
  });
  writeSheet_(ss, SHEET.LOG, HEADERS.LOG, [], {
    textCols: [1, 2, 3, 4, 5],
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

/** 처리할 수 있는 action 목록. */
var ACTIONS = {
  meta: apiMeta_,
  list: apiList_,
  summary: apiSummary_,
  create: apiCreate_,
  update: apiUpdate_,
  delete: apiDelete_,
  history: apiHistory_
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
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

/** action 이름으로 처리 함수를 찾아 실행한다. 시험 함수도 이것을 쓴다. */
function handle_(body) {
  if (!body || typeof body !== 'object') throw new Error('요청 형식이 올바르지 않습니다.');
  var fn = ACTIONS.hasOwnProperty(body.action) ? ACTIONS[body.action] : null;
  if (!fn) throw new Error('알 수 없는 action 입니다: ' + body.action);
  return fn(body.params || {});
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
function apiList_(p) {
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
  return { expenses: rows };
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
function apiCreate_(p) {
  return withLock_(function () {
    var budgets = readRows_(SHEET.BUDGET);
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
      '수정일시': now_()
    };
    sh.getRange(sh.getLastRow() + 1, 1, 1, HEADERS.EXPENSE.length)
      .setValues([HEADERS.EXPENSE.map(function (h) { return expense[h]; })]);

    appendLog_('등록', expense['ID'], null, expense);
    SpreadsheetApp.flush();

    var usage = budgetUsage_(budgets, rows.concat([expense]), v['부서'], v['항목'], v['일자'].slice(0, 4));
    var result = { expense: expense, usage: usage };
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
function apiUpdate_(p) {
  return withLock_(function () {
    p = p || {};
    var rows = readRows_(SHEET.EXPENSE);
    var before = findExpense_(rows, p['ID']);
    assertEditable_(before, p['수정일시']);

    var budgets = readRows_(SHEET.BUDGET);
    var v = validateExpense_(p, budgets);

    var fields = ['일자', '부서', '항목', '금액', '내용', '작성자'];
    var changed = fields.some(function (f) { return v[f] !== before[f]; });
    if (!changed) {
      return { expense: before, usage: budgetUsage_(budgets, rows, before['부서'], before['항목'], before['일자'].slice(0, 4)), unchanged: true };
    }

    var after = copyExpense_(before);
    fields.forEach(function (f) { after[f] = v[f]; });
    after['수정일시'] = now_();

    writeExpense_(before['_row'], after);
    appendLog_('수정', after['ID'], copyExpense_(before), after);
    SpreadsheetApp.flush();

    var others = rows.filter(function (r) { return r['ID'] !== after['ID']; }).concat([after]);
    var usage = budgetUsage_(budgets, others, after['부서'], after['항목'], after['일자'].slice(0, 4));
    var result = { expense: after, usage: usage };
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
function apiDelete_(p) {
  return withLock_(function () {
    p = p || {};
    var rows = readRows_(SHEET.EXPENSE);
    var before = findExpense_(rows, p['ID']);
    assertEditable_(before, p['수정일시']);

    var after = copyExpense_(before);
    after['상태'] = '삭제';
    after['수정일시'] = now_();

    writeExpense_(before['_row'], after);
    appendLog_('삭제', after['ID'], copyExpense_(before), after);
    SpreadsheetApp.flush();
    return { expense: after };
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
  logs = logs.slice(-limit).reverse().map(function (r) {
    return {
      일시: r['일시'],
      작업: r['작업'],
      대상ID: r['대상ID'],
      이전값: parseJsonOr_(r['이전값']),
      새값: parseJsonOr_(r['새값'])
    };
  });
  return { logs: logs, total: total };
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
    .setValues([HEADERS.EXPENSE.map(function (h) { return obj[h]; })]);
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
function appendLog_(action, id, before, after) {
  var sh = getSheet_(SHEET.LOG);
  sh.getRange(sh.getLastRow() + 1, 1, 1, HEADERS.LOG.length).setValues([[
    (after && after['수정일시']) || now_(),
    action,
    id,
    before ? JSON.stringify(before) : '',
    after ? JSON.stringify(after) : ''
  ]]);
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
 * 실제로 1건 등록한다(지출·변경이력 시트에 1행씩 추가됨).
 * 영업팀 소모품비는 이미 초과라 warning 이 나와야 정상.
 */
function testCreateOne() {
  var r = handle_({ action: 'create', params: {
    일자: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    부서: '영업팀', 항목: '소모품비', 금액: 12000, 내용: '시험 등록(지워도 됨)', 작성자: '시험가상'
  } });
  Logger.log('등록: ' + JSON.stringify(r.expense));
  Logger.log('경고: ' + (r.warning || '(없음)'));
}

// ===== 5단계: 시험 함수 =====

/**
 * 가장 최근 정상 지출 1건의 내용 끝에 '(수정 시험)'을 붙인다(지출 1행 바뀌고 변경이력 1행 추가).
 * 이어서 옛 수정일시로 다시 수정해 충돌로 거절되는지 본다.
 */
function testUpdateOne() {
  var list = handle_({ action: 'list' }).expenses;
  if (!list.length) throw new Error('정상 지출이 없습니다.');
  var e = list[0];
  var p = copyExpense_(e);
  p['내용'] = (e['내용'] + ' (수정 시험)').slice(0, 200);

  var r = handle_({ action: 'update', params: p });
  Logger.log('수정됨: ' + JSON.stringify(r.expense));

  try {
    handle_({ action: 'update', params: p }); // p['수정일시'] 는 옛 값
    Logger.log('실패: 옛 수정일시로 수정이 통과했습니다');
  } catch (err) {
    Logger.log('충돌 거절 OK: ' + err.message);
  }
}

// ===== 6단계: 시험 함수 =====

/**
 * 시험용 지출을 1건 등록한 뒤 삭제한다(지출 1행 추가 후 상태 '삭제', 변경이력 2행 추가).
 * 기존 가상 데이터는 건드리지 않는다. 이어서 같은 건 재삭제·수정이 거절되는지 본다.
 */
function testDeleteOne() {
  var created = handle_({ action: 'create', params: {
    일자: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'),
    부서: '기획팀', 항목: '소모품비', 금액: 1000, 내용: '삭제 시험(지워도 됨)', 작성자: '시험가상'
  } }).expense;
  Logger.log('등록: ' + created['ID']);

  var deleted = handle_({ action: 'delete', params: { ID: created['ID'], 수정일시: created['수정일시'] } }).expense;
  Logger.log('삭제: ' + JSON.stringify(deleted));

  var stillThere = handle_({ action: 'list', params: { includeDeleted: true } }).expenses
    .some(function (e) { return e['ID'] === created['ID'] && e['상태'] === '삭제'; });
  Logger.log('행이 남아 있고 상태가 삭제인가: ' + stillThere);

  var normalList = handle_({ action: 'list' }).expenses
    .some(function (e) { return e['ID'] === created['ID']; });
  Logger.log('기본 목록에서 빠졌는가: ' + !normalList);

  try {
    handle_({ action: 'delete', params: { ID: deleted['ID'], 수정일시: deleted['수정일시'] } });
    Logger.log('실패: 재삭제가 통과했습니다');
  } catch (err) {
    Logger.log('재삭제 거절 OK: ' + err.message);
  }
  try {
    var p = copyExpense_(deleted);
    p['금액'] = 2000;
    handle_({ action: 'update', params: p });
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
    // [ID, 일자, 부서, 항목, 금액, 내용, 작성자, 상태, 수정일시]
    return [id, r[0], r[1], r[2], r[3], r[4], r[5], '정상', r[0] + ' 09:00:00'];
  });
}
