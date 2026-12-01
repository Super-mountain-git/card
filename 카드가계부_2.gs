/**
 * 카드 결제 문자 → 구글 시트 가계부
 * 지원: 삼성카드, 전북은행카드 (아이폰 단축어 자동화로 문자 전달)
 *
 * 시트 구성 (setup() 실행 시 자동 생성)
 *  - 내역        : 결제 한 건당 한 줄
 *  - 카테고리규칙 : 가맹점 키워드 → 카테고리 (직접 추가/수정)
 *  - 월별요약     : 월×카테고리, 월×카드 합계
 *  - 파싱실패     : 형식을 못 읽은 문자 원문 (형식 맞출 때 참고)
 */

const CONFIG = {
  TOKEN: 'CHANGE_ME_길고_랜덤한_문자열',   // ← 반드시 바꾸기. 단축어에도 같은 값 입력
  DASH_KEY: 'CHANGE_ME_대시보드_열쇠',      // ← 대시보드 주소 끝에 ?key=이값 으로 붙여서 열기 (TOKEN과 다르게)
  TZ: 'Asia/Seoul',
  SHEET_LOG: '내역',
  SHEET_RULES: '카테고리규칙',
  SHEET_SUMMARY: '월별요약',
  SHEET_ERR: '파싱실패',
  DEFAULT_CATEGORY: '기타',
};

const LOG_HEADERS = ['결제일시', '월', '카드', '구분', '가맹점', '금액', '할부', '카테고리', '누적', '기록시각', '원문'];

const DEFAULT_RULES = [
  ['커피', '카페'], ['카페', '카페'], ['스타벅스', '카페'], ['투썸', '카페'], ['메가', '카페'],
  ['컴포즈', '카페'], ['이디야', '카페'], ['빽다방', '카페'], ['폴바셋', '카페'],
  ['GS25', '편의점'], ['CU', '편의점'], ['씨유', '편의점'], ['세븐일레븐', '편의점'], ['이마트24', '편의점'],
  ['배달의민족', '배달'], ['우아한형제들', '배달'], ['쿠팡이츠', '배달'], ['요기요', '배달'],
  ['쿠팡', '쇼핑'], ['네이버페이', '쇼핑'], ['무신사', '쇼핑'], ['올리브영', '쇼핑'], ['다이소', '쇼핑'],
  ['이마트', '마트'], ['홈플러스', '마트'], ['롯데마트', '마트'], ['코스트코', '마트'], ['트레이더스', '마트'],
  ['택시', '교통'], ['카카오T', '교통'], ['티머니', '교통'], ['코레일', '교통'], ['SRT', '교통'], ['고속버스', '교통'],
  ['주유', '주유/차량'], ['오일', '주유/차량'], ['SK에너지', '주유/차량'], ['GS칼텍스', '주유/차량'], ['S-OIL', '주유/차량'], ['현대오일', '주유/차량'],
  ['넷플릭스', '구독'], ['유튜브', '구독'], ['애플', '구독'], ['APPLE', '구독'], ['스포티파이', '구독'],
  ['병원', '의료'], ['의원', '의료'], ['약국', '의료'],
];

/* ───────────── 최초 1회 실행 ───────────── */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  const log = getOrCreate_(ss, CONFIG.SHEET_LOG);
  if (log.getLastRow() === 0) {
    log.appendRow(LOG_HEADERS);
    log.setFrozenRows(1);
    log.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    log.getRange('J:J').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    log.getRange('F:F').setNumberFormat('#,##0');
    log.getRange('I:I').setNumberFormat('#,##0');
    log.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold');
  }

  const rules = getOrCreate_(ss, CONFIG.SHEET_RULES);
  if (rules.getLastRow() === 0) {
    rules.appendRow(['키워드(가맹점명에 포함)', '카테고리', '표시 이름(선택)']);
    rules.getRange(2, 1, DEFAULT_RULES.length, 2).setValues(DEFAULT_RULES);
    rules.setFrozenRows(1);
    rules.getRange('A1:C1').setFontWeight('bold');
  }

  const err = getOrCreate_(ss, CONFIG.SHEET_ERR);
  if (err.getLastRow() === 0) err.appendRow(['받은시각', '원문']);

  const sum = getOrCreate_(ss, CONFIG.SHEET_SUMMARY);
  sum.clear();
  const L = CONFIG.SHEET_LOG;
  sum.getRange('A1').setValue('■ 월별 × 카테고리').setFontWeight('bold');
  sum.getRange('A2').setFormula(`=IFERROR(QUERY(${L}!A1:K, "select B, sum(F) where B <> '' group by B pivot H", 1), "데이터 없음")`);
  sum.getRange('A30').setValue('■ 월별 × 카드').setFontWeight('bold');
  sum.getRange('A31').setFormula(`=IFERROR(QUERY(${L}!A1:K, "select B, sum(F) where B <> '' group by B pivot C", 1), "데이터 없음")`);
  sum.getRange('A45').setValue('■ 월별 합계').setFontWeight('bold');
  sum.getRange('A46').setFormula(`=IFERROR(QUERY(${L}!A1:K, "select B, sum(F), count(F) where B <> '' group by B label sum(F) '합계', count(F) '건수'", 1), "데이터 없음")`);
  sum.getRange('B:Z').setNumberFormat('#,##0');
}

/* ───────────── 웹앱 엔드포인트 (단축어가 호출) ───────────── */

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.token !== CONFIG.TOKEN) return out_({ ok: false, error: 'unauthorized' });
    const text = String(body.text || '').trim();
    if (!text) return out_({ ok: false, error: 'empty' });
    return out_(record_(text));
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

/**
 * 브라우저로 열 때
 *  - 주소 끝에 ?key=DASH_KEY 를 붙이면 대시보드 화면
 *  - 그냥 열면 살아있는지 확인용 응답만
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const key = p.key;
  // GitHub 페이지가 데이터만 가져갈 때: ...exec?api=1&key=DASH_KEY
  if (p.api) {
    if (key !== CONFIG.DASH_KEY) return out_({ ok: false, error: 'unauthorized' });
    const d = getDashboardData(key);
    d.ok = true;
    return out_(d);
  }
  if (key && key === CONFIG.DASH_KEY) {
    return HtmlService.createHtmlOutputFromFile('Dashboard')
      .setTitle('카드 가계부')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return out_({ ok: true, msg: 'alive' });
}

/** 대시보드가 1분마다 호출: 내역 시트 전체를 가볍게 넘겨줌 */
function getDashboardData(key) {
  if (key !== CONFIG.DASH_KEY) throw new Error('접근 권한이 없어요 (key 확인)');
  const sh = ss_().getSheetByName(CONFIG.SHEET_LOG);
  const n = sh.getLastRow() - 1;
  if (n < 1) return { rows: [] };
  const values = sh.getRange(2, 1, n, 8).getValues(); // A결제일시 ~ H카테고리
  const rows = values
    .filter(r => r[0] instanceof Date)
    .map(r => [r[0].getTime(), r[2], r[3], r[4], Number(r[5]) || 0, r[6], r[7] || CONFIG.DEFAULT_CATEGORY]);
  return { rows: rows };
}

/* ───────────── 기록 ───────────── */

function record_(text) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ss_();
    const cache = CacheService.getScriptCache();
    const key = 'msg_' + hash_(text);
    if (cache.get(key)) return { ok: true, duplicate: true };   // 단축어 중복 실행 방지
    cache.put(key, '1', 21600);

    const now = new Date();
    const p = parse_(text, now);
    if (!p) {
      ss.getSheetByName(CONFIG.SHEET_ERR).appendRow([now, text]);
      return { ok: false, error: 'parse_failed' };
    }
    const cl = classify_(p.merchant, loadRules_(ss));
    p.category = cl.cat;
    if (cl.name) p.merchant = cl.name;

    ss.getSheetByName(CONFIG.SHEET_LOG).appendRow([
      p.date,
      Utilities.formatDate(p.date, CONFIG.TZ, 'yyyy년 MM월'),
      p.card,
      p.type,
      p.merchant,
      p.amount,
      p.installment,
      p.category,
      p.cumulative,
      now,
      text,
    ]);
    return { ok: true, card: p.card, amount: p.amount, merchant: p.merchant, category: p.category };
  } finally {
    lock.releaseLock();
  }
}

/* ───────────── 파싱 ───────────── */

/**
 * 삼성카드 예:
 *   [Web발신]
 *   삼성9296승인 형*
 *   5,000원 일시불
 *   12/01 18:38 우지커피다산
 *   누적554,815원
 * 전북은행카드는 실제 문자 형식 확인 전까지 범용 규칙으로 처리.
 */
function parse_(text, now) {
  const t = text.replace(/\[Web발신\]/g, '').replace(/\r/g, '').trim();
  const lines = t.split('\n').map(s => s.trim()).filter(Boolean);

  const card = detectCard_(t);
  if (!card) return null;

  const isCancel = /취소/.test(t);

  // 금액 + 할부: '누적/잔액/한도'가 들어간 줄은 제외하고 첫 번째 "N원"
  let amount = null, installment = '', amountLine = -1;
  for (let i = 0; i < lines.length; i++) {
    if (/누적|잔액|한도|포인트/.test(lines[i])) continue;
    const m = lines[i].match(/([\d,]+)\s*원/);
    if (m) {
      amount = toNum_(m[1]);
      amountLine = i;
      const im = lines[i].match(/(일시불|\d+\s*개월)/);
      if (im) installment = im[1].replace(/\s/g, '');
      break;
    }
  }
  if (amount === null) return null;

  // 일시 + 가맹점: "MM/DD HH:MM 가맹점"
  let date = null, merchant = '', dateLine = -1;
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(/(\d{1,2})\/(\d{1,2})\s+(\d{1,2}):(\d{2})\s*(.*)$/);
    if (m) {
      date = makeDate_(+m[1], +m[2], +m[3], +m[4], now);
      merchant = m[5].trim();
      dateLine = i;
      break;
    }
  }

  // 가맹점이 날짜 줄에 없으면: 카드/금액/날짜/누적/이름 줄이 아닌 줄을 가맹점으로
  if (!merchant) {
    const cand = lines.filter((line, i) =>
      i !== amountLine && i !== dateLine &&
      !/삼성|전북|JB|승인|취소|누적|잔액|한도|[\d,]+\s*원/.test(line) &&
      !/^\S\*\S?$/.test(line)
    );
    merchant = cand.length ? cand[cand.length - 1] : '(알수없음)';
  }

  const cumM = t.match(/누적\s*([\d,]+)\s*원/);

  return {
    card: card,
    type: isCancel ? '취소' : '승인',
    amount: isCancel ? -amount : amount,
    installment: installment,
    merchant: merchant,
    date: date || now,
    cumulative: cumM ? toNum_(cumM[1]) : '',
  };
}

function detectCard_(t) {
  if (/삼성/.test(t)) {
    const m = t.match(/삼성(?:카드)?\s*\(?(\d{4})/);
    return m ? `삼성(${m[1]})` : '삼성';
  }
  if (/전북|JB/i.test(t)) {
    const m = t.match(/(?:전북|JB)[^\n\d]*\(?(\d{4})/i);
    return m ? `전북(${m[1]})` : '전북';
  }
  return null;
}

// 문자엔 연도가 없으므로: 받은 달보다 6개월 넘게 뒤면 작년 결제로 간주 (1월에 받은 12월 문자 등)
function makeDate_(mon, day, hh, mm, now) {
  let year = now.getFullYear();
  if (mon - (now.getMonth() + 1) > 6) year -= 1;
  return new Date(year, mon - 1, day, hh, mm);
}

/* ───────────── 카테고리 ───────────── */

/**
 * 가맹점명 → { cat: 카테고리, name: 표시 이름 }
 * '카테고리규칙' 시트: A 키워드 | B 카테고리 | C 표시 이름(선택)
 * C를 채우면 가맹점명이 그 이름으로 바뀌어 기록돼요 (원래 이름은 '원문' 열에 남음)
 */
function classify_(merchant, rules) {
  const target = String(merchant).toUpperCase();
  for (const [kw, cat, alias] of rules) {
    if (kw && target.indexOf(String(kw).toUpperCase()) !== -1) {
      return { cat: cat, name: alias ? String(alias) : '' };
    }
  }
  return { cat: CONFIG.DEFAULT_CATEGORY, name: '' };
}

function categorize_(merchant, ss) {
  return classify_(merchant, loadRules_(ss)).cat;
}

function loadRules_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEET_RULES);
  if (!sh || sh.getLastRow() < 2) return [];
  const cols = Math.max(2, Math.min(3, sh.getLastColumn()));
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues()
    .filter(r => r[0] && r[1])
    .map(r => [r[0], r[1], r[2] || '']);
}

/** 규칙을 고친 뒤 실행하면 기존 내역의 카테고리(와 표시 이름)를 전부 다시 매김 */
function recategorizeAll() {
  const ss = ss_();
  const sh = ss.getSheetByName(CONFIG.SHEET_LOG);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rules = loadRules_(ss);
  const merchants = sh.getRange(2, 5, n, 1).getValues();
  const names = [], cats = [];
  merchants.forEach(r => {
    const c = classify_(r[0], rules);
    names.push([c.name || r[0]]);
    cats.push([c.cat]);
  });
  sh.getRange(2, 5, n, 1).setValues(names);
  sh.getRange(2, 8, n, 1).setValues(cats);
  Logger.log(`${n}건 다시 분류 완료`);
}

/** '파싱실패' 시트의 문자를 (파서 수정 후) 다시 처리 */
function reprocessFailed() {
  const ss = ss_();
  const err = ss.getSheetByName(CONFIG.SHEET_ERR);
  const n = err.getLastRow() - 1;
  if (n < 1) return;
  const rows = err.getRange(2, 1, n, 2).getValues();
  const remain = [];
  CacheService.getScriptCache().removeAll(rows.map(r => 'msg_' + hash_(String(r[1]))));
  rows.forEach(r => {
    const res = record_(String(r[1]));
    if (!res.ok) remain.push(r);
  });
  // record_가 실패분을 다시 append 하므로 기존 목록만 정리
  err.deleteRows(2, n);
  Logger.log(`재처리 완료, 여전히 실패: ${remain.length}건`);
}

/* ───────────── 테스트 ───────────── */

function testParse() {
  const sample = '[Web발신]\n삼성9296승인 형*\n5,000원 일시불\n12/01 18:38 우지커피다산\n누적554,815원';
  Logger.log(JSON.stringify(parse_(sample, new Date()), null, 2));
}

function testRecord() {
  const sample = '[Web발신]\n삼성9296승인 형*\n5,000원 일시불\n12/01 18:38 우지커피다산\n누적554,815원';
  Logger.log(JSON.stringify(record_(sample)));
}

/* ───────────── 유틸 ───────────── */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreate_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function toNum_(s) {
  return Number(String(s).replace(/,/g, ''));
}

function hash_(s) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes);
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
