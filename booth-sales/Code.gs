/**
 * 히히웍스 부스 굿즈 판매 기록 — 구글 시트 연결용 Apps Script
 * 구글 시트 > 확장 프로그램 > Apps Script 에 이 내용을 통째로 붙여넣고,
 * 아래 BOOTH_CODE만 바꾼 뒤 '웹 앱'으로 배포하세요.
 */
const BOOTH_CODE = '2027'; // ← 부스 코드 (판매 앱에서 처음 한 번 입력)

const GOODS = ['히히웍스 연력', '히비 스티커', '토보보 운세 부적', '토보보 운세 부적 4종 세트', '히비 조각스티커', '뽑기'];
const METHOD = { cash: '현금', transfer: '계좌이체', card: '카드' };
const METHOD_CODE = { '현금': 'cash', '계좌이체': 'transfer', '카드': 'card' };
const TZ = 'Asia/Seoul';

/** 처음에 한 번 실행하면 시트(요약·판매기록·품목상세·삭제목록)를 만들어요 */
function setup() {
  sheets_();
}

function doGet() {
  return out_({ ok: true, app: 'heehee-booth-sales' });
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  return out_(handle_(p));
}

function handle_(p) {
  if (String(p.code || '') !== String(BOOTH_CODE)) return { ok: false, error: 'code' };
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return { ok: false, error: 'busy' };
  }
  try {
    const sh = sheets_();
    if (p.action === 'add' && p.sale) add_(sh, p.sale);
    if (p.action === 'delete' && p.id) del_(sh, String(p.id));
    if (p.action === 'restore' && p.id) restore_(sh, String(p.id));
    return { ok: true, sales: list_(sh.sales), deleted: listDel_(sh.trash), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl() };
  } finally {
    lock.releaseLock();
  }
}

function sheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('판매기록');
  let d = ss.getSheetByName('품목상세');
  let m = ss.getSheetByName('요약');
  let t = ss.getSheetByName('삭제목록');
  if (!s) {
    s = ss.insertSheet('판매기록');
    s.appendRow(['거래번호', '시각(ms)', '날짜', '시간', '결제수단', '판매 내역', '수량', '금액', '품목(JSON)']);
    s.setFrozenRows(1);
    s.getRange('1:1').setFontWeight('bold');
    s.hideColumns(2);
    s.hideColumns(9);
  }
  if (!d) {
    d = ss.insertSheet('품목상세');
    d.appendRow(['거래번호', '날짜', '시간', '굿즈', '단가', '수량', '금액', '결제수단']);
    d.setFrozenRows(1);
    d.getRange('1:1').setFontWeight('bold');
  }
  if (!m) {
    m = ss.insertSheet('요약', 0);
    summary_(m);
  } else if (!summaryOk_(m)) {
    m.clear(); // 굿즈 목록이 바뀌면 요약표를 새로 그려요
    summary_(m);
  }
  if (!t) {
    t = ss.insertSheet('삭제목록');
    t.appendRow(['거래번호', '시각(ms)', '날짜', '시간', '결제수단', '판매 내역', '수량', '금액', '품목(JSON)', '삭제 시각(ms)', '삭제 일시']);
    t.setFrozenRows(1);
    t.getRange('1:1').setFontWeight('bold');
    t.hideColumns(2);
    t.hideColumns(9, 2);
  }
  return { sales: s, detail: d, trash: t };
}

function summaryOk_(m) {
  const v = m.getRange(2, 1, GOODS.length + 1, 1).getValues().map(function (r) { return String(r[0]); });
  return GOODS.every(function (g, i) { return v[i] === g; }) && v[GOODS.length] === '합계';
}

function summary_(m) {
  const rows = [['굿즈', '판매 수량', '판매 금액']];
  GOODS.forEach(function (g, i) {
    const r = i + 2;
    rows.push([g, "=SUMIF('품목상세'!D:D,A" + r + ",'품목상세'!F:F)", "=SUMIF('품목상세'!D:D,A" + r + ",'품목상세'!G:G)"]);
  });
  const t = GOODS.length + 2;
  rows.push(['합계', '=SUM(B2:B' + (t - 1) + ')', '=SUM(C2:C' + (t - 1) + ')']);
  rows.push(['', '', '']);
  const p = t + 2;
  rows.push(['결제수단', '건수', '금액']);
  ['현금', '계좌이체', '카드'].forEach(function (l, i) {
    const r = p + 1 + i;
    rows.push([l, "=COUNTIF('판매기록'!E:E,A" + r + ')', "=SUMIF('판매기록'!E:E,A" + r + ",'판매기록'!H:H)"]);
  });
  rows.push(['총 수입', "=COUNTA('판매기록'!A2:A)", "=SUM('판매기록'!H2:H)"]);
  m.getRange(1, 1, rows.length, 3).setValues(rows);
  [1, t, p, p + 4].forEach(function (r) { m.getRange(r, 1, 1, 3).setFontWeight('bold'); });
  m.getRange('B:C').setNumberFormat('#,##0');
  m.setColumnWidth(1, 200);
}

function add_(sh, s) {
  const id = clean_(s.id).slice(0, 40);
  if (!id || findRow_(sh.sales, id) || findRow_(sh.trash, id)) return; // 같은 기록이 다시 와도 한 번만 저장 (삭제한 기록도 되살리지 않음)
  const ts = Number(s.ts) || Date.now();
  const dt = new Date(ts);
  const day = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
  const time = Utilities.formatDate(dt, TZ, 'HH:mm:ss');
  const items = (Array.isArray(s.items) ? s.items : [])
    .map(function (i) { return { id: clean_(i.id), name: clean_(i.name), price: Number(i.price) || 0, qty: Number(i.qty) || 0 }; })
    .filter(function (i) { return i.qty > 0; });
  if (!items.length) return;
  const total = items.reduce(function (a, i) { return a + i.price * i.qty; }, 0);
  const qty = items.reduce(function (a, i) { return a + i.qty; }, 0);
  const ml = METHOD[s.method] || '기타';
  sh.sales.appendRow([id, ts, day, time, ml, items.map(function (i) { return i.name + ' ×' + i.qty; }).join(', '), qty, total, JSON.stringify(items)]);
  sh.detail.getRange(sh.detail.getLastRow() + 1, 1, items.length, 8)
    .setValues(items.map(function (i) { return [id, day, time, i.name, i.price, i.qty, i.price * i.qty, ml]; }));
}

/** 삭제: 완전히 지우지 않고 '삭제목록' 시트로 옮겨요 */
function del_(sh, id) {
  const r = findRow_(sh.sales, id);
  if (!r) return;
  const v = sh.sales.getRange(r, 1, 1, 9).getValues()[0];
  const now = Date.now();
  sh.trash.appendRow(v.concat([now, Utilities.formatDate(new Date(now), TZ, 'yyyy-MM-dd HH:mm:ss')]));
  sh.sales.deleteRow(r);
  delDetail_(sh, id);
}

/** 복구: '삭제목록'에서 꺼내 판매기록·품목상세로 되돌려요 */
function restore_(sh, id) {
  const r = findRow_(sh.trash, id);
  if (!r) return;
  const v = sh.trash.getRange(r, 1, 1, 9).getValues()[0];
  sh.trash.deleteRow(r);
  let items = [];
  try { items = JSON.parse(v[8]); } catch (err) {}
  add_(sh, { id: id, ts: Number(v[1]), method: METHOD_CODE[v[4]] || 'etc', items: items });
  sortRows_(sh.sales, 9, [{ column: 2, ascending: true }]);
  sortRows_(sh.detail, 8, [{ column: 2, ascending: true }, { column: 3, ascending: true }]);
}

function sortRows_(sheet, cols, spec) {
  const n = sheet.getLastRow();
  if (n > 2) sheet.getRange(2, 1, n - 1, cols).sort(spec);
}

function delDetail_(sh, id) {
  const n = sh.detail.getLastRow();
  if (n < 2) return;
  const ids = sh.detail.getRange(2, 1, n - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === id) sh.detail.deleteRow(i + 2);
  }
}

function list_(s) {
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 9).getValues()
    .filter(function (v) { return v[0]; })
    .map(function (v) {
      let items = [];
      try { items = JSON.parse(v[8]); } catch (err) {}
      return { id: String(v[0]), ts: Number(v[1]), method: METHOD_CODE[v[4]] || 'etc', total: Number(v[7]) || 0, items: items };
    });
}

function listDel_(t) {
  const n = t.getLastRow();
  if (n < 2) return [];
  return t.getRange(2, 1, n - 1, 10).getValues()
    .filter(function (v) { return v[0]; })
    .map(function (v) {
      let items = [];
      try { items = JSON.parse(v[8]); } catch (err) {}
      return { id: String(v[0]), ts: Number(v[1]), method: METHOD_CODE[v[4]] || 'etc', total: Number(v[7]) || 0, items: items, deletedAt: Number(v[9]) || 0 };
    });
}

function findRow_(sheet, id) {
  const n = sheet.getLastRow();
  if (n < 2) return 0;
  const ids = sheet.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function clean_(v) {
  const t = String(v == null ? '' : v).slice(0, 100);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
