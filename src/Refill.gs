/**
 * リフィル患者データの CRUD / 調剤済み / 完了処理。
 * シート「リフィル患者」: 1行目ヘッダー凍結、データは2行目〜。
 * 列: A id / B name / C phone / D drugMemo / E daysSupply / F totalRefill
 *     G currentCount / H lastDispenseDate / I status / J createdAt / K updatedAt
 */

var SHEET_REFILL = 'リフィル患者';
var HEADERS = ['id', 'name', 'phone', 'drugMemo', 'daysSupply', 'totalRefill',
               'currentCount', 'lastDispenseDate', 'status', 'createdAt', 'updatedAt'];

function Refill_sheet_() {
  var ss = _getSS_();
  var sheet = ss.getSheetByName(SHEET_REFILL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_REFILL);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function Refill_rowToObj_(r) {
  return {
    id: String(r[0] || ''),
    name: String(r[1] || ''),
    phone: String(r[2] || ''),
    drugMemo: String(r[3] || ''),
    daysSupply: Number(r[4]) || 0,
    totalRefill: Number(r[5]) || 0,
    currentCount: Number(r[6]) || 0,
    lastDispenseDate: _dateStr_(r[7]),
    status: String(r[8] || 'active'),
    createdAt: String(r[9] || ''),
    updatedAt: String(r[10] || '')
  };
}

// 日付セルが Date でも文字列でも yyyy-MM-dd に正規化
function _dateStr_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  return String(v || '').trim();
}

function Refill_list(status) {
  var sheet = Refill_sheet_();
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return values
    .map(Refill_rowToObj_)
    .filter(function (o) { return o.id && o.status === status; });
}

function Refill_findRow_(sheet, id) {
  var last = sheet.getLastRow();
  if (last < 2) return -1;
  var ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2; // 1-based, +1 header
  }
  return -1;
}

function Refill_add(payload) {
  var sheet = Refill_sheet_();
  var id = 'r_' + Date.now() + '_' + Math.floor(Math.random() * 1e6);
  var now = _now_();
  var row = [
    id,
    String(payload.name || '').trim(),
    String(payload.phone || '').trim(),
    String(payload.drugMemo || '').trim(),
    Number(payload.daysSupply) || 0,
    Number(payload.totalRefill) || 0,
    Number(payload.currentCount) || 0,
    _dateStr_(payload.lastDispenseDate),
    'active',
    now,
    now
  ];
  sheet.appendRow(row);
  return Refill_rowToObj_(row);
}

function Refill_update(payload) {
  var sheet = Refill_sheet_();
  var rowNum = Refill_findRow_(sheet, payload.id);
  if (rowNum < 0) throw new Error('該当患者が見つかりません: ' + payload.id);
  var cur = Refill_rowToObj_(sheet.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0]);
  var merged = {
    name: payload.name != null ? payload.name : cur.name,
    phone: payload.phone != null ? payload.phone : cur.phone,
    drugMemo: payload.drugMemo != null ? payload.drugMemo : cur.drugMemo,
    daysSupply: payload.daysSupply != null ? Number(payload.daysSupply) : cur.daysSupply,
    totalRefill: payload.totalRefill != null ? Number(payload.totalRefill) : cur.totalRefill,
    currentCount: payload.currentCount != null ? Number(payload.currentCount) : cur.currentCount,
    lastDispenseDate: payload.lastDispenseDate != null ? _dateStr_(payload.lastDispenseDate) : cur.lastDispenseDate
  };
  var row = [
    cur.id, merged.name, merged.phone, merged.drugMemo, merged.daysSupply,
    merged.totalRefill, merged.currentCount, merged.lastDispenseDate,
    cur.status, cur.createdAt, _now_()
  ];
  sheet.getRange(rowNum, 1, 1, HEADERS.length).setValues([row]);
  return Refill_rowToObj_(row);
}

function Refill_dispense(payload) {
  var sheet = Refill_sheet_();
  var rowNum = Refill_findRow_(sheet, payload.id);
  if (rowNum < 0) throw new Error('該当患者が見つかりません: ' + payload.id);
  var cur = Refill_rowToObj_(sheet.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0]);
  var next = cur.currentCount + 1;
  if (next > cur.totalRefill) next = cur.totalRefill; // 上限は総回数まで
  var row = [
    cur.id, cur.name, cur.phone, cur.drugMemo, cur.daysSupply,
    cur.totalRefill, next, _today_(),
    cur.status, cur.createdAt, _now_()
  ];
  sheet.getRange(rowNum, 1, 1, HEADERS.length).setValues([row]);
  return Refill_rowToObj_(row);
}

function Refill_setStatus(id, status) {
  var sheet = Refill_sheet_();
  var rowNum = Refill_findRow_(sheet, id);
  if (rowNum < 0) throw new Error('該当患者が見つかりません: ' + id);
  sheet.getRange(rowNum, 9).setValue(status);      // I列: status
  sheet.getRange(rowNum, 11).setValue(_now_());    // K列: updatedAt
  return Refill_rowToObj_(sheet.getRange(rowNum, 1, 1, HEADERS.length).getValues()[0]);
}

function Refill_remove(id) {
  var sheet = Refill_sheet_();
  var rowNum = Refill_findRow_(sheet, id);
  if (rowNum < 0) throw new Error('該当患者が見つかりません: ' + id);
  sheet.deleteRow(rowNum);
  return { removed: id };
}
