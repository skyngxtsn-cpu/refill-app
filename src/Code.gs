/**
 * リフィル処方箋 来局管理アプリ - GAS JSON API エントリポイント
 * リクエスト: { action: string, payload: object }
 * レスポンス: { result: any } または { error: string }
 * payload.spreadsheetId があればそのシートを開く（なければ getActive）。
 */

var __TARGET_SS_ID__ = null;

function doGet() {
  return ContentService
    .createTextOutput('リフィル来局管理API: POST { action, payload } を受け付けます。')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var payload = data.payload || {};
    __TARGET_SS_ID__ = payload.spreadsheetId || null;
    try {
      var result = handleAction_(data.action, payload);
      return _json_({ result: result });
    } finally {
      __TARGET_SS_ID__ = null;
    }
  } catch (err) {
    return _json_({ error: err.message });
  }
}

function handleAction_(action, payload) {
  switch (action) {
    case 'ping':         return { ok: true, time: _now_() };
    case 'list':         return Refill_list('active');
    case 'listCompleted':return Refill_list('completed');
    case 'add':          return Refill_add(payload);
    case 'update':       return Refill_update(payload);
    case 'dispense':     return Refill_dispense(payload);
    case 'complete':     return Refill_setStatus(payload.id, 'completed');
    case 'reactivate':   return Refill_setStatus(payload.id, 'active');
    case 'remove':       return Refill_remove(payload.id);
    default: throw new Error('未知のaction: ' + action);
  }
}

function _json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function _getSS_() {
  if (__TARGET_SS_ID__) {
    return SpreadsheetApp.openById(__TARGET_SS_ID__);
  }
  return SpreadsheetApp.getActive();
}

function _now_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
}

function _today_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}
