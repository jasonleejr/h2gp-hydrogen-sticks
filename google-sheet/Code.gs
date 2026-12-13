/**
 * H2GP 氫棒效率系統:Google 試算表同步
 *
 * 用法:
 * 1. 開一份新的 Google 試算表,選單「擴充功能 → Apps Script」。
 * 2. 把編輯器裡原本的內容全部刪掉,貼上這整份程式碼,按儲存。
 * 3. 右上角「部署 → 新增部署作業」,類型選「網頁應用程式」,
 *    「執行身分」選「我」,「誰可以存取」選「所有人」,按「部署」並完成授權。
 * 4. 複製「網頁應用程式」的網址(結尾是 /exec),貼到系統的「設定 → 跨裝置同步」。
 *
 * 試算表裡會出現五個分頁:
 * - h2gp-data:系統實際讀寫的資料,請不要手動修改。
 * - A 隊秤重紀錄、A 隊行駛紀錄、B 隊秤重紀錄、B 隊行駛紀錄:每次儲存後自動重寫的清單,
 *   兩隊各自一組,方便直接查看,修改它們不會影響系統。
 *
 * 更新這份程式碼後,要到「部署 → 管理部署作業 → 編輯」把版本改成「新版本」再部署,網址不變。
 */
var DATA_SHEET = 'h2gp-data';
var TEAMS = ['A', 'B'];
var WEIGH_SHEET = '秤重紀錄'; // 分頁名稱前面會加上「A 隊」或「B 隊」
var RUN_SHEET = '行駛紀錄';
var KEY_RE = /^(sticks\/[AB]-\d\d|runs\/[A-Za-z0-9_-]{1,40}|meta\/settings)$/;
var MAX_JSON = 45000; // 一個儲存格最多 50000 個字元

function doGet(e) {
  try {
    var v = version_();
    var since = e && e.parameter ? e.parameter.since : '';
    if (since !== undefined && since !== '' && Number(since) === v) {
      return out_({ ok: true, v: v, same: true });
    }
    return out_({ ok: true, v: v, docs: readAll_(dataSheet_()) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return out_({ ok: false, error: 'busy' });
  }
  try {
    var body = JSON.parse(e.postData.contents);
    var sh = dataSheet_();
    var docs = body.replace ? {} : readAll_(sh);
    var ops = body.ops || [];
    for (var i = 0; i < ops.length; i++) {
      var key = String(ops[i].key);
      if (!KEY_RE.test(key)) continue;
      var json = ops[i].json;
      if (json === null || json === undefined) {
        delete docs[key];
      } else {
        json = String(json);
        if (json.length > MAX_JSON) return out_({ ok: false, error: 'too_large' });
        JSON.parse(json); // 不是合法的 JSON 就整筆拒絕
        docs[key] = json;
      }
    }
    writeAll_(sh, docs);
    var v = version_() + 1;
    PropertiesService.getScriptProperties().setProperty('v', String(v));
    try {
      rebuildViews_(docs);
    } catch (viewErr) {
      // 對照表寫不進去不影響資料本身
    }
    return out_({ ok: true, v: v });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function version_() {
  return Number(PropertiesService.getScriptProperties().getProperty('v') || 0);
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function dataSheet_() {
  return sheet_(DATA_SHEET);
}

function readAll_(sh) {
  var docs = {};
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    var key = String(rows[i][0] || '');
    if (KEY_RE.test(key)) docs[key] = String(rows[i][1]);
  }
  return docs;
}

function writeTable_(sh, rows) {
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

function writeAll_(sh, docs) {
  var keys = Object.keys(docs).sort();
  var rows = [['key', 'json']];
  for (var i = 0; i < keys.length; i++) rows.push([keys[i], docs[keys[i]]]);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
}

function parse_(json) {
  try {
    var o = JSON.parse(json);
    return o && typeof o === 'object' ? o : {};
  } catch (err) {
    return {};
  }
}

function rebuildViews_(docs) {
  var set = parse_(docs['meta/settings'] || '{}');
  var names = { A: set.teamA || 'A 隊', B: set.teamB || 'B 隊' };
  var weigh = {};
  var runs = {};
  for (var t = 0; t < TEAMS.length; t++) {
    weigh[TEAMS[t]] = [['隊伍', '氫棒', '時間', '種類', '重量 (g)', '原始重量 (g)', '含氫量 (g)']];
    runs[TEAMS[t]] = [['隊伍', '日期', '類型', '圈數', '行駛時間 (分)', '氫棒 1', '氫棒 2', '備註']];
  }
  var keys = Object.keys(docs).sort();
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i];
    var d = parse_(docs[key]);
    if (key.indexOf('sticks/') === 0) {
      var id = key.slice(7);
      var team = id.charAt(0);
      var tare = typeof d.tare === 'number' ? d.tare : '';
      var log = Array.isArray(d.log) ? d.log : [];
      if (!log.length && tare !== '') weigh[team].push([names[team], id, '', '原始重量', tare, tare, 0]);
      for (var j = 0; j < log.length; j++) {
        var en = log[j] || {};
        var w = Number(en.w);
        var when = en.t ? new Date(en.t) : '';
        weigh[team].push([names[team], id, when, en.k === 'u' ? '使用後' : '充氫後', w, tare,
          tare === '' ? '' : Math.round((w - tare) * 100) / 100]);
      }
    } else if (key.indexOf('runs/') === 0) {
      if (!runs[d.team]) continue;
      var s = Array.isArray(d.sticks) ? d.sticks : [];
      runs[d.team].push([names[d.team], d.date || '', d.type === 'race' ? '比賽' : '練習',
        d.laps === null || d.laps === undefined ? '' : d.laps,
        d.minutes === null || d.minutes === undefined ? '' : d.minutes,
        s[0] || '', s[1] || '', d.note || '']);
    }
  }
  for (var k = 0; k < TEAMS.length; k++) {
    var prefix = TEAMS[k] + ' 隊';
    writeTable_(sheet_(prefix + WEIGH_SHEET), weigh[TEAMS[k]]);
    writeTable_(sheet_(prefix + RUN_SHEET), runs[TEAMS[k]]);
  }
  retireOldView_(WEIGH_SHEET);
  retireOldView_(RUN_SHEET);
}

// 舊版把兩隊放在同一個分頁;分頁還在的話改成一行說明,避免看到過期的資料
function retireOldView_(name) {
  var old = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (old) writeTable_(old, [['這個分頁已不再更新,資料改放在「A 隊' + name + '」與「B 隊' + name + '」,可以刪除這個分頁。']]);
}
