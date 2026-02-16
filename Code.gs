/**
 * 社会科「変革者」結果照会 Webアプリ
 * スプレッドシートにバインドして使用する。
 */

const SHEET_NAME_SETTINGS = '設定';
const HEADER_NAMES = {
  NAME: '氏名',
  CHOICE: '選んだ変革者',
  JUDGE: '判定',
  PASSWORD: 'パスワード（6桁）'
};
/** 設定シート: A列＝選んだ変革者（南蛮人/信長/秀吉など）、B列＝共有GemのURL。1行目はヘッダー可 */
const SETTINGS_DATA_START_ROW = 2;
const SETTINGS_KEY_COL = 1;   // A列
const SETTINGS_URL_COL = 2;   // B列

/**
 * 全角英数・スペースを半角に正規化（照合用）
 */
function normalizeForMatch(value) {
  if (value == null || value === '') return '';
  var s = String(value).trim();
  s = s.replace(/[０-９]/g, function (c) {
    return String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
  });
  s = s.replace(/[Ａ-Ｚａ-ｚ]/g, function (c) {
    return String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
  });
  s = s.replace(/\u3000/g, ' ');
  return s;
}

/**
 * ヘッダー文字列を比較用に正規化（トリム・全角括弧→半角・全角数字→半角）
 */
function normalizeHeader(value) {
  if (value == null || value === '') return '';
  var s = String(value).trim();
  s = s.replace(/（/g, '(').replace(/）/g, ')');
  s = s.replace(/[０-９]/g, function (c) {
    return String.fromCharCode(c.charCodeAt(0) - 0xFEE0);
  });
  return s;
}

/**
 * 1行目をヘッダーとして列インデックスを取得する
 * 表記ゆれに対応：全角/半角括弧・数字、「パスワード」で始まる列をパスワード列とみなす
 */
function getColumnIndices(headers) {
  var indices = { name: -1, choice: -1, judge: -1, password: -1 };
  var nName = normalizeHeader(HEADER_NAMES.NAME);
  var nChoice = normalizeHeader(HEADER_NAMES.CHOICE);
  var nJudge = normalizeHeader(HEADER_NAMES.JUDGE);
  var nPassword = normalizeHeader(HEADER_NAMES.PASSWORD);
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').trim();
    var n = normalizeHeader(h);
    if (n === nName || n.indexOf('氏名') !== -1) indices.name = i;
    if (n === nChoice || n.indexOf('選んだ変革者') !== -1) indices.choice = i;
    if (n === nJudge || n === '判定') indices.judge = i;
    if (n === nPassword || (n.indexOf('パスワード') === 0 && n.indexOf('桁') !== -1) || n === 'パスワード') indices.password = i;
  }
  return indices;
}

/**
 * ヘッダー行かどうか（スキップする行の判定）
 */
function isSettingsHeaderKey(key) {
  var k = String(key || '').trim();
  return k.indexOf('選んだ変革者') !== -1 || k.indexOf('共有Gem') !== -1 || k.indexOf('URL') !== -1 || k === 'リンク' || k === '';
}

/**
 * 選んだ変革者に応じた共有GemのURLを「設定」シートから取得する
 * 設定シート: A列＝選んだ変革者（南蛮人/信長/秀吉 など）、B列＝URL。1行目がヘッダーでもデータでも対応。
 * @param {string} choice - フォームの「選んだ変革者」（南蛮人・信長・秀吉・織田信長・豊臣秀吉 など）
 */
function getGemUrlByChoice(choice) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME_SETTINGS);
    if (!sheet) return '';
    var choiceNorm = String(choice || '').trim();
    if (choiceNorm === '') return '';
    var lastRow = Math.max(sheet.getLastRow(), 1);
    var startRow = 1;
    var data = sheet.getRange(startRow, SETTINGS_KEY_COL, Math.min(lastRow, 20), SETTINGS_URL_COL).getValues();
    for (var i = 0; i < data.length; i++) {
      var key = String(data[i][0] || '').trim();
      var url = String(data[i][1] || '').trim();
      if (isSettingsHeaderKey(key)) continue;
      if (url === '') continue;
      if (key === choiceNorm) return url;
      if (choiceNorm.indexOf(key) !== -1 || key.indexOf(choiceNorm) !== -1) return url;
    }
    return '';
  } catch (e) {
    console.error('getGemUrlByChoice error:', e);
    return '';
  }
}

/**
 * 氏名＋パスワードで照会し、判定結果を返す
 * @param {string} name - 氏名
 * @param {string} password - パスワード（6桁）
 * @return {Object} { success, type, displayName?, gemUrl?, message? }
 *   type: 'qualified' | 'disqualified' | 'pending' | 'not_found'
 */
function lookupResult(name, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = ss.getSheets();
    if (!sheets || sheets.length === 0) {
      return { success: false, error: 'シートが見つかりません' };
    }
    var formSheet = null;
    var headers = null;
    var indices = null;
    for (var s = 0; s < sheets.length; s++) {
      var sh = sheets[s];
      if (sh.getName() === SHEET_NAME_SETTINGS) continue;
      var lastR = sh.getLastRow();
      if (lastR < 2) continue;
      var row1 = sh.getRange(1, 1, 1, Math.min(sh.getLastColumn(), 20)).getValues()[0];
      var idx = getColumnIndices(row1);
      if (idx.name >= 0 && idx.judge >= 0 && idx.password >= 0 && idx.choice >= 0) {
        formSheet = sh;
        headers = row1;
        indices = idx;
        break;
      }
    }
    if (!formSheet) {
      var firstSheet = sheets[0];
      var lastRow = firstSheet.getLastRow();
      var row1 = lastRow >= 1 ? firstSheet.getRange(1, 1, 1, Math.min(firstSheet.getLastColumn(), 20)).getValues()[0] : [];
      var found = row1.map(function (c) { return '"' + String(c || '').trim() + '"'; }).join(', ');
      return { success: false, error: '必要な列（氏名・選んだ変革者・判定・パスワード（6桁））がそろったシートが見つかりません。各シートの1行目をヘッダーにし、列名を確認してください。先頭シートの1行目: ' + found };
    }
    var lastRow = formSheet.getLastRow();
    var data = formSheet.getRange(1, 1, lastRow, formSheet.getLastColumn()).getValues();
    headers = data[0];
    indices = getColumnIndices(headers);
    var nameNorm = normalizeForMatch(name);
    var passNorm = normalizeForMatch(password);
    for (var r = 1; r < data.length; r++) {
      var row = data[r];
      var rowName = normalizeForMatch(row[indices.name]);
      var rowPass = normalizeForMatch(row[indices.password]);
      if (rowPass === '') continue;
      if (rowName === nameNorm && rowPass === passNorm) {
        var judge = String(row[indices.judge] || '').trim();
        var displayName = String(row[indices.name] || '').trim() || name;
        if (judge === '') {
          return {
            success: true,
            type: 'pending',
            displayName: displayName,
            message: 'まだ判定がありません。しばらくしてから再度お試しください。'
          };
        }
        if (judge === '合格') {
          var choice = String(row[indices.choice] || '').trim();
          var gemUrl = getGemUrlByChoice(choice);
          return {
            success: true,
            type: 'qualified',
            displayName: displayName,
            gemUrl: gemUrl,
            message: null
          };
        }
        if (judge === '不合格') {
          return {
            success: true,
            type: 'disqualified',
            displayName: displayName,
            message: '不合格です。写真を再提出してください。'
          };
        }
        return {
          success: true,
          type: 'pending',
          displayName: displayName,
          message: 'まだ判定がありません。しばらくしてから再度お試しください。'
        };
      }
    }
    return { success: true, type: 'not_found', message: '該当する結果がありません。氏名とパスワードを確認してください。' };
  } catch (e) {
    console.error('lookupResult error:', e);
    return { success: false, error: e.message };
  }
}

/**
 * Webアプリのエントリポイント
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('社会科 結果照会')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
