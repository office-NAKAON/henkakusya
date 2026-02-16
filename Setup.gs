/**
 * 社会科「変革者」用の Google フォームとスプレッドシートを自動作成する
 * 使い方: 新しいスプレッドシートを開き、このプロジェクト（Code.gs, Index.html, appsscript.json, Setup.gs）を
 * Apps Script に配置してから、このファイルの createFormAndSheets を実行する。
 */
function createFormAndSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    SpreadsheetApp.getUi().alert('スプレッドシートを開いた状態で実行してください。');
    return;
  }

  // 写真提出用フォルダを Drive に作成
  var folderName = '変革者 写真 提出';
  var root = DriveApp.getRootFolder();
  var folders = root.getFoldersByName(folderName);
  var folder = folders.hasNext() ? folders.next() : root.createFolder(folderName);

  // フォームを作成
  var formTitle = '社会科 変革者 提出フォーム';
  var form = FormApp.create(formTitle);
  form.setDescription('「時代を変えたのは誰か？」ワークシートの写真を提出してください。')
    .setConfirmationMessage('送信ありがとうございます。');

  form.addTextItem()
    .setTitle('組')
    .setRequired(true);
  form.addTextItem()
    .setTitle('番')
    .setRequired(true);
  form.addTextItem()
    .setTitle('氏名')
    .setRequired(true);
  form.addMultipleChoiceItem()
    .setTitle('選んだ変革者')
    .setChoiceValues(['南蛮人', '信長', '秀吉'])
    .setRequired(true);
  var fileItem = form.addFileUploadItem()
    .setTitle('写真')
    .setHelpText('ワークシート「歴史変革・貢献度査定書」を撮影した画像をアップロードしてください。')
    .setRequired(true);
  try {
    fileItem.setFolderId(folder.getId());
  } catch (e) {
    // フォルダ指定が未対応の環境では無視
  }
  fileItem.setLimit(1);

  // フォームの回答先をこのスプレッドシートに設定
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  // フォーム回答シートに「判定」「パスワード（6桁）」列を追加
  SpreadsheetApp.flush();
  var formSheet = ss.getSheetByName(formTitle);
  if (formSheet) {
    var lastCol = formSheet.getLastColumn();
    formSheet.getRange(1, lastCol + 1).setValue('判定');
    formSheet.getRange(1, lastCol + 2).setValue('パスワード（6桁）');
  }

  // 「設定」シートを追加
  var settingsSheet = ss.getSheetByName('設定');
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet('設定');
  }
  settingsSheet.getRange(1, 1, 1, 2).setValues([['選んだ変革者', '共有GemのURL']]);
  settingsSheet.getRange(2, 1, 4, 1).setValues([['南蛮人'], ['信長'], ['秀吉']]);

  var formUrl = form.getPublishedUrl();
  var editUrl = form.getEditUrl();
  SpreadsheetApp.getUi().alert(
    '作成が完了しました。\n\n' +
    '【フォーム（回答用）】\n' + formUrl + '\n\n' +
    '【フォーム編集】\n' + editUrl + '\n\n' +
    '写真の保存先フォルダ: ' + folder.getName() + '\n（マイドライブ直下）\n\n' +
    '「設定」シートの B 列に、南蛮人・信長・秀吉それぞれの共有GemのURLを入力してください。\n' +
    'その後、デプロイ → 新しいデプロイ → ウェブアプリ で結果照会用URLを発行してください。'
  );
}
