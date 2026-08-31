/**
 * パックラフトツアー 電子免責同意書 Webフォーム
 * -------------------------------------------------
 * Google Apps Script だけで完結します。
 *   - Google Apps Script（このファイル）
 *   - Google Sheets（回答の保存先）
 *   - Google Drive（署名画像の保存先）
 *   - Gmail（管理者への通知）
 *
 * ▼ 使い方は同じフォルダの README.md を必ず読んでください。
 * ▼ 下の「設定」の3か所を、あなたの環境に合わせて書き換えてください。
 */

/* =====================================================================
 * 設定（ここだけ書き換えればOK）
 * ===================================================================== */

// ① 回答を保存する Google スプレッドシートの ID
//    スプレッドシートの URL のこの部分です:
//    https://docs.google.com/spreadsheets/d/【この部分がID】/edit
var SPREADSHEET_ID = 'ここにスプレッドシートIDを貼り付けてください';

// ② 署名画像を保存する Google Drive のフォルダ名（自動で作成されます）
var DRIVE_FOLDER_NAME = 'パックラフト免責同意書';

// ③ 提出があったときに通知するメールアドレス
var NOTIFY_EMAIL = 'Kumanomankitsu@gmail.com';

// （通常は変更不要）
var SHEET_NAME = '回答';          // 保存先シートの名前
var TIMEZONE   = 'Asia/Tokyo';    // タイムゾーン（日本時間）

/* =====================================================================
 * スプレッドシートの列見出し
 * ===================================================================== */
var HEADERS = [
  '送信日時',
  'ツアー参加日',
  '氏名',
  '生年月日',
  '年齢',
  '電話番号',
  '緊急連絡先氏名',
  '緊急連絡先電話番号',
  '写真動画使用',
  '免責事項同意',
  '署名画像URLまたはファイルID',
  '未成年かどうか',
  '親権者氏名',
  '続柄',
  '親権者電話番号',
  '親権者署名画像URLまたはファイルID'
];

/* =====================================================================
 * Webアプリを開いたときの処理（フォームを表示する）
 * ===================================================================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('パックラフト 免責同意書')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* =====================================================================
 * フォームから送信されたときの処理（HTML側から google.script.run で呼ばれる）
 *   data … フォームの入力内容（オブジェクト）
 *   戻り値 … { ok: true } または { ok: false, message: '...' }
 * ===================================================================== */
function submitForm(data) {
  try {
    // ---- 1. サーバー側でも必須項目をチェック（安全のため）----
    var required = [
      ['tourDate',        'ツアー参加日'],
      ['name',            '氏名'],
      ['birthDate',       '生年月日'],
      ['phone',           '電話番号'],
      ['emgName',         '緊急連絡先氏名'],
      ['emgPhone',        '緊急連絡先電話番号'],
      ['photoUse',        '写真・動画の使用可否'],
      ['signature',       '署名']
    ];
    for (var i = 0; i < required.length; i++) {
      var key = required[i][0];
      if (!data[key] || String(data[key]).trim() === '') {
        return { ok: false, message: required[i][1] + 'が入力されていません。' };
      }
    }
    if (data.agree !== true) {
      return { ok: false, message: '免責事項への同意にチェックが必要です。' };
    }

    // ---- 2. 年齢を計算（ツアー参加日時点）----
    var age = calcAge(data.birthDate, data.tourDate);
    if (age === null) {
      return { ok: false, message: '生年月日またはツアー参加日が正しくありません。' };
    }
    var isMinor = age < 18;

    // ---- 3. 未成年なら親権者情報も必須 ----
    if (isMinor) {
      var minorRequired = [
        ['guardianName',  '親権者・法定代理人氏名'],
        ['relationship',  '参加者との続柄'],
        ['guardianPhone', '親権者電話番号'],
        ['guardianSignature', '親権者の署名']
      ];
      for (var j = 0; j < minorRequired.length; j++) {
        var mkey = minorRequired[j][0];
        if (!data[mkey] || String(data[mkey]).trim() === '') {
          return { ok: false, message: minorRequired[j][1] + 'が入力されていません。' };
        }
      }
    }

    // ---- 4. 送信日時（日本時間）----
    var now = new Date();
    var submittedAt = Utilities.formatDate(now, TIMEZONE, 'yyyy/MM/dd HH:mm:ss');
    var dateForFile = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
    var safeName = sanitizeForFileName(data.name);

    // ---- 5. 署名画像を Google Drive に保存 ----
    var folder = getOrCreateFolder(DRIVE_FOLDER_NAME);

    var sigInfo = saveSignature(
      folder,
      data.signature,
      dateForFile + '_' + safeName + '_署名.png'
    );

    var guardianSigInfo = { id: '', url: '' };
    if (isMinor) {
      guardianSigInfo = saveSignature(
        folder,
        data.guardianSignature,
        dateForFile + '_' + safeName + '_親権者署名.png'
      );
    }

    // ---- 6. スプレッドシートに1行追加 ----
    var sheet = getOrCreateSheet();
    sheet.appendRow([
      submittedAt,
      data.tourDate,
      data.name,
      data.birthDate,
      age,
      data.phone,
      data.emgName,
      data.emgPhone,
      data.photoUse,
      '同意する',
      sigInfo.url,
      isMinor ? '未成年' : '成人',
      isMinor ? data.guardianName : '',
      isMinor ? data.relationship : '',
      isMinor ? data.guardianPhone : '',
      isMinor ? guardianSigInfo.url : ''
    ]);

    // ---- 7. 管理者へメール通知 ----
    sendNotification(data, submittedAt, isMinor);

    return { ok: true };

  } catch (err) {
    // エラー内容を分かりやすく返す
    return { ok: false, message: 'サーバーでエラーが発生しました：' + err.message };
  }
}

/* =====================================================================
 * 補助関数
 * ===================================================================== */

/** ツアー参加日時点の満年齢を計算する。失敗したら null。 */
function calcAge(birthDateStr, tourDateStr) {
  var b = new Date(birthDateStr);
  var t = new Date(tourDateStr);
  if (isNaN(b.getTime()) || isNaN(t.getTime())) return null;
  var age = t.getFullYear() - b.getFullYear();
  var m = t.getMonth() - b.getMonth();
  if (m < 0 || (m === 0 && t.getDate() < b.getDate())) {
    age--;
  }
  return age;
}

/** ファイル名に使えない文字を安全な文字に置き換える。 */
function sanitizeForFileName(name) {
  if (!name) return '名無し';
  return String(name).replace(/[\\/:*?"<>|\s]+/g, '_').substring(0, 50);
}

/** 名前でフォルダを探し、無ければ作って返す。 */
function getOrCreateFolder(name) {
  var it = DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(name);
}

/** base64 の署名データ(PNG)を Drive に保存する。非公開のまま。 */
function saveSignature(folder, dataUrl, fileName) {
  // dataUrl は "data:image/png;base64,XXXX" の形
  var base64 = dataUrl.indexOf(',') >= 0 ? dataUrl.split(',')[1] : dataUrl;
  var bytes = Utilities.base64Decode(base64);
  var blob = Utilities.newBlob(bytes, 'image/png', fileName);
  var file = folder.createFile(blob);
  // 一般公開しない（デフォルトで作成者のみ閲覧可）。念のため共有を明示的に閉じる。
  try {
    file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  } catch (e) {
    // 共有設定に失敗しても保存自体は成功しているので無視
  }
  return { id: file.getId(), url: file.getUrl() };
}

/** 保存先シートを取得（無ければ作成し、見出しを付ける）。 */
function getOrCreateSheet() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  // 1行目が空なら見出しを設定
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** 管理者へメール通知を送る。 */
function sendNotification(data, submittedAt, isMinor) {
  var subject = '【パックラフト】免責同意書が提出されました｜' + data.name;
  var body =
    '免責同意書が提出されました。\n\n' +
    '■ 氏名：' + data.name + '\n' +
    '■ ツアー参加日：' + data.tourDate + '\n' +
    '■ 送信日時：' + submittedAt + '（日本時間）\n' +
    '■ 写真・動画の使用：' + data.photoUse + '\n' +
    '■ 未成年かどうか：' + (isMinor ? '未成年（親権者同意あり）' : '成人') + '\n\n' +
    '詳細はスプレッドシートをご確認ください。\n';
  MailApp.sendEmail(NOTIFY_EMAIL, subject, body);
}

/* =====================================================================
 * 動作テスト用（任意）
 *   スクリプトエディタでこの関数を実行すると、設定が正しいか確認できます。
 * ===================================================================== */
function testSetup() {
  var sheet = getOrCreateSheet();
  Logger.log('スプレッドシート名: ' + sheet.getParent().getName());
  var folder = getOrCreateFolder(DRIVE_FOLDER_NAME);
  Logger.log('Driveフォルダ: ' + folder.getName() + '（' + folder.getUrl() + '）');
  Logger.log('通知先メール: ' + NOTIFY_EMAIL);
  Logger.log('設定は正常です。');
}
