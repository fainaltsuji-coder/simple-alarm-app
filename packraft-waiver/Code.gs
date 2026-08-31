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
  '親権者署名画像URLまたはファイルID',
  '親権者署名日'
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
        ['guardianName',  '親権者氏名'],
        ['relationship',  '参加者との続柄'],
        ['guardianPhone', '連絡先電話番号（親権者）'],
        ['guardianSignDate', '署名日'],
        ['guardianSignature', '親権者の手書き署名']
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
      isMinor ? guardianSigInfo.url : '',
      isMinor ? data.guardianSignDate : ''
    ]);

    // ---- 7. 入力済みフォームをPDF化（Driveには保存しない）----
    //   PDF作成に失敗しても、保存やメール送信は止めない（既存機能を優先）。
    var pdfBlob = null;
    try {
      var pdfBaseName = dateForFile + '_' + safeName + '_免責同意書';
      pdfBlob = buildFilledFormPdf(data, isMinor, submittedAt, pdfBaseName);
    } catch (pdfErr) {
      pdfBlob = null; // PDFなしでメールは送る
    }

    // ---- 8. 管理者へメール通知（PDFを添付）----
    sendNotification(data, submittedAt, isMinor, pdfBlob);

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
  } else if (sheet.getLastColumn() < HEADERS.length) {
    // 既存シートに列（例：親権者署名日）を追加したとき、見出しも合わせて更新する
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  }
  return sheet;
}

/** 管理者へメール通知を送る。pdfBlob があれば添付する。 */
function sendNotification(data, submittedAt, isMinor, pdfBlob) {
  var subject = '【パックラフト】免責同意書が提出されました｜' + data.name;
  var body =
    '免責同意書が提出されました。\n\n' +
    '■ 氏名：' + data.name + '\n' +
    '■ ツアー参加日：' + data.tourDate + '\n' +
    '■ 送信日時：' + submittedAt + '（日本時間）\n' +
    '■ 写真・動画の使用：' + data.photoUse + '\n' +
    '■ 未成年かどうか：' + (isMinor ? '未成年（親権者同意あり）' : '成人') + '\n\n' +
    (pdfBlob ? '入力済みの免責同意書PDFを添付しています。\n' : '') +
    '詳細はスプレッドシートをご確認ください。\n';

  var options = {};
  if (pdfBlob) {
    options.attachments = [pdfBlob];
  }
  MailApp.sendEmail(NOTIFY_EMAIL, subject, body, options);
}

/* =====================================================================
 * PDF生成（入力済みフォームを印刷したような見た目のPDFを作る）
 *   - Google Drive には保存しません（メモリ上の Blob を作るだけ）。
 *   - HTML → PDF の変換に一時ファイルは作りません（削除も不要）。
 * ===================================================================== */

/** 入力済みフォームを再現したPDFの Blob を返す。 */
function buildFilledFormPdf(data, isMinor, submittedAt, fileBaseName) {
  var html = buildFilledFormHtml(data, isMinor, submittedAt);
  // HTMLのBlobをPDFへ変換（Driveファイルは作られないので後片付け不要）
  var htmlBlob = Utilities.newBlob(html, MimeType.HTML, fileBaseName + '.html');
  var pdfBlob = htmlBlob.getAs(MimeType.PDF).setName(fileBaseName + '.pdf');
  return pdfBlob;
}

/** HTMLの特殊文字を安全に変換する（レイアウト崩れ・タグ混入を防ぐ）。 */
function escapeHtml(s) {
  if (s === null || s === undefined) return '';
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * 入力済みフォームを再現した印刷用HTMLを組み立てる。
 * 画面の Index.html の見た目・文章・項目順にできるだけ合わせています。
 * （PDF変換エンジンの都合で、flexbox等は使わずシンプルなHTML/CSSにしています）
 */
function buildFilledFormHtml(data, isMinor, submittedAt) {
  // ラジオ・チェックの選択状態を記号で表現
  var photoYes = (data.photoUse === '同意する')   ? '●' : '○';
  var photoNo  = (data.photoUse === '同意しない') ? '●' : '○';
  var agreeBox = (data.agree === true)            ? '☑' : '☐';

  // 署名画像（dataURLをそのまま埋め込み）
  var sigImg = data.signature
    ? '<img src="' + data.signature + '" style="width:100%;max-width:520px;height:auto;border:1px solid #888;">'
    : '<div style="color:#999;">（署名なし）</div>';

  // 参加者情報の表
  function row(label, value) {
    return '<tr>' +
      '<td style="width:38%;padding:7px 8px;border:1px solid #cbd2da;background:#f2f5f8;font-weight:bold;font-size:13px;">' + label + '</td>' +
      '<td style="padding:7px 8px;border:1px solid #cbd2da;font-size:14px;">' + escapeHtml(value) + '</td>' +
      '</tr>';
  }

  var html = '';
  html += '<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">';
  html += '<style>';
  html += 'body{font-family:sans-serif;color:#1f2937;margin:24px;line-height:1.6;}';
  html += '.title{background:#1c7c54;color:#fff;padding:14px 16px;border-radius:6px;text-align:center;margin-bottom:16px;}';
  html += '.title h1{margin:0;font-size:18px;} .title p{margin:4px 0 0;font-size:12px;}';
  html += '.sec{border:1px solid #d7dce2;border-radius:6px;padding:12px 14px;margin-bottom:14px;}';
  html += '.sec h2{font-size:15px;margin:0 0 8px;padding-bottom:6px;border-bottom:2px solid #1c7c54;color:#155e3f;}';
  html += '.terms h3{font-size:13px;margin:10px 0 2px;} .terms h3:first-child{margin-top:0;}';
  html += '.terms p{font-size:12px;color:#444;margin:0 0 4px;}';
  html += '.opt{font-size:14px;margin:4px 0;} .agree{font-size:14px;margin-top:6px;}';
  html += 'table{border-collapse:collapse;width:100%;}';
  html += '.note{background:#fff8e6;border:1px solid #f0d98a;border-radius:5px;padding:8px 10px;font-size:12px;color:#7a5c00;margin-bottom:10px;}';
  html += '.stamp{font-size:11px;color:#777;text-align:right;margin-top:6px;}';
  html += '.signlabel{font-size:12px;color:#555;margin:8px 0 4px;}';
  html += '</style></head><body>';

  // ヘッダー
  html += '<div class="title"><h1>免責同意書（パックラフト体験）</h1>' +
          '<p>ご参加前に必ずお読みのうえ、ご記入ください</p></div>';

  // 免責同意書 本文
  html += '<div class="sec terms"><h2>免責同意書 本文</h2>';
  html += '<h3>1. 自己責任の理解</h3><p>私は、パックラフトが自然環境下で行われるアクティビティであり、転覆・落水・衝突・水難・怪我・体調不良・虫刺されなどのリスクがあることを理解しています。これらのリスクについて、主催者の安全管理にかかわらず、自己責任で参加することに同意します。</p>';
  html += '<h3>2. 損害賠償の免除</h3><p>私は、本イベント中に発生した事故・怪我・病気・死亡・物品の紛失・損害等について、主催者・ガイド・関係者に対し一切の責任を問わず、損害賠償等を請求しないことに同意します。</p>';
  html += '<h3>3. 保険の加入と利用</h3><p>私は、主催者が提供する傷害保険・賠償責任保険の内容を理解し、不足がある場合は自身で保険に加入する責任があることを認識しています。</p>';
  html += '<h3>4. 健康状態</h3><p>私は、現在の健康状態が良好であり、医師から運動制限を受けていないことをここに証明します。また、飲酒・薬物の影響下で参加していないことを誓約します。</p>';
  html += '<h3>5. 緊急時の対応</h3><p>万が一の事故や怪我の際には、主催者が応急処置や救急搬送を行うことに同意し、その結果について主催者に責任を問わないことに同意します。</p>';
  html += '<h3>6. 写真・動画の使用</h3><p>ツアー中に主催者またはスタッフが撮影した写真・動画を、Webサイト、SNS、パンフレットその他の広報活動に使用することについて、下記からお選びください。</p>';
  html += '</div>';

  // 写真・動画の使用
  html += '<div class="sec"><h2>写真・動画の使用</h2>';
  html += '<div class="opt">' + photoYes + '　同意する</div>';
  html += '<div class="opt">' + photoNo + '　同意しない</div>';
  html += '</div>';

  // ご参加者の情報
  html += '<div class="sec"><h2>ご参加者の情報</h2><table>';
  html += row('ツアー参加日', data.tourDate);
  html += row('氏名', data.name);
  html += row('生年月日', data.birthDate);
  html += row('電話番号', data.phone);
  html += row('緊急連絡先氏名', data.emgName);
  html += row('緊急連絡先電話番号', data.emgPhone);
  html += '</table></div>';

  // 同意確認
  html += '<div class="sec"><h2>同意確認</h2>';
  html += '<p style="font-size:13px;margin:0 0 6px;">上記内容を読み、理解したうえで同意します。</p>';
  html += '<div class="agree">' + agreeBox + '　上記内容に同意します</div>';
  html += '</div>';

  // 参加者の署名
  html += '<div class="sec"><h2>参加者の署名</h2>';
  html += '<div class="signlabel">参加者 署名</div>' + sigImg;
  html += '</div>';

  // 親権者セクション（未成年のみ）
  if (isMinor) {
    var gSigImg = data.guardianSignature
      ? '<img src="' + data.guardianSignature + '" style="width:100%;max-width:520px;height:auto;border:1px solid #888;">'
      : '<div style="color:#999;">（署名なし）</div>';

    html += '<div class="sec"><h2>【未成年者用】親権者の同意欄（18歳未満の方が参加される場合）</h2>';
    html += '<p style="font-size:13px;margin:0 0 8px;">私は、上記参加者が本イベントに参加することを許可し、免責事項を全て理解・同意の上、親権者として署名いたします。</p>';
    html += '<p style="font-size:13px;margin:0 0 10px;">また、万一の事故・怪我等があった場合でも、主催者・ガイド・関係者に対して責任を追及しないことに同意します。</p>';
    html += '<table>';
    html += row('親権者氏名', data.guardianName);
    html += row('参加者との続柄', data.relationship);
    html += row('連絡先電話番号', data.guardianPhone);
    html += row('署名日', data.guardianSignDate);
    html += '</table>';
    html += '<div class="signlabel">親権者 手書き署名</div>' + gSigImg;
    html += '</div>';
  }

  // 送信日時（記録用）
  html += '<div class="stamp">送信日時：' + escapeHtml(submittedAt) + '（日本時間）</div>';

  html += '</body></html>';
  return html;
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
