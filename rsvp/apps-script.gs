/**
 * 結婚式 Web招待状の出欠回答を、Google スプレッドシートに書き込むスクリプト
 *
 * 使い方（5分ほど）
 * 1. Google スプレッドシートを新しく作る（例：「結婚式 出欠回答」）
 * 2. メニューの「拡張機能」→「Apps Script」を開く
 * 3. 最初からあるコードを消して、このファイルの中身をすべて貼り付けて保存
 * 4. 右上の「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *      次のユーザーとして実行：自分
 *      アクセスできるユーザー：全員
 *    で「デプロイ」。表示された「ウェブアプリのURL」（https://script.google.com/macros/s/…/exec）をコピー
 * 5. index.html の RSVP_ENDPOINT = '' の '' の中にそのURLを入れる
 */

const SHEET_NAME = '回答';
const HEADERS = [
  '受付日時', '出欠', 'ゲスト', 'お名前', 'ふりがな', 'メール', '電話番号',
  '郵便番号', 'ご住所', 'アレルギー', 'アレルギー詳細', 'お連れ様', 'メッセージ'
];

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  sh.appendRow([
    new Date(), d.attendance, d.side, d.name, d.kana, d.email, d.tel,
    d.zip, d.address, d.allergy, d.allergyDetail, d.companions, d.message
  ].map(v => (v === undefined ? '' : v)));
  return ContentService.createTextOutput('ok');
}
