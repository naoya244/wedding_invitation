/**
 * 結婚式 Web招待状の出欠回答を
 *   1) ふたりの LINE グループに送る
 *   2) 念のため Google スプレッドシートにも残す
 * スクリプト（Google Apps Script）
 *
 * ─── 準備（はじめに1回だけ） ───────────────────────────
 * A. LINE の準備
 *   1. LINE Developers（https://developers.line.biz/）に LINE アカウントでログイン
 *   2. プロバイダーを作り、「Messaging API」チャネルを作る（＝お知らせ用の LINE 公式アカウントができる）
 *   3. LINE Official Account Manager の「応答設定」で
 *        ・「グループ・複数人トークへの参加を許可する」をオン
 *        ・「応答メッセージ」をオフ ／「Webhook」をオン
 *   4. チャネルの「Messaging API設定」タブで「チャネルアクセストークン（長期）」を発行してコピー
 *
 * B. このスクリプトの準備
 *   1. Google スプレッドシートを新しく作る（例：「結婚式 出欠回答」）
 *   2. 「拡張機能」→「Apps Script」を開き、最初のコードを消して、このファイルの中身を貼り付けて保存
 *   3. 左の歯車「プロジェクトの設定」→「スクリプト プロパティ」に
 *        LINE_TOKEN ＝ A-4 でコピーしたトークン
 *      を追加
 *   4. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *        次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 *      で「デプロイ」し、「ウェブアプリのURL」（…/exec）をコピー
 *
 * C. つなぐ
 *   1. LINE Developers の「Messaging API設定」→「Webhook URL」に B-4 のURLを入れて「Webhookの利用」をオン
 *   2. 公式アカウントを友だち追加し、ふたりの LINE グループに招待する
 *   3. グループで「出欠通知ここ」と送る → 「このグループに出欠の回答をお送りします」と返ってきたら完了
 *   4. index.html の RSVP_ENDPOINT = '' の '' に B-4 のURLを入れる
 * ────────────────────────────────────────────
 */

// 回答の控えを残すスプレッドシート（「結婚式 出欠回答」）
const SHEET_ID = '1g1bxavo512ETMmVp9dE48weqc4q46jHxXmLxdttpRS0';
const SHEET_NAME = '回答';
const HEADERS = [
  '受付日時', '出欠', 'ゲスト', 'お名前', 'ふりがな', 'メール', '電話番号',
  '郵便番号', 'ご住所', 'アレルギー', 'アレルギー詳細', 'お連れ様', 'メッセージ'
];
const REGISTER_WORD = '出欠通知ここ';

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  if (body.events) return handleLineWebhook(body.events);   // LINE からの通知
  return handleRsvp(body);                                   // 招待状からの回答
}

/* ---------- 招待状からの回答 ---------- */
function handleRsvp(d) {
  saveToSheet(d);
  const groupId = PropertiesService.getScriptProperties().getProperty('LINE_GROUP_ID');
  if (groupId) pushToLine(groupId, formatMessage(d));
  return ContentService.createTextOutput('ok');
}

function formatMessage(d) {
  const lines = [
    '💌 出欠の回答が届きました',
    '',
    `【${d.attendance || '-'}】${d.name || ''}（${d.kana || ''}）`,
    `${d.side || ''}`,
    '',
    `メール：${d.email || '-'}`,
    `電話：${d.tel || '-'}`,
  ];
  if (d.zip || d.address) lines.push(`住所：${d.zip ? '〒' + d.zip + ' ' : ''}${d.address || ''}`);
  lines.push(`アレルギー：${d.allergy || '-'}${d.allergyDetail ? '（' + d.allergyDetail + '）' : ''}`);
  if (d.companions) lines.push(`お連れ様：${d.companions}`);
  if (d.message) lines.push('', `メッセージ：${d.message}`);
  return lines.join('\n').slice(0, 4900);
}

function saveToSheet(d) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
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
}

/* ---------- LINE ---------- */
function handleLineWebhook(events) {
  events.forEach(ev => {
    const isRegister = ev.type === 'message' && ev.message && ev.message.type === 'text'
      && ev.message.text.trim() === REGISTER_WORD && ev.source && ev.source.type === 'group';
    if (isRegister) {
      PropertiesService.getScriptProperties().setProperty('LINE_GROUP_ID', ev.source.groupId);
      replyToLine(ev.replyToken, 'このグループに出欠の回答をお送りします 💐');
    }
  });
  return ContentService.createTextOutput('ok');
}

function lineApi(path, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/' + path, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
}
function pushToLine(to, text) { lineApi('push', { to, messages: [{ type: 'text', text }] }); }
function replyToLine(replyToken, text) { lineApi('reply', { replyToken, messages: [{ type: 'text', text }] }); }

// 初回に一度だけ実行して、スプレッドシートと外部通信の許可を出す
function authorize() {
  SpreadsheetApp.openById(SHEET_ID).getName();
  UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { muteHttpExceptions: true });
}
