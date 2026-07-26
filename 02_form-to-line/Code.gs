/**
 * フォーム回答 自動集計 & LINE通知ツール（ポートフォリオサンプル）
 *
 * 01番のSlack版と同じ構成で、通知先をLINE公式アカウント（Messaging API）に変更したもの。
 * LINE Notifyは2025年3月末でサービス終了しているため、現行の正しい実装として
 * Messaging APIのpush送信を使用する。
 *
 * 前提のスプレッドシート構成：
 *   ・「フォームの回答 1」シート：Googleフォームが自動生成する回答シート
 *       列: A タイムスタンプ / B お名前 / C メールアドレス / D 種別 / E 内容 / F 緊急度
 *   ・「集計」シート：本スクリプトが書き込む集計結果（手動で作成しておく）
 */

// ==== 設定値（クライアントごとに書き換える想定） ====
const CONFIG = {
  RESPONSE_SHEET_NAME: 'フォームの回答 1',
  SUMMARY_SHEET_NAME: '集計',
  LINE_CHANNEL_ACCESS_TOKEN: PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN'),
  LINE_TARGET_ID: PropertiesService.getScriptProperties().getProperty('LINE_TARGET_ID'), // 通知先のuserId or groupId
  COLUMNS: {
    TIMESTAMP: 1, // A列
    NAME: 2,      // B列
    EMAIL: 3,     // C列
    CATEGORY: 4,  // D列
    BODY: 5,      // E列
    URGENCY: 6,   // F列
  },
  URGENT_LABEL: '緊急',
};

/**
 * Googleフォーム送信時に発火するトリガー用関数。
 * トリガー設定: 編集→現在のプロジェクトのトリガー→「フォーム送信時」で本関数を登録する。
 */
function onFormSubmit(e) {
  const row = e.values;
  const responseData = {
    timestamp: row[CONFIG.COLUMNS.TIMESTAMP - 1],
    name: row[CONFIG.COLUMNS.NAME - 1],
    email: row[CONFIG.COLUMNS.EMAIL - 1],
    category: row[CONFIG.COLUMNS.CATEGORY - 1],
    body: row[CONFIG.COLUMNS.BODY - 1],
    urgency: row[CONFIG.COLUMNS.URGENCY - 1] || '',
  };

  updateSummarySheet();
  postNewResponseToLine(responseData);
}

/**
 * 集計シートを最新の回答データから作り直す。
 */
function updateSummarySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const responseSheet = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  const summarySheet = ss.getSheetByName(CONFIG.SUMMARY_SHEET_NAME);

  const lastRow = responseSheet.getLastRow();
  if (lastRow < 2) return;

  const data = responseSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const categoryCounts = {};
  let todayCount = 0;
  let urgentCount = 0;

  data.forEach((r) => {
    const [timestamp, , , category, , urgency] = r;
    categoryCounts[category] = (categoryCounts[category] || 0) + 1;

    const rowDate = Utilities.formatDate(new Date(timestamp), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (rowDate === today) todayCount++;
    if (urgency === CONFIG.URGENT_LABEL) urgentCount++;
  });

  summarySheet.clear();
  summarySheet.appendRow(['集計項目', '件数']);
  summarySheet.appendRow(['累計件数', data.length]);
  summarySheet.appendRow(['本日の件数', todayCount]);
  summarySheet.appendRow(['緊急対応件数', urgentCount]);
  summarySheet.appendRow(['', '']);
  summarySheet.appendRow(['種別ごとの件数', '']);
  Object.keys(categoryCounts).forEach((category) => {
    summarySheet.appendRow([category, categoryCounts[category]]);
  });
}

/**
 * 新着1件をLINEに通知する。
 */
function postNewResponseToLine(responseData) {
  const isUrgent = responseData.urgency === CONFIG.URGENT_LABEL;
  const prefix = isUrgent ? '【緊急】' : '';

  const text =
    `${prefix}📩 新しいフォーム回答\n` +
    `種別: ${responseData.category}\n` +
    `お名前: ${responseData.name}\n` +
    `内容: ${responseData.body}\n` +
    `受信日時: ${Utilities.formatDate(new Date(responseData.timestamp), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm')}`;

  postToLine(text);
}

/**
 * 前日分のサマリーをLINEに投稿する。時間主導型トリガー（毎朝9時など）に登録する。
 */
function postDailySummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const responseSheet = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  const lastRow = responseSheet.getLastRow();
  if (lastRow < 2) return;

  const data = responseSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  const targetDate = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'yyyy-MM-dd');

  const rowsYesterday = data.filter((r) => {
    const rowDate = Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return rowDate === targetDate;
  });

  const categoryCounts = {};
  rowsYesterday.forEach((r) => {
    const category = r[3];
    categoryCounts[category] = (categoryCounts[category] || 0) + 1;
  });

  const breakdown = Object.keys(categoryCounts).length
    ? Object.entries(categoryCounts).map(([k, v]) => `　・${k}: ${v}件`).join('\n')
    : '　・回答なし';

  const text = `📊 ${targetDate} のフォーム回答サマリー\n合計: ${rowsYesterday.length}件\n${breakdown}`;

  postToLine(text);
}

/**
 * LINE Messaging API（push送信）でメッセージを送る共通関数。
 * 通知先は個人（userId）でもグループ（groupId）でも同じ関数で送れる。
 */
function postToLine(text) {
  if (!CONFIG.LINE_CHANNEL_ACCESS_TOKEN || !CONFIG.LINE_TARGET_ID) {
    throw new Error('LINE_CHANNEL_ACCESS_TOKEN / LINE_TARGET_ID が未設定です。スクリプトプロパティに登録してください。');
  }
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${CONFIG.LINE_CHANNEL_ACCESS_TOKEN}` },
    payload: JSON.stringify({
      to: CONFIG.LINE_TARGET_ID,
      messages: [{ type: 'text', text }],
    }),
  });
}

/**
 * セットアップ時にuserId / groupIdを取得するためのWebhook受け口。
 * 1. このプロジェクトを「ウェブアプリ」としてデプロイし、発行されたURLを
 *    LINE Developersコンソールの Webhook URL に設定する
 * 2. 通知先にしたい相手（またはグループ）からBotに何かメッセージを送る
 * 3. 実行数（実行ログ）を開くと、送信元のuserId / groupIdがログに出力される
 * 4. IDを控えたら、スクリプトプロパティにLINE_TARGET_IDとして登録する
 *    （Webhook自体は以降使わないので、そのままでも無効化してもどちらでもよい）
 */
const DEBUG_SPREADSHEET_ID = '1L87pNVRG-WitX-osOIMAR-H5_IqTRlVmiTJ91XA0xH0';
const DEBUG_LOG_SHEET_NAME = '友だち追加ログ';

function doPost(e) {
  const ss = SpreadsheetApp.openById(DEBUG_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(DEBUG_LOG_SHEET_NAME) || ss.insertSheet(DEBUG_LOG_SHEET_NAME);
  try {
    const body = JSON.parse(e.postData.contents);
    const events = body.events || [];
    if (events.length === 0) {
      sheet.appendRow([new Date(), '検証テスト（空イベント）', '']);
    } else {
      const source = events[0].source;
      const id = source.groupId || source.userId;
      sheet.appendRow([new Date(), source.type, id]);
    }
  } catch (err) {
    sheet.appendRow([new Date(), 'エラー', err.message]);
  }
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * 動作確認用：実データなしでダミーの回答を1件流して集計・LINE通知をテストする。
 */
function testWithSampleData() {
  ensureResponseSheetExists();
  const sample = {
    timestamp: new Date(),
    name: 'テスト太郎',
    email: 'test@example.com',
    category: 'お問い合わせ',
    body: '動作確認用のサンプルデータです。',
    urgency: '緊急',
  };
  updateSummarySheet();
  postNewResponseToLine(sample);
}

/**
 * 動作確認用：実際のGoogleフォームがまだ無い場合に、
 * 「フォームの回答 1」「集計」シートをダミーで用意する。
 */
function ensureResponseSheetExists() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let responseSheet = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  if (!responseSheet) {
    responseSheet = ss.insertSheet(CONFIG.RESPONSE_SHEET_NAME);
    responseSheet.appendRow(['タイムスタンプ', 'お名前', 'メールアドレス', '種別', '内容', '緊急度']);
    responseSheet.appendRow([new Date(), 'サンプル花子', 'sample@example.com', 'お問い合わせ', 'これはダミーデータです。', '']);
  }

  if (!ss.getSheetByName(CONFIG.SUMMARY_SHEET_NAME)) {
    ss.insertSheet(CONFIG.SUMMARY_SHEET_NAME);
  }
}
