/**
 * フォーム回答 自動集計 & Slack通知ツール（ポートフォリオサンプル）
 *
 * 想定シナリオ：
 *   問い合わせ/申込フォーム(Googleフォーム)の回答が来るたびに
 *   1. 集計シート（種別ごとの件数・本日件数・未対応件数）を自動更新
 *   2. Slackに整形済みメッセージを即時通知（緊急度が高い場合は@here付き）
 *   3. 毎朝、前日分のサマリーをSlackに自動投稿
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
  SLACK_WEBHOOK_URL: PropertiesService.getScriptProperties().getProperty('SLACK_WEBHOOK_URL'),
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
  const row = e.values; // フォームの回答が配列で渡ってくる

  // タイムスタンプは e.values だとタイムゾーンが正しく反映されない文字列で渡ってくることがあるため、
  // シートに実際に書き込まれた値（正しいDateオブジェクト）を読み直す。
  const responseSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  const lastRow = responseSheet.getLastRow();
  const actualTimestamp = responseSheet.getRange(lastRow, CONFIG.COLUMNS.TIMESTAMP).getValue();

  const responseData = {
    timestamp: actualTimestamp,
    name: row[CONFIG.COLUMNS.NAME - 1],
    email: row[CONFIG.COLUMNS.EMAIL - 1],
    category: row[CONFIG.COLUMNS.CATEGORY - 1],
    body: row[CONFIG.COLUMNS.BODY - 1],
    urgency: row[CONFIG.COLUMNS.URGENCY - 1] || '',
  };

  updateSummarySheet();
  postNewResponseToSlack(responseData);
}

/**
 * 集計シートを最新の回答データから作り直す。
 * 件数がそこまで多くない想定（数千件規模まで）なのでシンプルに全件走査する。
 */
function updateSummarySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const responseSheet = ss.getSheetByName(CONFIG.RESPONSE_SHEET_NAME);
  const summarySheet = ss.getSheetByName(CONFIG.SUMMARY_SHEET_NAME);

  const lastRow = responseSheet.getLastRow();
  if (lastRow < 2) return; // ヘッダーのみの場合は何もしない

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
 * 新着1件をSlackに通知する。
 */
function postNewResponseToSlack(responseData) {
  const isUrgent = responseData.urgency === CONFIG.URGENT_LABEL;
  const mention = isUrgent ? '<!here> ' : '';

  const text =
    `${mention}📩 新しいフォーム回答がありました\n` +
    `*種別:* ${responseData.category}\n` +
    `*お名前:* ${responseData.name}\n` +
    `*内容:* ${responseData.body}\n` +
    `*受信日時:* ${Utilities.formatDate(new Date(responseData.timestamp), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm')}`;

  postToSlack(text);
}

/**
 * 前日分のサマリーをSlackに投稿する。時間主導型トリガー（毎朝9時など）に登録する。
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

  const text =
    `📊 ${targetDate} のフォーム回答サマリー\n` +
    `合計: ${rowsYesterday.length}件\n` +
    `${breakdown}`;

  postToSlack(text);
}

/**
 * Slack Incoming Webhookへメッセージを送信する共通関数。
 */
function postToSlack(text) {
  if (!CONFIG.SLACK_WEBHOOK_URL) {
    throw new Error('SLACK_WEBHOOK_URL が未設定です。プロジェクトの設定→スクリプトプロパティに登録してください。');
  }
  UrlFetchApp.fetch(CONFIG.SLACK_WEBHOOK_URL, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ text }),
  });
}

/**
 * 動作確認用：実データなしでダミーの回答を1件流して集計・Slack通知をテストする。
 * スクリプトエディタでこの関数を選択して実行するだけで一通り確認できる。
 */
function testWithSampleData() {
  const sample = {
    timestamp: new Date(),
    name: 'テスト太郎',
    email: 'test@example.com',
    category: 'お問い合わせ',
    body: '動作確認用のサンプルデータです。',
    urgency: '緊急',
  };
  updateSummarySheet();
  postNewResponseToSlack(sample);
}
