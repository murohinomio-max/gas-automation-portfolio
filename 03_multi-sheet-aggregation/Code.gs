/**
 * 複数シート 自動転記 & 集計ツール（ポートフォリオサンプル）
 *
 * 想定シナリオ：
 *   複数店舗（または複数担当者・複数拠点）がそれぞれ別シートに日報（売上等）を手入力しており、
 *   本社側で毎回コピペしてまとめている、という「データ転記・集計」系の最頻出ニーズを自動化する。
 *
 *   01/02番（フォーム→通知）とは異なり、スプレッドシートのメニューから
 *   ボタン感覚で実行できるUIにしてある（非エンジニアのクライアントが一番使いやすい形）。
 *
 * 前提のスプレッドシート構成：
 *   ・入力シート（複数、シート名はCONFIG.INPUT_SHEET_NAMESで指定）
 *       列: A 日付 / B 商品 / C 数量 / D 金額 / E 担当者   （1行目は見出し）
 *   ・「全店舗データ」シート：本スクリプトが全入力シートを1つに転記する（自動作成）
 *   ・「集計」シート：店舗別・商品別・日別の集計結果を書き出す（自動作成）
 */

const CONFIG = {
  INPUT_SHEET_NAMES: ['店舗A', '店舗B', '店舗C'],
  CONSOLIDATED_SHEET_NAME: '全店舗データ',
  SUMMARY_SHEET_NAME: '集計',
  NOTIFY_EMAIL: PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL'), // 任意。未設定なら通知メールはスキップ
  INPUT_COLUMNS: {
    DATE: 1,
    ITEM: 2,
    QTY: 3,
    AMOUNT: 4,
    STAFF: 5,
  },
};

/**
 * スプレッドシートを開いたときにメニューを追加する。
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('業務自動化')
    .addItem('全店舗データを集計する', 'consolidateAndSummarize')
    .addItem('サンプルデータを作成する（デモ用）', 'setupSampleData')
    .addToUi();
}

/**
 * メイン処理：全入力シートを読み込み→転記シートへ統合→集計シートへ書き出し。
 */
function consolidateAndSummarize() {
  const rows = readAllInputSheets();
  writeConsolidatedSheet(rows);
  writeSummarySheet(rows);
  notifyCompletion(rows.length);

  SpreadsheetApp.getUi().alert(`集計が完了しました（${rows.length}件のデータを処理しました）`);
}

/**
 * 全入力シートを走査し、店舗名を付けた1本のデータ配列にまとめる。
 */
function readAllInputSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rows = [];

  CONFIG.INPUT_SHEET_NAMES.forEach((sheetName) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return; // シートが存在しない場合はスキップ

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    values.forEach((r) => {
      const [date, item, qty, amount, staff] = r;
      if (!date) return; // 空行はスキップ
      rows.push({ store: sheetName, date, item, qty, amount, staff });
    });
  });

  return rows;
}

/**
 * 統合データを「全店舗データ」シートに書き出す（毎回作り直す）。
 */
function writeConsolidatedSheet(rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, CONFIG.CONSOLIDATED_SHEET_NAME);
  sheet.clear();
  sheet.appendRow(['店舗', '日付', '商品', '数量', '金額', '担当者']);

  if (rows.length === 0) return;
  const values = rows.map((r) => [r.store, r.date, r.item, r.qty, r.amount, r.staff]);
  sheet.getRange(2, 1, values.length, 6).setValues(values);
}

/**
 * 店舗別・商品別・日別の集計を「集計」シートに書き出す。
 */
function writeSummarySheet(rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet(ss, CONFIG.SUMMARY_SHEET_NAME);
  sheet.clear();

  const byStore = aggregate(rows, (r) => r.store);
  const byItem = aggregate(rows, (r) => r.item);
  const byDate = aggregate(rows, (r) => formatDate(r.date));

  let cursorRow = 1;
  cursorRow = writeAggregationBlock(sheet, cursorRow, '■ 店舗別集計', byStore);
  cursorRow = writeAggregationBlock(sheet, cursorRow + 1, '■ 商品別集計', byItem);
  writeAggregationBlock(sheet, cursorRow + 1, '■ 日別集計', byDate);
}

/**
 * key関数でグルーピングし、件数・数量合計・金額合計を集計する。
 */
function aggregate(rows, keyFn) {
  const map = {};
  rows.forEach((r) => {
    const key = keyFn(r);
    if (!map[key]) map[key] = { count: 0, qty: 0, amount: 0 };
    map[key].count += 1;
    map[key].qty += Number(r.qty) || 0;
    map[key].amount += Number(r.amount) || 0;
  });
  return map;
}

function writeAggregationBlock(sheet, startRow, title, aggregated) {
  sheet.getRange(startRow, 1).setValue(title);
  sheet.getRange(startRow + 1, 1, 1, 4).setValues([['項目', '件数', '合計数量', '合計金額']]);

  const keys = Object.keys(aggregated);
  const values = keys.map((key) => [key, aggregated[key].count, aggregated[key].qty, aggregated[key].amount]);
  if (values.length > 0) {
    sheet.getRange(startRow + 2, 1, values.length, 4).setValues(values);
  }
  return startRow + 2 + values.length;
}

/**
 * 集計完了メールを送る（NOTIFY_EMAILが設定されている場合のみ）。
 */
function notifyCompletion(processedCount) {
  if (!CONFIG.NOTIFY_EMAIL) return;
  MailApp.sendEmail({
    to: CONFIG.NOTIFY_EMAIL,
    subject: '【自動集計】処理が完了しました',
    body: `全店舗データの集計が完了しました。\n処理件数: ${processedCount}件\n実行日時: ${new Date()}`,
  });
}

function getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function formatDate(date) {
  return Utilities.formatDate(new Date(date), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * デモ用：CONFIG.INPUT_SHEET_NAMESで指定した入力シートを作成し、サンプルデータを流し込む。
 * 実データがなくても、このボタン→「全店舗データを集計する」の順で一通りの動作を確認できる。
 */
function setupSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const items = ['商品A', '商品B', '商品C'];
  const staffs = ['田中', '佐藤', '鈴木'];

  CONFIG.INPUT_SHEET_NAMES.forEach((sheetName) => {
    const sheet = getOrCreateSheet(ss, sheetName);
    sheet.clear();
    sheet.appendRow(['日付', '商品', '数量', '金額', '担当者']);

    for (let i = 0; i < 5; i++) {
      const date = new Date();
      date.setDate(date.getDate() - i);
      const item = items[i % items.length];
      const qty = Math.ceil(Math.random() * 10);
      const amount = qty * 1000;
      const staff = staffs[i % staffs.length];
      sheet.appendRow([date, item, qty, amount, staff]);
    }
  });

  SpreadsheetApp.getUi().alert('サンプルデータを作成しました。「全店舗データを集計する」を実行して動作を確認してください。');
}
