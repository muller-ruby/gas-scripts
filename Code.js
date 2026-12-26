// 集計データの入力シート名。
const SALES_SHEET_NAME = '売上データ';

// 月次サマリーの出力シート名。
const SUMMARY_SHEET_NAME = '月次サマリー';

// ダッシュボードのWebアプリ入口。
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('売上ダッシュボード')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// HTMLテンプレート内で利用するスタイルとスクリプトを読み込む。
function include(fileName) {
  return HtmlService.createHtmlOutputFromFile(fileName).getContent();
}

// スプレッドシートを開いたときにメニューを表示する。
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('売上ダッシュボード')
    .addItem('月次サマリーを更新', 'updateMonthlySummary')
    .addItem('ダッシュボードを開く', 'openDashboard')
    .addToUi();
}

// ダッシュボードを新しいタブで開く。
function openDashboard() {
  const scriptUrl = ScriptApp.getService().getUrl();
  if (!scriptUrl) {
    SpreadsheetApp.getUi().alert('Webアプリとして初回デプロイしてください。');
    return;
  }
  SpreadsheetApp.getUi().alert('新しいタブで次のURLを開いてください:\n' + scriptUrl);
}

// 売上データを集計し、月次サマリーシートへ書き込む。
function updateMonthlySummary() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = getOrCreateSalesSheet(spreadsheet);
  const summarySheet = getOrCreateSummarySheet(spreadsheet);
  const values = salesSheet.getDataRange().getValues();

  if (values.length < 2) {
    summarySheet.getRange('A1:C2').setValues([
      ['年月', '売上合計', '件数'],
      ['データなし', 0, 0]
    ]);
    return getDashboardData();
  }

  const monthlyTotals = {};

  // 1行目はヘッダーとして扱い、各行の売上を年月単位で集計する。
  for (let rowIndex = 1; rowIndex < values.length; rowIndex += 1) {
    const saleDate = parseSaleDate(values[rowIndex][0]);
    const amount = Number(values[rowIndex][1]);

    if (!saleDate || isNaN(amount)) {
      continue;
    }

    const yearMonth = Utilities.formatDate(saleDate, spreadsheet.getSpreadsheetTimeZone(), 'yyyy-MM');
    if (!monthlyTotals[yearMonth]) {
      monthlyTotals[yearMonth] = { amount: 0, count: 0 };
    }
    monthlyTotals[yearMonth].amount += amount;
    monthlyTotals[yearMonth].count += 1;
  }

  const yearMonths = Object.keys(monthlyTotals).sort();
  const outputRows = [['年月', '売上合計', '件数']];

  yearMonths.forEach(function(yearMonth) {
    outputRows.push([
      yearMonth,
      monthlyTotals[yearMonth].amount,
      monthlyTotals[yearMonth].count
    ]);
  });

  if (outputRows.length === 1) {
    outputRows.push(['データなし', 0, 0]);
  }

  summarySheet.clearContents();
  summarySheet.getRange(1, 1, outputRows.length, 3).setValues(outputRows);
  summarySheet.setFrozenRows(1);
  summarySheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  summarySheet.getRange(2, 2, outputRows.length - 1, 1).setNumberFormat('¥#,##0');

  createSummaryChart(spreadsheet, summarySheet);
  return getDashboardData();
}

// ダッシュボードに表示する集計データを返す。
function getDashboardData() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let summarySheet = spreadsheet.getSheetByName(SUMMARY_SHEET_NAME);

  if (!summarySheet) {
    return updateMonthlySummary();
  }

  const values = summarySheet.getDataRange().getValues();
  if (values.length < 2) {
    return { labels: [], amounts: [], counts: [], totalAmount: 0, totalCount: 0, updatedAt: new Date().toISOString() };
  }

  const labels = [];
  const amounts = [];
  const counts = [];
  let totalAmount = 0;
  let totalCount = 0;

  for (let rowIndex = 1; rowIndex < values.length; rowIndex += 1) {
    const yearMonth = String(values[rowIndex][0]);
    const amount = Number(values[rowIndex][1]) || 0;
    const count = Number(values[rowIndex][2]) || 0;

    if (!yearMonth || yearMonth === 'データなし') {
      continue;
    }

    labels.push(yearMonth);
    amounts.push(amount);
    counts.push(count);
    totalAmount += amount;
    totalCount += count;
  }

  return {
    labels: labels,
    amounts: amounts,
    counts: counts,
    totalAmount: totalAmount,
    totalCount: totalCount,
    updatedAt: new Date().toISOString()
  };
}

// 入力シートがない場合はテンプレートを作成する。
function getOrCreateSalesSheet(spreadsheet) {
  let salesSheet = spreadsheet.getSheetByName(SALES_SHEET_NAME);
  if (!salesSheet) {
    salesSheet = spreadsheet.insertSheet(SALES_SHEET_NAME);
  }

  if (salesSheet.getLastRow() === 0) {
    salesSheet.getRange('A1:C1').setValues([['日付', '売上金額', '商品名']]);
    salesSheet.getRange('A1:C1').setFontWeight('bold');
  }

  return salesSheet;
}

// サマリーシートがない場合は作成する。
function getOrCreateSummarySheet(spreadsheet) {
  let summarySheet = spreadsheet.getSheetByName(SUMMARY_SHEET_NAME);
  if (!summarySheet) {
    summarySheet = spreadsheet.insertSheet(SUMMARY_SHEET_NAME);
  }
  return summarySheet;
}

// 日付と数値を月単位集計用に正規化する。
function parseSaleDate(value) {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : value;
  }

  const parsedDate = new Date(value);
  return isNaN(parsedDate.getTime()) ? null : parsedDate;
}

// 月次サマリーから棒グラフを作成する。
function createSummaryChart(spreadsheet, summarySheet) {
  const charts = summarySheet.getCharts();
  charts.forEach(function(chart) {
    summarySheet.removeChart(chart);
  });

  if (summarySheet.getLastRow() < 2) {
    return;
  }

  const chart = summarySheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(summarySheet.getRange(1, 1, summarySheet.getLastRow(), 2))
    .setPosition(summarySheet.getLastRow() + 2, 1, 0, 0)
    .setOption('title', '月別売上推移')
    .setOption('height', 360)
    .setOption('width', 720)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: '年月' })
    .setOption('vAxis', { title: '売上金額', format: '¥#,##0' })
    .build();

  summarySheet.insertChart(chart);
}

// 毎日実行するトリガーを登録する。
function createDailyTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'updateMonthlySummary') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('updateMonthlySummary')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
}
