/**
 * =============================================================================
 * 売れ数転記スクリプト - 診断(読み取り専用)
 * =============================================================================
 *
 * 【概要】
 * サービス分集計だけが下に追記される原因を調べるための一時的なスクリプトです。
 * シートへの書き込みは一切行いません。
 *
 * 【使い方】
 * GASエディタで diagnoseSalesTransfer() を実行し、実行ログを確認します。
 *
 * 【依存】
 * 06(MAKER_CONFIGS, SOURCE_SPREADSHEET_ID, TARGET_SHEET_NAME)と
 * 08(共通関数)を利用します。スプレッドシートIDはこのファイルに書きません。
 */

/**
 * 不具合のあるサービス分集計と、正常なCANを比較して出力する
 */
function diagnoseSalesTransfer() {
  console.log(`スクリプトのタイムゾーン: ${Session.getScriptTimeZone()}`);

  ['サービス分集計', 'CAN'].forEach(name => {
    const config = MAKER_CONFIGS.find(c => c.name === name);
    const sourceSS = openSpreadsheet(SOURCE_SPREADSHEET_ID);
    const targetSS = openSpreadsheet(config.targetId);
    const sourceSheet = getSheet(sourceSS, config.sheetName);
    const targetSheet = getSheet(targetSS, config.targetSheetName || TARGET_SHEET_NAME);

    console.log(`========== ${name} ==========`);
    console.log(`元: TZ=${sourceSS.getSpreadsheetTimeZone()} / 言語=${sourceSS.getSpreadsheetLocale()}`);
    console.log(`先: TZ=${targetSS.getSpreadsheetTimeZone()} / 言語=${targetSS.getSpreadsheetLocale()}`);

    const lastRow = getLastRowWithData(targetSheet);
    const firstRow = Math.max(1, lastRow - COPY_ROW_CONFIG.rowCount + 1);

    logDateColumn_('元', sourceSheet, COPY_ROW_CONFIG.startRow, COPY_ROW_CONFIG.rowCount);
    logDateColumn_('先', targetSheet, firstRow, lastRow - firstRow + 1);

    console.log(`先の最終行(A列): ${lastRow} / シート全体の最終行: ${targetSheet.getLastRow()}`);
    console.log(`次回の貼付開始行: ${calculateStartRow(sourceSheet, targetSheet)}`);
  });
}

/**
 * A列の指定範囲について、GASが受け取る値の情報をログ出力する
 *
 * @param {string} label - 「元」または「先」
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - 対象シート
 * @param {number} startRow - 開始行
 * @param {number} numRows - 行数
 */
function logDateColumn_(label, sheet, startRow, numRows) {
  const range = sheet.getRange(startRow, 1, numRows, 1);
  const values = range.getValues();
  const displays = range.getDisplayValues();
  const formats = range.getNumberFormats();

  values.forEach((row, i) => {
    const value = row[0];
    let type = typeof value;
    if (value instanceof Date) type = 'Date';
    if (value === '') type = '空欄';

    console.log(
      `${label} A${startRow + i}: 型=${type} / 判定文字列="${formatDateToString(value)}"` +
      ` / 表示="${displays[i][0]}" / 表示形式="${formats[i][0]}"`
    );
  });
}


/**
 * 有効な全メーカーの貼付開始行を確認する(書き込みなし)
 */
function checkAllMakers() {
  const sourceSS = openSpreadsheet(SOURCE_SPREADSHEET_ID);
  getActiveMakers().forEach(config => {
    try {
      const sourceSheet = getSheet(sourceSS, config.sheetName);
      const targetSheet = getSheet(openSpreadsheet(config.targetId), config.targetSheetName || TARGET_SHEET_NAME);
      const lastRow = getLastRowWithData(targetSheet);
      console.log(`OK ${config.name}: 開始行=${calculateStartRow(sourceSheet, targetSheet)} / 最終行=${lastRow}`);
    } catch (error) {
      console.error(`NG ${config.name}: ${error.message}`);
    }
  });
}