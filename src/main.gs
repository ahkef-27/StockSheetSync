function fetchDailyStockPrices() {
  const startTime = Date.now();
  const maxRetries = 2;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    if (isPastSafeLimit(startTime)) {
      Logger.log("安全制限時間に近づいたため処理を終了します。");
      return;
    }

    try {
      const now = new Date();
      const hour = now.getHours();
      const minute = now.getMinutes();

      const props = PropertiesService.getScriptProperties();
      const today = Utilities.formatDate(now, "Asia/Tokyo", "yyyy-MM-dd");
      const lastReset = props.getProperty("lastResetDate");

      if (hour === 22 && minute < 30) {
        if (lastReset !== today) {
          resetDailySheet();
          props.setProperty("lastResetDate", today);
        }
        return;
      }

      const isNightTime =
        (hour === 22 && minute >= 30) ||
        (hour >= 23) ||
        (hour < 5) ||
        (hour === 5 && minute < 30);

      if (!isNightTime) return;

      const ss = SpreadsheetApp.getActiveSpreadsheet();
      let sheet = ss.getSheetByName("本日株価");

      if (!sheet) {
        resetDailySheet();
        sheet = ss.getSheetByName("本日株価");
      }

      const symbols = ["AAPL", "META", "GOOGL"];
      const prices = getBatchPricesFromGoogle(sheet, symbols, startTime);

      const row = [now, ...prices];
      sheet.appendRow(row);

      const lastRow = sheet.getLastRow();
      colorizePricesHorizontal(sheet, lastRow);

      if (!isPastSafeLimit(startTime)) {
        createDailyChart();
      }
      styleHeaderRows();

      break;
    } catch (e) {
      Logger.log(`fetchDailyStockPrices 試行 ${attempt}/${maxRetries} でエラー: ${e.message}`);
      if (attempt === maxRetries || isPastSafeLimit(startTime)) {
        throw e;
      }
      Utilities.sleep(attempt * 3000);
    }
  }
}
