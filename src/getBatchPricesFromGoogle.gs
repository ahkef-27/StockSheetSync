function getBatchPricesFromGoogle(sheet, symbols, startTime) {
  const startCol = 26;
  const targetRange = sheet.getRange(1, startCol, 1, symbols.length);
  const formulas = [symbols.map(s => `=GOOGLEFINANCE("${s}", "price")`)];

  try {
    targetRange.setFormulas(formulas);
    SpreadsheetApp.flush();

    Utilities.sleep(2000);
    let values = [];

    for (let i = 0; i < 4; i++) {
      if (isPastSafeLimit(startTime)) break;
      values = targetRange.getValues()[0];
      const isAllReady = values.every(v => typeof v === "number" && !isNaN(v));
      if (isAllReady) break;
      Utilities.sleep(2000);
    }

    return values.map(v => (typeof v === "number" && !isNaN(v) ? v : null));
  } finally {
    targetRange.clearContent();
  }
}
