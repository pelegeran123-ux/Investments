// ============================================================
// NEW FEATURE: BULLETPROOF TRANSACTION LOGGING
// ============================================================
function logTransaction(txData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetTransactions = ss.getSheetByName('פעולות');
    var sheetPortfolio = ss.getSheetByName('תיק');

    if (!sheetTransactions || !sheetPortfolio) {
      throw new Error("שגיאה: לשונית 'פעולות' או 'תיק' אינה קיימת בקובץ.");
    }

    // A. Dynamically lookup Asset Class (אפיק) and Ticker based on "תיק" structure
    var portfolioData = sheetPortfolio.getDataRange().getValues();
    var ticker = txData.ticker || "";
    var assetClass = "כללי"; // fallback

    for (var i = 0; i < portfolioData.length; i++) {
      if (String(portfolioData[i][1]).trim() === txData.assetName) { // Column B
        ticker = String(portfolioData[i][2]).trim();                // Column C
        assetClass = String(portfolioData[i][4]).trim();            // Column E
        break;
      }
    }

    // Determine absolute last row to append
    var lastRow = sheetTransactions.getLastRow();
    var newRow = lastRow + 1;

    // Currency Hardcoded Logic (Column H)
    var isUSD = (txData.assetName === "iShares Bitcoin Trust ETF" ||
                 txData.assetName === "Mp Materials Corp" ||
                 txData.assetName === "Exxon Mobil Corp");
    var currency = isUSD ? "$" : "ILS";

    // Data parsing
    // Format the date properly for sheets to recognize it natively
    var txDate = txData.date ? new Date(txData.date) : new Date();

    // B. Inject Dynamic Column Values & Exact Formulas (A through N)
    var formulaI = '=IF(H' + newRow + ' = "ILS", 1, INDEX(GOOGLEFINANCE("CURRENCY:" & H' + newRow + ' & "ILS", "price", A' + newRow + '), 2, 2))';
    var formulaJ = '=IF(H' + newRow + ' = "$", -G' + newRow + '*F' + newRow + ', "")';
    var formulaK = '=IF(H' + newRow + ' = "ILS", -G' + newRow + '*F' + newRow + '/100, J' + newRow + '*I' + newRow + ')';
    
    // --> העדכון שביקשת לעמודות M ו-N:
    var formulaM = '=IF(H' + newRow + ' = "$", L' + newRow + '*I' + newRow + ', L' + newRow + ')';
    var formulaN = '=K' + newRow + '+M' + newRow;

    var rowData = [
      txDate,                  // A
      txData.type,             // B
      txData.assetName,        // C
      ticker,                  // D
      assetClass,              // E
      Number(txData.quantity), // F
      Number(txData.rate),     // G
      currency,                // H
      formulaI,                // I
      formulaJ,                // J
      formulaK,                // K
      Number(txData.fee),      // L
      formulaM,                // M
      formulaN                 // N
    ];

    // Safely write the entire array to the spreadsheet in one operation
    var targetRange = sheetTransactions.getRange(newRow, 1, 1, rowData.length);
    targetRange.setValues([rowData]);

    // C. Update Named Ranges Dynamically
    var rangesToUpdate = ['alut_bruto_UP', 'alut_neto_UP', 'cashflow_dates_UP'];
    
    rangesToUpdate.forEach(function(rName) {
      var namedRangeDef = ss.getNamedRange(rName);
      if (namedRangeDef) {
        var range = namedRangeDef.getRange();
        var sheet = range.getSheet();
        var startRow = range.getRow();
        var startCol = range.getColumn();
        var numCols = range.getNumColumns();
        
        // Calculate the new boundaries stretching from the original start row down to the newly appended row
        var newNumRows = newRow - startRow + 1;
        
        if (newNumRows > 0) {
          var newRange = sheet.getRange(startRow, startCol, newNumRows, numCols);
          ss.setNamedRange(rName, newRange);
        }
      }
    });

    return { success: true };
  } catch (err) {
    return { success: false, error: err.message };
  }
}