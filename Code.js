// ============================================================
//  INVESTMENT PORTFOLIO DASHBOARD — Code.gs (V15 - Graph Restored)
// ============================================================

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('תיק השקעות רגב ופלג')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function cleanNum(val, isPct) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') {
    return (isPct && Math.abs(val) < 1 && val !== 0) ? val * 100 : val;
  }
  var s = String(val).replace(/[₪$%,\s]/g, '').trim();
  if (s === '' || s === '-' || s === 'N/A') return 0;
  var n = parseFloat(s);
  if (isNaN(n)) return 0;
  return (isPct && Math.abs(n) < 1 && n !== 0) ? n * 100 : n;
}

function getAssetAlias(str) {
  var n = String(str).toLowerCase();
  if (n.indexOf('stoxx') > -1 || n.indexOf('אירופה') > -1) return 'europe';
  if (n.indexOf('russell') > -1 || n.indexOf('ראסל') > -1 || n.indexOf('קטנות') > -1) return 'russell';
  if (n.indexOf('s&p') > -1 || n.indexOf('גדולות') > -1) return 'sp500';
  if (n.indexOf('msci world') > -1 || n.indexOf('עולמי') > -1 || n.indexOf('עולם') > -1) return 'world';
  if (n.indexOf('הודו') > -1 || n.indexOf('india') > -1) return 'india';
  if (n.indexOf('dax') > -1 || n.indexOf('גרמניה') > -1) return 'germany';
  if (n.indexOf('nasdaq') > -1 || n.indexOf('נאסדק') > -1) return 'nasdaq';
  if (n.indexOf('אלביט') > -1 || n.indexOf('elbit') > -1) return 'elbit';
  if (n.indexOf('exxon') > -1 || n.indexOf('אקסון') > -1) return 'exxon';
  if (n.indexOf('mp ') > -1 || n.indexOf('mp') === 0 || n.indexOf('materials') > -1) return 'mp';
  if (n.indexOf('ibit') > -1 || n.indexOf('מדד ביטקוין') > -1) return 'ibit';
  if (n.indexOf('bitcoin') > -1 || n.indexOf('ביטקוין') > -1) return 'bitcoin';
  return n.replace(/\s+/g, '');
}

function getPortfolioData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetPortfolio = ss.getSheetByName('תיק');
  var sheetTransactions = ss.getSheetByName('פעולות');
  var sheetYields = ss.getSheetByName('תשואות');

  var rawPortfolio = sheetPortfolio ? sheetPortfolio.getDataRange().getValues() : [];
  var rawTransactions = sheetTransactions ? sheetTransactions.getDataRange().getValues() : [];
  var rawYields = sheetYields ? sheetYields.getDataRange().getValues() : [];

  var assetIndices = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 17];
  var kpiRow = rawPortfolio[18] || []; 
  var annualRow = rawPortfolio[29] || []; 

  var yieldsMap = {};
  rawYields.forEach(function(row) {
    var rawName = String(row[0] || '').trim();
    if (rawName === '') return;
    var alias = getAssetAlias(rawName);
    yieldsMap[alias] = {
      weekly: cleanNum(row[7], true),
      monthly: cleanNum(row[8], true),
      annual: cleanNum(row[9], true)
    };
  });

  // בניית מפת פעולות עבור הגרף
  var txMap = {};
  rawTransactions.forEach(function(row) {
    if (String(row[1] || '').trim() !== 'קניה') return;
    var alias = getAssetAlias(String(row[2] || '') + " " + String(row[3] || ''));
    var dateVal = row[0];
    var dateStr = (dateVal instanceof Date) 
      ? Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd') 
      : String(dateVal || '').trim();
    var tx = { date: dateStr, rate: cleanNum(row[6]), amount: Math.abs(cleanNum(row[13])) };
    if (!txMap[alias]) txMap[alias] = [];
    txMap[alias].push(tx);
  });

  var assets = [];
  var totalWeeklyProfitGross = 0;
  var totalNetValue = 0;

  assetIndices.forEach(function(idx) {
    var row = rawPortfolio[idx];
    if (!row) return;
    var name = String(row[1] || '').trim();
    var ticker = String(row[2] || '').trim();
    if (name === '' && ticker === '') return;
    if (name.toLowerCase().indexOf('nikkei') > -1 || ticker.toLowerCase().indexOf('nikkei') > -1) return;

    var assetAlias = getAssetAlias(name + " " + ticker);
    var assetYields = yieldsMap[assetAlias] || { weekly: 0, monthly: 0, annual: 0 };
    
    var netVal = cleanNum(row[6]);
    totalNetValue += netVal;
    totalWeeklyProfitGross += (netVal * (assetYields.weekly / 100));

    // סינון כפילויות בפעולות
    var txList = txMap[assetAlias] || [];
    var seen = {};
    txList = txList.filter(function(t) {
      var k = t.date + '|' + t.amount;
      if (seen[k]) return false;
      seen[k] = true; return true;
    });
    txList.sort(function(a, b) { return a.date < b.date ? -1 : 1; });

    assets.push({
      name: name,
      ticker: ticker,
      netValue: netVal,
      currentPrice: cleanNum(row[10]),
      totalProfit: cleanNum(row[12], false), 
      totalRoiPct: cleanNum(row[14], true),  
      targetPct: cleanNum(row[15], true),
      yields: assetYields,
      transactions: txList
    });
  });

  var taxRate = 0.25; 
  var totalWeeklyProfitNet = totalWeeklyProfitGross > 0 ? totalWeeklyProfitGross * 0.75 : totalWeeklyProfitGross;
  var weeklyYieldPctNet = (totalNetValue > 0) ? (totalWeeklyProfitNet / totalNetValue) * 100 : 0;

  return { 
    kpis: {
      netValue: totalNetValue,
      grossValue: cleanNum(kpiRow[5]),
      totalRoiPct: cleanNum(kpiRow[14], true),
      annualYieldPct: cleanNum(annualRow[6], true),
      weeklyProfitNet: totalWeeklyProfitNet,
      weeklyYieldPctNet: weeklyYieldPctNet
    }, 
    assets: assets 
  };
}