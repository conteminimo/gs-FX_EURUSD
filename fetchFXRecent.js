function fetchFXRecent() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ALPHA_KEY = "5BNZI5VAGA84ERA5"; // ✅ Your API key
  
  var url = "https://www.alphavantage.co/query?function=FX_DAILY&from_symbol=USD&to_symbol=CAD&apikey=" + ALPHA_KEY + "&outputsize=compact";
  var response = UrlFetchApp.fetch(url);
  var json = JSON.parse(response.getContentText());
  
  if (!json["Time Series FX (Daily)"]) return;

  var sheet = ss.getSheetByName("FX_RECENT");
  sheet.clear();
  
  var values = [];
  var ts = json["Time Series FX (Daily)"];
  for (var date in ts) {
    values.push([date, parseFloat(ts[date]["4. close"])]);
  }
  
  // Sort newest first
  values.sort((a,b) => new Date(b[0]) - new Date(a[0]));
  sheet.getRange(1,1,values.length,2).setValues(values);
}