/**
 * Retrieves all the rows in the active spreadsheet that contain data and logs the
 * values for each row.
 * For more information on using the Spreadsheet API, see
 * https://developers.google.com/apps-script/service_spreadsheet
 */
function readRows() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var rows = sheet.getDataRange();
  var numRows = rows.getNumRows();
  var values = rows.getValues();

  for (var i = 0; i <= numRows - 1; i++) {
    var row = values[i];
    Logger.log(row);
  }
};

/**
 * Adds a custom menu to the active spreadsheet, containing a single menu item
 * for invoking the readRows() function specified above.
 * The onOpen() function, when defined, is automatically invoked whenever the
 * spreadsheet is opened.
 * For more information on using the Spreadsheet API, see
 * https://developers.google.com/apps-script/service_spreadsheet
 */
function onOpen() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet();
  var entries = [{
    name : "Read Data",
    functionName : "readRows"
  }];
  sheet.addMenu("Script Center Menu", entries);
};

/*====================================================================================================================================*
  ImportJSON by Trevor Lohrbeer (@FastFedora)
  ====================================================================================================================================
  Version:      1.1
  Project Page: http://blog.fastfedora.com/projects/import-json
  Copyright:    (c) 2012 by Trevor Lohrbeer
  License:      GNU General Public License, version 3 (GPL-3.0) 
                http://www.opensource.org/licenses/gpl-3.0.html
  ------------------------------------------------------------------------------------------------------------------------------------
  A library for importing JSON feeds into Google spreadsheets. Functions include:

     ImportJSON            For use by end users to import a JSON feed from a URL 
     ImportJSONAdvanced    For use by script developers to easily extend the functionality of this library
 *====================================================================================================================================*/

/**
 * Imports a JSON feed and returns the results to be inserted into a Google Spreadsheet.
 * @customfunction
 */
function ImportJSON(url, query, options) {
  return ImportJSONAdvanced(url, query, options, includeXPath_, defaultTransform_);
}

/**
 * Wrapper that allows forcing recalculation by passing a changing 'refresh' argument (e.g. NOW()).
 * Example:
 *   =ImportJSONRefresh(A1, "/path", "", TEXT(Settings!B1,"yyyymmddHH"))
 */
function ImportJSONRefresh(url, query, options, refresh) {
  var sep = url.indexOf("?") > -1 ? "&" : "?";
  var u = url + sep + "ts=" + encodeURIComponent(refresh);
  return ImportJSONAdvanced(u, query, options, includeXPath_, defaultTransform_);
}

/**
 * Advanced version for scripts (not callable directly from sheet).
 * Adds no-cache headers and a cache-buster so upstream caches don’t return stale data.
 */
function ImportJSONAdvanced(url, query, options, includeFunc, transformFunc) {
  var cacheBuster = (url.indexOf("?") > -1 ? "&" : "?") + "tss=" + Date.now();
  var fullUrl = url + cacheBuster;

  var jsondata = UrlFetchApp.fetch(fullUrl, {
    headers: {
      "Cache-Control": "no-cache",
      "Pragma": "no-cache",
      "User-Agent": "AppsScript-ImportJSON/1.0"
    },
    followRedirects: true,
    muteHttpExceptions: true
  });

  if (jsondata.getResponseCode() !== 200) {
    throw new Error("ImportJSONAdvanced: HTTP " + jsondata.getResponseCode());
  }

  var object = JSON.parse(jsondata.getContentText());
  return parseJSONObject_(object, query, options, includeFunc, transformFunc);
}

/** URL-encodes a value. */
function URLEncode(value) {
  return encodeURIComponent(value.toString());  
}

/** Parses a JSON object and returns a two-dimensional array. */
function parseJSONObject_(object, query, options, includeFunc, transformFunc) {
  var headers = new Array();
  var data    = new Array();
  
  if (query && !Array.isArray(query) && query.toString().indexOf(",") != -1) {
    query = query.toString().split(",");
  }
  
  if (options) {
    options = options.toString().split(",");
  }
    
  parseData_(headers, data, "", 1, object, query, options, includeFunc);
  parseHeaders_(headers, data);
  transformData_(data, options, transformFunc);
  
  return hasOption_(options, "noHeaders") ? (data.length > 1 ? data.slice(1) : new Array()) : data;
}

/** Walks the JSON and fills data. */
function parseData_(headers, data, path, rowIndex, value, query, options, includeFunc) {
  var dataInserted = false;
  
  if (isObject_(value)) {
    for (key in value) {
      if (parseData_(headers, data, path + "/" + key, rowIndex, value[key], query, options, includeFunc)) {
        dataInserted = true; 
      }
    }
  } else if (Array.isArray(value) && isObjectArray_(value)) {
    for (var i = 0; i < value.length; i++) {
      if (parseData_(headers, data, path, rowIndex, value[i], query, options, includeFunc)) {
        dataInserted = true;
        rowIndex++;
      }
    }
  } else if (!includeFunc || includeFunc(query, path, options)) {
    if (Array.isArray(value)) {
      value = value.join(); 
    }
    if (!data[rowIndex]) {
      data[rowIndex] = new Array();
    }
    if (!headers[path] && headers[path] != 0) {
      headers[path] = Object.keys(headers).length;
    }
    data[rowIndex][headers[path]] = value;
    dataInserted = true;
  }
  
  return dataInserted;
}

/** Writes headers into first row. */
function parseHeaders_(headers, data) {
  data[0] = new Array();
  for (key in headers) {
    data[0][headers[key]] = key;
  }
}

/** Applies transform function. */
function transformData_(data, options, transformFunc) {
  for (var i = 0; i < data.length; i++) {
    for (var j = 0; j < data[i].length; j++) {
      transformFunc(data, i, j, options);
    }
  }
}

/** Type helpers. */
function isObject_(test) { return Object.prototype.toString.call(test) === '[object Object]'; }
function isObjectArray_(test) {
  for (var i = 0; i < test.length; i++) {
    if (isObject_(test[i])) return true;
  }
  return false;
}

/** Query include logic. */
function includeXPath_(query, path, options) {
  if (!query) return true;
  else if (Array.isArray(query)) {
    for (var i = 0; i < query.length; i++) {
      if (applyXPathRule_(query[i], path, options)) return true;
    }
  } else {
    return applyXPathRule_(query, path, options);
  }
  return false; 
};
function applyXPathRule_(rule, path, options) { return path.indexOf(rule) == 0; }

/** Default transform. */
function defaultTransform_(data, row, column, options) {
  if (!data[row][column]) {
    if (row < 2 || hasOption_(options, "noInherit")) data[row][column] = "";
    else data[row][column] = data[row-1][column];
  } 
  if (!hasOption_(options, "rawHeaders") && row == 0) {
    if (column == 0 && data[row].length > 1) removeCommonPrefixes_(data, row);
    data[row][column] = toTitleCase_(data[row][column].toString().replace(/[\/\_]/g, " "));
  }
  if (!hasOption_(options, "noTruncate") && data[row][column]) {
    data[row][column] = data[row][column].toString().substr(0, 256);
  }
  if (hasOption_(options, "debugLocation")) {
    data[row][column] = "[" + row + "," + column + "]" + data[row][column];
  }
}
function removeCommonPrefixes_(data, row) {
  var matchIndex = data[row][0].length;
  for (var i = 1; i < data[row].length; i++) {
    matchIndex = findEqualityEndpoint_(data[row][i-1], data[row][i], matchIndex);
    if (matchIndex == 0) return;
  }
  for (var i = 0; i < data[row].length; i++) {
    data[row][i] = data[row][i].substring(matchIndex, data[row][i].length);
  }
}
function findEqualityEndpoint_(string1, string2, stopAt) {
  if (!string1 || !string2) return -1; 
  var maxEndpoint = Math.min(stopAt, string1.length, string2.length);
  for (var i = 0; i < maxEndpoint; i++) {
    if (string1.charAt(i) != string2.charAt(i)) return i;
  }
  return maxEndpoint;
}
function toTitleCase_(text) {
  if (text == null) return null;
  return text.replace(/\w\S*/g, function(word) { return word.charAt(0).toUpperCase() + word.substr(1).toLowerCase(); });
}
function hasOption_(options, option) { return options && options.indexOf(option) >= 0; }
