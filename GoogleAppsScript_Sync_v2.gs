const DEFAULT_CFG = {
  gnId: "1vSZwMZQtgSWj50bvBzAyPe-srmq474be",
  gnGid: "1219910343",
  gnSheet: "PL01 (GN KH 2026)",
  gnStart: 144,
  gnEnd: 185,
  qtId: "1nrts0x2k9X-5ld8wB1_6hVEu3gNAw5z_",
  qtGid: "1896705358",
  qtSheet: "PL 5.1 Danh muc du an QTDAHT",
  qtStart: 100,
  qtEnd: 152
};

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  var cfg = {
    gnId: p.gnId || DEFAULT_CFG.gnId,
    gnGid: p.gnGid || DEFAULT_CFG.gnGid,
    gnSheet: p.gnSheet || DEFAULT_CFG.gnSheet,
    gnStart: parseInt(p.gnStart || DEFAULT_CFG.gnStart, 10),
    gnEnd: parseInt(p.gnEnd || DEFAULT_CFG.gnEnd, 10),
    qtId: p.qtId || DEFAULT_CFG.qtId,
    qtGid: p.qtGid || DEFAULT_CFG.qtGid,
    qtSheet: p.qtSheet || DEFAULT_CFG.qtSheet,
    qtStart: parseInt(p.qtStart || DEFAULT_CFG.qtStart, 10),
    qtEnd: parseInt(p.qtEnd || DEFAULT_CFG.qtEnd, 10)
  };

  var res = {
    ok: true,
    syncedAt: Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm"),
    gn: null,
    qt: null,
    errors: []
  };

  try {
    res.gn = readFileRows(cfg.gnId, cfg.gnGid, cfg.gnSheet, cfg.gnStart, cfg.gnEnd, 54, true);
  } catch (err) {
    res.errors.push("Giải ngân: " + err.message);
  }

  try {
    res.qt = readFileRows(cfg.qtId, cfg.qtGid, cfg.qtSheet, cfg.qtStart, cfg.qtEnd, 13, false);
  } catch (err) {
    res.errors.push("QTDAHT: " + err.message);
  }

  if (res.errors.length === 2) res.ok = false;

  var out = JSON.stringify(res);
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + "(" + out + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function readFileRows(fileId, gid, sheetName, startRow, endRow, maxCols, isGn) {
  var file = DriveApp.getFileById(fileId);
  var mime = file.getMimeType();

  if (mime === MimeType.GOOGLE_SHEETS) {
    var ss = SpreadsheetApp.openById(fileId);
    return {
      mode: "native_sheet",
      startRow: startRow,
      endRow: endRow,
      rows: extractRangeValues(ss, sheetName, gid, startRow, endRow, maxCols, isGn)
    };
  }

  var tempId = null;
  try {
    var copyResp = UrlFetchApp.fetch(
      "https://www.googleapis.com/drive/v3/files/" + encodeURIComponent(fileId) + "/copy?supportsAllDrives=true",
      {
        method: "post",
        contentType: "application/json",
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        payload: JSON.stringify({
          name: "_TMP_QLDA_SYNC_" + Date.now(),
          mimeType: "application/vnd.google-apps.spreadsheet"
        }),
        muteHttpExceptions: true
      }
    );
    if (copyResp.getResponseCode() === 200) {
      tempId = JSON.parse(copyResp.getContentText()).id;
      var tempSs = SpreadsheetApp.openById(tempId);
      return {
        mode: "xlsx_converted",
        startRow: startRow,
        endRow: endRow,
        rows: extractRangeValues(tempSs, sheetName, gid, startRow, endRow, maxCols, isGn)
      };
    }
  } finally {
    if (tempId) {
      try { DriveApp.getFileById(tempId).setTrashed(true); } catch (e) {}
    }
  }

  var url = "https://docs.google.com/spreadsheets/d/" + encodeURIComponent(fileId) +
            "/export?format=csv&gid=" + encodeURIComponent(gid);
  var resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    followRedirects: true,
    muteHttpExceptions: true
  });
  var body = resp.getContentText("UTF-8");
  if (resp.getResponseCode() !== 200 || body.trim().charAt(0) === "<") {
    throw new Error("Không đọc được file .xlsx (HTTP " + resp.getResponseCode() + ")");
  }
  var allRows = Utilities.parseCsv(body);
  return {
    mode: "xlsx_csv_export",
    startRow: startRow,
    endRow: endRow,
    rows: allRows.slice(Math.max(0, startRow - 1), endRow)
  };
}

function extractRangeValues(ss, sheetName, gid, startRow, endRow, maxCols, isGn) {
  var sh = ss.getSheetByName(sheetName);
  if (!sh) {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      var nm = sheets[i].getName().trim();
      if (nm.toLowerCase() === sheetName.trim().toLowerCase() || String(sheets[i].getSheetId()) === String(gid)) {
        sh = sheets[i];
        break;
      }
    }
  }
  if (!sh) throw new Error("Không tìm thấy sheet '" + sheetName + "'");
  var numRows = Math.max(1, endRow - startRow + 1);
  var numCols = Math.min(maxCols, Math.max(1, sh.getLastColumn()));
  var raw = sh.getRange(startRow, 1, numRows, numCols).getValues();

  return raw.map(function(row) {
    return row.map(function(val, colIdx) {
      if (val instanceof Date) {
        if (isGn && colIdx === 0) {
          return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "d.M");
        }
        return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "dd/MM/yyyy");
      }
      return val;
    });
  });
}

function testSync() {
  var out = doGet({});
  var obj = JSON.parse(out.getContent());
  Logger.log("Trạng thái OK: " + obj.ok + " | Thời gian: " + obj.syncedAt);
  Logger.log("Giải ngân: " + (obj.gn ? obj.gn.rows.length + " dòng (" + obj.gn.mode + ")" : "LỖI"));
  Logger.log("QTDAHT: " + (obj.qt ? obj.qt.rows.length + " dòng (" + obj.qt.mode + ")" : "LỖI"));
  if (obj.errors.length) Logger.log("Chi tiết lỗi: " + obj.errors.join(" | "));
}
