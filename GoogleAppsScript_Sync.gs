/**
 * CẦU NỐI ĐỒNG BỘ GOOGLE SHEETS / EXCEL TRÊN DRIVE -> APP PWA BAN QLDA BÌNH MINH
 * Hỗ trợ đọc cả file Google Sheets gốc lẫn file .xlsx mở trên Google Sheets!
 *
 * Cách triển khai (1 phút):
 * 1. Vào https://script.google.com -> Dự án mới (New project)
 * 2. Xóa hết mã mặc định, dán toàn bộ đoạn mã này vào và bấm Lưu (Ctrl+S)
 * 3. Chọn hàm "testSync" ở thanh công cụ trên -> bấm Chạy (Run) để cấp quyền truy cập Drive/UrlFetch
 * 4. Bấm Triển khai (Deploy) -> Tùy chọn triển khai mới (New deployment) -> Ứng dụng web (Web app)
 *    - Thực thi với tư cách: Tôi (Me)
 *    - Người có quyền truy cập: Bất kỳ ai (Anyone)
 * 5. Sao chép URL ứng dụng web (https://script.google.com/macros/s/.../exec) dán vào mục
 *    "Quản trị -> Nguồn Google Sheets" trong App PWA là tự động đồng bộ trực tiếp!
 */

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
    res.gn = readRows(cfg.gnId, cfg.gnGid, cfg.gnSheet, cfg.gnStart, cfg.gnEnd, 54);
  } catch (err) {
    res.errors.push("Lỗi đọc Giải ngân: " + err.message);
  }

  try {
    res.qt = readRows(cfg.qtId, cfg.qtGid, cfg.qtSheet, cfg.qtStart, cfg.qtEnd, 13);
  } catch (err) {
    res.errors.push("Lỗi đọc QTDAHT: " + err.message);
  }

  if (res.errors.length === 2) res.ok = false;

  var jsonStr = JSON.stringify(res);
  // Hỗ trợ cả JSON chuẩn lẫn JSONP callback nếu cần
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + "(" + jsonStr + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

function readRows(fileId, gid, sheetName, startRow, endRow, maxCols) {
  // Cách 1: Thử mở trực tiếp nếu là Google Sheet gốc (giữ nguyên số thập phân đầy đủ)
  try {
    var ss = SpreadsheetApp.openById(fileId);
    var sh = ss.getSheetByName(sheetName);
    if (!sh) {
      var sheets = ss.getSheets();
      for (var i = 0; i < sheets.length; i++) {
        if (String(sheets[i].getSheetId()) === String(gid)) { sh = sheets[i]; break; }
      }
    }
    if (sh) {
      var lastCol = Math.min(maxCols, sh.getLastColumn() || maxCols);
      var values = sh.getRange(startRow, 1, endRow - startRow + 1, lastCol).getValues();
      return { mode: "native_sheet", startRow: startRow, endRow: endRow, rows: values };
    }
  } catch (e) {
    // File là .xlsx (Office Compatibility Mode) -> chuyển sang Cách 2
  }

  // Cách 2: Xuất trực tiếp CSV theo gid (hoạt động ổn định cho cả file .xlsx trên Google Drive)
  var url = "https://docs.google.com/spreadsheets/d/" + encodeURIComponent(fileId) +
            "/export?format=csv&gid=" + encodeURIComponent(gid);
  var resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
    followRedirects: true,
    muteHttpExceptions: true
  });
  var code = resp.getResponseCode();
  if (code !== 200) {
    throw new Error("HTTP " + code + " khi xuất CSV từ file " + fileId);
  }
  var allRows = Utilities.parseCsv(resp.getContentText("UTF-8"));
  var sliced = allRows.slice(Math.max(0, startRow - 1), endRow);
  return { mode: "xlsx_csv_export", startRow: startRow, endRow: endRow, rows: sliced };
}

function testSync() {
  var out = doGet({});
  var obj = JSON.parse(out.getContent());
  Logger.log("OK: " + obj.ok + " | syncedAt: " + obj.syncedAt);
  Logger.log("GN rows: " + (obj.gn ? obj.gn.rows.length : 0) + " (" + (obj.gn ? obj.gn.mode : "err") + ")");
  Logger.log("QT rows: " + (obj.qt ? obj.qt.rows.length : 0) + " (" + (obj.qt ? obj.qt.mode : "err") + ")");
  if (obj.errors.length) Logger.log("Errors: " + obj.errors.join(" | "));
}
