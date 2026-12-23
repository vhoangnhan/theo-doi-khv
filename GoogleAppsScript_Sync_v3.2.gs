/**
 * CẦU NỐI ĐỒNG BỘ GOOGLE SHEETS, QUẢN LÝ MẬT KHẨU & LƯU TRỮ BÁO CÁO HÀNG NGÀY (v3.2)
 * Ban Quản lý dự án khu vực Bình Minh
 *
 * Tính năng v3.2:
 * - Đọc trực tiếp 2 file Excel (.xlsx) / Google Sheets: Giải ngân (PL01) & QTDAHT (PL 5.1)
 * - Quản lý tài khoản & mật khẩu tập trung (PropertiesService - bảo mật trên tài khoản Google của Boss Nhân)
 * - Tự động lưu trữ kho số liệu báo cáo hàng ngày vào file JSON trên Google Drive
 *   (QLDA_BinhMinh_LichSuBaoCao.json) để mọi thiết bị đều có sẵn số liệu theo ngày khi xuất Word/Excel
 * - Hỗ trợ hẹn giờ tự động mỗi ngày (Trigger -> chọn hàm autoSaveDailySnapshot)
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

const USERS_PROP_KEY = "QLDA_BM_USERS_V1";
const ARCHIVE_FILE_ID_KEY = "QLDA_BM_ARCHIVE_FILE_ID";
const ARCHIVE_FILE_NAME = "QLDA_BinhMinh_LichSuBaoCao.json";

const INITIAL_USERS = [
  {
    username: "bossnhan",
    password: "123456",
    fullName: "Admin (Nhân Võ)",
    role: "admin",
    roleLabel: "Quản trị viên",
    allowedSources: ["ALL"],
    active: true
  },
  {
    username: "sepnhi",
    password: "123456",
    fullName: "Nguyễn Văn Nhi (Phó Giám đốc phụ trách)",
    role: "leader",
    roleLabel: "Lãnh đạo",
    allowedSources: ["ALL"],
    active: true
  },
  {
    username: "chuyenvien",
    password: "123456",
    fullName: "Chuyên viên QLDA",
    role: "viewer",
    roleLabel: "Chuyên viên",
    allowedSources: ["ALL"],
    active: true
  }
];

function getStoredUsers() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(USERS_PROP_KEY);
  if (!raw) {
    props.setProperty(USERS_PROP_KEY, JSON.stringify(INITIAL_USERS));
    return JSON.parse(JSON.stringify(INITIAL_USERS));
  }
  try {
    var arr = JSON.parse(raw);
    if (Array.isArray(arr) && arr.length) {
      var changed = false;
      for (var i = 0; i < arr.length; i++) {
        var un = String(arr[i].username || "").toLowerCase();
        var fn = String(arr[i].fullName || "").trim();
        if (un === "bossnhan" && (fn === "Boss Nhân (Võ Hoàng Nhân)" || fn === "Nhân Võ" || fn === "bossnhan" || !fn)) {
          arr[i].fullName = "Admin (Nhân Võ)";
          changed = true;
        }
        if (un === "sepnhi" && (fn === "Nguyễn Văn Nhi (Phó Giám đốc)" || fn === "Nguyễn Văn Nhi (Phó Giám đốc phụ trách" || fn === "sepnhi" || !fn)) {
          arr[i].fullName = "Nguyễn Văn Nhi (Phó Giám đốc phụ trách)";
          changed = true;
        }
      }
      if (changed) props.setProperty(USERS_PROP_KEY, JSON.stringify(arr));
      return arr;
    }
  } catch (e) {}
  return JSON.parse(JSON.stringify(INITIAL_USERS));
}

function saveStoredUsers(users) {
  PropertiesService.getScriptProperties().setProperty(USERS_PROP_KEY, JSON.stringify(users));
}

function sanitizeUser(u) {
  return {
    username: u.username,
    fullName: u.fullName,
    role: u.role,
    roleLabel: u.roleLabel,
    allowedSources: Array.isArray(u.allowedSources) ? u.allowedSources : ["ALL"],
    active: u.active !== false
  };
}

function verifyUserCreds(users, username, password) {
  var target = String(username || "").trim().toLowerCase();
  var pass = String(password || "");
  for (var i = 0; i < users.length; i++) {
    var u = users[i];
    if (u.username.toLowerCase() === target && u.password === pass && u.active !== false) {
      return u;
    }
  }
  return null;
}

function verifyAdmin(users, adminUser, adminPass) {
  var u = verifyUserCreds(users, adminUser, adminPass);
  return (u && u.role === "admin") ? u : null;
}

// ==========================================
// DAILY ARCHIVE STORAGE ON GOOGLE DRIVE
// ==========================================
function getOrCreateArchiveFile() {
  var props = PropertiesService.getScriptProperties();
  var fileId = props.getProperty(ARCHIVE_FILE_ID_KEY);
  if (fileId) {
    try {
      var f = DriveApp.getFileById(fileId);
      if (!f.isTrashed()) return f;
    } catch (e) {}
  }
  var iter = DriveApp.getFilesByName(ARCHIVE_FILE_NAME);
  if (iter.hasNext()) {
    var existing = iter.next();
    props.setProperty(ARCHIVE_FILE_ID_KEY, existing.getId());
    return existing;
  }
  var created = DriveApp.createFile(ARCHIVE_FILE_NAME, "{}", MimeType.PLAIN_TEXT);
  props.setProperty(ARCHIVE_FILE_ID_KEY, created.getId());
  return created;
}

function readDriveArchiveMap() {
  try {
    var file = getOrCreateArchiveFile();
    var text = file.getBlob().getDataAsString("UTF-8");
    if (!text) return {};
    var obj = JSON.parse(text);
    return (obj && typeof obj === "object") ? obj : {};
  } catch (e) {
    return {};
  }
}

function writeDriveArchiveMap(mapObj) {
  // Keep most recent 180 daily snapshots to keep file fast & lightweight
  var keys = Object.keys(mapObj).sort();
  if (keys.length > 180) {
    var toDrop = keys.slice(0, keys.length - 180);
    for (var i = 0; i < toDrop.length; i++) delete mapObj[toDrop[i]];
  }
  var file = getOrCreateArchiveFile();
  file.setContent(JSON.stringify(mapObj));
}

function makeOutput(obj, callback) {
  var out = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + "(" + out + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function handleAction(action, p) {
  var users = getStoredUsers();

  if (action === "listAccounts") {
    var pub = users.filter(function(u) { return u.active !== false; }).map(function(u) {
      return { username: u.username, fullName: u.fullName, role: u.role, roleLabel: u.roleLabel };
    });
    return { ok: true, authSupported: true, archiveSupported: true, version: "3.2", accounts: pub };
  }

  if (action === "login") {
    var uname = String(p.u || "").trim().toLowerCase();
    var pass = String(p.p || "");
    var found = null;
    for (var i = 0; i < users.length; i++) {
      if (users[i].username.toLowerCase() === uname) { found = users[i]; break; }
    }
    if (!found || found.password !== pass) {
      return { ok: false, authSupported: true, error: "Sai tên đăng nhập hoặc mật khẩu." };
    }
    if (found.active === false) {
      return { ok: false, authSupported: true, error: "Tài khoản này đã bị quản trị viên khóa." };
    }
    return { ok: true, authSupported: true, archiveSupported: true, version: "3.2", user: sanitizeUser(found) };
  }

  if (action === "getUsersAdmin") {
    if (!verifyAdmin(users, p.adminUser, p.adminPass)) {
      return { ok: false, authSupported: true, error: "Không có quyền Quản trị viên." };
    }
    return { ok: true, authSupported: true, archiveSupported: true, version: "3.2", users: users };
  }

  if (action === "saveUsersAdmin") {
    if (!verifyAdmin(users, p.adminUser, p.adminPass)) {
      return { ok: false, authSupported: true, error: "Xác thực Quản trị viên không hợp lệ." };
    }
    try {
      var nextUsers = JSON.parse(p.usersJson || "[]");
      if (!Array.isArray(nextUsers) || !nextUsers.length) {
        return { ok: false, authSupported: true, error: "Danh sách tài khoản không hợp lệ." };
      }
      var hasAdmin = nextUsers.some(function(u) { return u.role === "admin" && u.active !== false; });
      if (!hasAdmin) {
        return { ok: false, authSupported: true, error: "Phải giữ ít nhất 1 tài khoản Quản trị viên hoạt động." };
      }
      saveStoredUsers(nextUsers);
      return { ok: true, authSupported: true, count: nextUsers.length };
    } catch (err) {
      return { ok: false, authSupported: true, error: "Lỗi lưu danh sách tài khoản: " + err.message };
    }
  }

  if (action === "listArchives") {
    var map = readDriveArchiveMap();
    var list = Object.keys(map).sort().reverse().map(function(dk) {
      var it = map[dk];
      return {
        dateKey: it.dateKey || dk,
        displayDate: it.displayDate || dk,
        savedAt: it.savedAt || "",
        source: it.source || "Lưu trữ Cloud",
        summary: it.summary || null
      };
    });
    return { ok: true, authSupported: true, archiveSupported: true, version: "3.2", archives: list };
  }

  if (action === "getArchive") {
    var dk = String(p.date || "").trim();
    var map = readDriveArchiveMap();
    if (!dk || !map[dk]) {
      return { ok: false, archiveSupported: true, error: "Không tìm thấy bản lưu cho ngày " + dk };
    }
    return { ok: true, archiveSupported: true, archive: map[dk] };
  }

  if (action === "saveArchive") {
    var actor = verifyUserCreds(users, p.actorUser, p.actorPass);
    if (!actor) {
      return { ok: false, archiveSupported: true, error: "Chưa xác thực tài khoản lưu trữ." };
    }
    try {
      var snap = JSON.parse(p.archiveJson || "null");
      if (!snap || !snap.dateKey) {
        return { ok: false, archiveSupported: true, error: "Thiếu ngày lưu trữ (dateKey)." };
      }
      var map = readDriveArchiveMap();
      map[snap.dateKey] = snap;
      writeDriveArchiveMap(map);
      return { ok: true, archiveSupported: true, dateKey: snap.dateKey, totalDays: Object.keys(map).length };
    } catch (err) {
      return { ok: false, archiveSupported: true, error: "Lỗi lưu trữ ngày: " + err.message };
    }
  }

  return null;
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var p = JSON.parse(raw);
    if (p.action) {
      var res = handleAction(p.action, p);
      if (res) return makeOutput(res, null);
    }
    return makeOutput({ ok: false, authSupported: true, error: "Yêu cầu không hợp lệ." }, null);
  } catch (err) {
    return makeOutput({ ok: false, authSupported: true, error: err.message }, null);
  }
}

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  if (p.action) {
    var actRes = handleAction(p.action, p);
    if (actRes) return makeOutput(actRes, p.callback);
  }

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
    authSupported: true,
    archiveSupported: true,
    version: "3.2",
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
  return makeOutput(res, p.callback);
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

/**
 * Hàm hẹn giờ tự động lưu trữ số liệu hàng ngày (Tùy chọn: tạo Trigger chạy 17:00 mỗi ngày)
 */
function autoSaveDailySnapshot() {
  var now = new Date();
  var dateKey = Utilities.formatDate(now, "Asia/Ho_Chi_Minh", "yyyy-MM-dd");
  var displayDate = Utilities.formatDate(now, "Asia/Ho_Chi_Minh", "dd/MM/yyyy");
  var savedAt = Utilities.formatDate(now, "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm");
  var gnRaw = readFileRows(DEFAULT_CFG.gnId, DEFAULT_CFG.gnGid, DEFAULT_CFG.gnSheet, DEFAULT_CFG.gnStart, DEFAULT_CFG.gnEnd, 54, true);
  var qtRaw = readFileRows(DEFAULT_CFG.qtId, DEFAULT_CFG.qtGid, DEFAULT_CFG.qtSheet, DEFAULT_CFG.qtStart, DEFAULT_CFG.qtEnd, 13, false);

  var map = readDriveArchiveMap();
  map[dateKey] = {
    dateKey: dateKey,
    displayDate: displayDate,
    savedAt: savedAt,
    source: "Tự động lưu định kỳ (Apps Script)",
    rawGn: gnRaw.rows,
    rawQt: qtRaw.rows,
    gnStart: DEFAULT_CFG.gnStart,
    qtStart: DEFAULT_CFG.qtStart
  };
  writeDriveArchiveMap(map);
  Logger.log("Đã tự động lưu chốt số liệu ngày " + displayDate + " vào Drive (" + ARCHIVE_FILE_NAME + ")");
}

function testSync() {
  var out = doGet({});
  var obj = JSON.parse(out.getContent());
  Logger.log("OK: " + obj.ok + " | v" + obj.version + " | syncedAt: " + obj.syncedAt);
  Logger.log("Giải ngân: " + (obj.gn ? obj.gn.rows.length + " dòng (" + obj.gn.mode + ")" : "LỖI"));
  Logger.log("QTDAHT: " + (obj.qt ? obj.qt.rows.length + " dòng (" + obj.qt.mode + ")" : "LỖI"));
  Logger.log("Số tài khoản: " + getStoredUsers().length + " | Số ngày lưu trữ Drive: " + Object.keys(readDriveArchiveMap()).length);
  if (obj.errors.length) Logger.log("Lỗi: " + obj.errors.join(" | "));
}
