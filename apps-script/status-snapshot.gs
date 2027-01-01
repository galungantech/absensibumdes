/**
 * Replace getStatusSnapshot() in the deployed Apps Script with this version.
 * Requires the existing TIMEZONE, STATUS_CACHE_SECONDS, employee-cache helpers,
 * and encodeCacheKey() from the Apps Script project.
 */
function getStatusSnapshot(username, spreadsheetId) {
  username = String(username || "").trim();
  spreadsheetId = String(spreadsheetId || "").trim();

  if (!username || !spreadsheetId) {
    return {
      status: "error",
      lastStatus: null,
      lastStatusRaw: null,
      sudahAbsenMasuk: false,
      sudahPulang: false,
      message: "Username atau spreadsheet tidak tersedia"
    };
  }

  var cache = CacheService.getScriptCache();
  var cacheKey = "status:" +
    encodeCacheKey(username) + ":" +
    encodeCacheKey(spreadsheetId);
  var cached = cache.get(cacheKey);

  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (err) {
      cache.remove(cacheKey);
    }
  }

  var employees = getCachedEmployeeData();

  if (!employees || employees.length === 0) {
    syncDataPegawai();
    employees = getCachedEmployeeData();
  }

  var usernameLower = username.toLowerCase();
  var employee = null;

  for (var i = 0; i < employees.length; i++) {
    var currentUser = String(employees[i].u || "").trim().toLowerCase();

    if (currentUser === usernameLower) {
      employee = employees[i];
      break;
    }
  }

  if (!employee || !employee.n) {
    return {
      status: "error",
      lastStatus: null,
      lastStatusRaw: null,
      sudahAbsenMasuk: false,
      sudahPulang: false,
      message: "Nama pegawai tidak ditemukan"
    };
  }

  var ss;

  try {
    ss = SpreadsheetApp.openById(spreadsheetId);
  } catch (err) {
    Logger.log("Gagal membuka spreadsheet status: " + err);
    return {
      status: "error",
      lastStatus: null,
      lastStatusRaw: null,
      sudahAbsenMasuk: false,
      sudahPulang: false,
      message: "Spreadsheet absensi tidak dapat dibuka"
    };
  }

  var sheet = ss.getSheetByName("Form Responses");
  var lastRow = sheet ? sheet.getLastRow() : 0;

  if (lastRow < 2) {
    var resultEmpty = {
      status: "success",
      lastStatus: null,
      lastStatusRaw: null,
      sudahAbsenMasuk: false,
      sudahPulang: false
    };

    cache.put(cacheKey, JSON.stringify(resultEmpty), STATUS_CACHE_SECONDS);
    return resultEmpty;
  }

  var targetName = String(employee.n).trim().toLowerCase();
  var today = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  var latestStatus = null;
  var latestNonPulang = null;
  var rowEnd = lastRow;
  var batchSize = 200;
  var foundOlderDate = false;

  while (rowEnd >= 2 && !foundOlderDate) {
    var rowStart = Math.max(2, rowEnd - batchSize + 1);
    var rows = sheet
      .getRange(rowStart, 1, rowEnd - rowStart + 1, 4)
      .getValues();

    for (var r = rows.length - 1; r >= 0; r--) {
      var timestamp = rows[r][0];

      if (!timestamp) continue;

      var rowDate = timestamp instanceof Date
        ? timestamp
        : new Date(timestamp);

      if (isNaN(rowDate.getTime())) continue;

      var rowDay = Utilities.formatDate(rowDate, TIMEZONE, "yyyy-MM-dd");

      if (rowDay < today) {
        foundOlderDate = true;
        break;
      }

      if (rowDay !== today) continue;

      var rowName = rows[r][1];

      if (!rowName) continue;
      if (String(rowName).trim().toLowerCase() !== targetName) continue;

      var status = String(rows[r][3] || "").trim().toUpperCase();

      if (!status) continue;
      if (latestStatus === null) latestStatus = status;

      if (status !== "PULANG" && latestNonPulang === null) {
        latestNonPulang = status;
      }

      if (latestStatus !== null && latestNonPulang !== null) break;
    }

    if (latestStatus !== null && latestNonPulang !== null) break;
    rowEnd = rowStart - 1;
  }

  var result = {
    status: "success",
    lastStatus: latestStatus === "PULANG"
      ? latestNonPulang
      : latestStatus,
    lastStatusRaw: latestStatus,
    sudahAbsenMasuk: latestStatus !== null,
    sudahPulang: latestStatus === "PULANG"
  };

  cache.put(cacheKey, JSON.stringify(result), STATUS_CACHE_SECONDS);
  return result;
}
