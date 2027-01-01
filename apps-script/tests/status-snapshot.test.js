const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const source = fs.readFileSync(
  path.join(__dirname, "..", "status-snapshot.gs"),
  "utf8"
);

function runSnapshot(rows) {
  const rangeReads = [];
  const cacheValues = new Map();
  const sheet = {
    getLastRow() {
      return rows.length;
    },
    getRange(startRow, _startColumn, numRows) {
      rangeReads.push({ startRow, numRows });
      return {
        getValues() {
          return rows.slice(startRow - 1, startRow - 1 + numRows);
        },
      };
    },
  };
  const cache = {
    get(key) {
      return cacheValues.get(key) || null;
    },
    put(key, value) {
      cacheValues.set(key, value);
    },
    remove(key) {
      cacheValues.delete(key);
    },
  };
  const context = vm.createContext({
    STATUS_CACHE_SECONDS: 3,
    TIMEZONE: "Asia/Makassar",
    CacheService: { getScriptCache: () => cache },
    SpreadsheetApp: {
      openById() {
        return { getSheetByName: () => sheet };
      },
    },
    Utilities: {
      formatDate(date) {
        return date.toISOString().slice(0, 10);
      },
    },
    getCachedEmployeeData: () => [{ u: "user", n: "Employee" }],
    syncDataPegawai() {},
    encodeCacheKey: (value) => String(value).trim().toLowerCase(),
    Logger: { log() {} },
  });

  vm.runInContext(source, context);

  return {
    result: context.getStatusSnapshot("user", "spreadsheet"),
    rangeReads,
  };
}

function todayAt(hour) {
  const date = new Date();
  date.setUTCHours(hour, 0, 0, 0);
  return date;
}

function yesterdayAt(hour) {
  const date = todayAt(hour);
  date.setUTCDate(date.getUTCDate() - 1);
  return date;
}

test("reads only the newest batch when today's latest status is present", () => {
  const rows = [["Timestamp", "Nama", "Jabatan", "Status"]];

  for (let i = 0; i < 500; i++) {
    rows.push([yesterdayAt(8), "Employee", "", "HADIR"]);
  }

  rows.push([todayAt(8), "Employee", "", "DINAS"]);

  const { result, rangeReads } = runSnapshot(rows);

  assert.equal(result.lastStatus, "DINAS");
  assert.equal(result.sudahAbsenMasuk, true);
  assert.deepEqual(rangeReads, [{ startRow: rows.length - 199, numRows: 200 }]);
});

test("finds the previous non-pulang status in the current day", () => {
  const rows = [
    ["Timestamp", "Nama", "Jabatan", "Status"],
    [todayAt(8), "Employee", "", "DINAS"],
    [todayAt(16), "Employee", "", "PULANG"],
  ];

  const { result } = runSnapshot(rows);

  assert.equal(result.lastStatus, "DINAS");
  assert.equal(result.lastStatusRaw, "PULANG");
  assert.equal(result.sudahPulang, true);
});

test("returns an empty attendance snapshot when the newest rows are from yesterday", () => {
  const rows = [["Timestamp", "Nama", "Jabatan", "Status"]];

  for (let i = 0; i < 500; i++) {
    rows.push([yesterdayAt(8), "Employee", "", "HADIR"]);
  }

  const { result, rangeReads } = runSnapshot(rows);

  assert.equal(result.lastStatus, null);
  assert.equal(result.sudahAbsenMasuk, false);
  assert.deepEqual(rangeReads, [{ startRow: rows.length - 199, numRows: 200 }]);
});
