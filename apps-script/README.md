# Apps Script status endpoint

`status-snapshot.gs` is a replacement for the existing `getStatusSnapshot()`
function in the deployed Apps Script project. Replace the existing function
with this file's implementation; do not add it alongside the old function.

It depends on the existing `TIMEZONE`, `STATUS_CACHE_SECONDS`,
`getCachedEmployeeData()`, `syncDataPegawai()`, and `encodeCacheKey()` helpers.
The endpoint now scans the attendance sheet from the newest rows in batches of
200 and stops when it reaches an older date, instead of loading the full sheet
history on a cache miss.
